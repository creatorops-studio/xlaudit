//! Minimal .xlsx (OOXML) reader built on `zip` + `quick-xml` streaming.
//!
//! Reads exactly the parts an audit needs: workbook.xml (sheets, defined
//! names, calc properties, external references), workbook rels, shared
//! strings, each worksheet (cells, formulas incl. shared formulas,
//! merges, data validations) and external-link cached values.
//!
//! Deliberately NOT a general spreadsheet library: no style parsing, no
//! calc chain, no VBA, no charts. Anything malformed is either tolerated
//! with a `parse_warnings` entry or rejected with an error — never a panic,
//! never an unbounded allocation. Zip entries are read through a `Take`
//! cap, total uncompressed size is capped before any entry is read, and
//! XML depth is capped while streaming.

use crate::util::{
    MAX_CELLS_PER_SHEET, MAX_ENTRY_BYTES, MAX_FORMULA_CHARS, MAX_SHEETS,
    MAX_TOTAL_UNCOMPRESSED_BYTES, MAX_XML_DEPTH, a1_ref, parse_a1,
};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::{BTreeMap, HashMap};
use std::io::Read;
use std::path::Path;
use zip::ZipArchive;

/// A cached cell value (the value Excel stored at last calculation).
#[derive(Debug, Clone, PartialEq)]
pub enum CellValue {
    Empty,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(String),
}

impl CellValue {
    pub fn display(&self) -> String {
        match self {
            CellValue::Empty => String::new(),
            CellValue::Number(n) => {
                if n.fract() == 0.0 && n.abs() < 1e15 {
                    format!("{}", *n as i64)
                } else {
                    format!("{n}")
                }
            }
            CellValue::Text(s) => crate::util::truncate_display(s),
            CellValue::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            CellValue::Error(e) => e.clone(),
        }
    }

    pub fn is_error(&self) -> bool {
        matches!(self, CellValue::Error(_))
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaKind {
    Normal,
    SharedMaster,
    SharedDependent,
    Array,
    DataTable,
}

#[derive(Debug, Clone)]
pub struct Cell {
    pub value: CellValue,
    /// Formula text without the leading `=`; None when the cell has no formula.
    pub formula: Option<String>,
    pub kind: FormulaKind,
}

#[derive(Debug, Clone)]
pub struct Sheet {
    pub name: String,
    pub hidden: bool,
    /// (row, col), both 1-based.
    pub cells: BTreeMap<(u32, u32), Cell>,
    pub dimension: Option<(u32, u32, u32, u32)>, // min_row, min_col, max_row, max_col
    pub merges: Vec<((u32, u32), (u32, u32))>,
    pub data_validation_count: usize,
}

impl Sheet {
    pub fn formula_cells(&self) -> impl Iterator<Item = ((u32, u32), &Cell)> {
        self.cells
            .iter()
            .filter(|(_, c)| c.formula.is_some())
            .map(|(k, v)| (*k, v))
    }

    pub fn max_row_col(&self) -> (u32, u32) {
        self.cells
            .keys()
            .fold((0, 0), |(mr, mc), (r, c)| (mr.max(*r), mc.max(*c)))
    }
}

#[derive(Debug, Clone)]
pub struct DefinedName {
    pub name: String,
    /// Sheet-local scope (sheet name), None = workbook scope.
    pub scope: Option<String>,
    pub refers_to: String,
}

#[derive(Debug, Clone)]
pub struct ExternalLink {
    /// The rel target as written in the workbook (e.g. `../Budget 2025.xlsx`).
    pub target: String,
    pub sheet_names: Vec<String>,
    pub defined_names: Vec<DefinedName>,
    /// Cached values per external sheet id: sheet_id -> (row, col) -> value.
    pub cached: HashMap<u32, BTreeMap<(u32, u32), CellValue>>,
}

#[derive(Debug, Clone)]
pub struct Workbook {
    pub sheets: Vec<Sheet>,
    pub defined_names: Vec<DefinedName>,
    pub external_links: Vec<ExternalLink>,
    pub full_calc_on_load: bool,
    pub calc_mode_manual: bool,
    /// Tolerated oddities (out-of-range shared-string index, missing shared
    /// master, unparsable number, ...). Surfaced by the audit as warnings.
    pub parse_warnings: Vec<String>,
}

impl Workbook {
    /// Excel sheet names are case-insensitive, so this lookup is too.
    pub fn sheet_by_name(&self, name: &str) -> Option<&Sheet> {
        self.sheets
            .iter()
            .find(|s| s.name.eq_ignore_ascii_case(name))
    }
    /// Case-insensitive, like [`Workbook::sheet_by_name`].
    pub fn sheet_index_by_name(&self, name: &str) -> Option<usize> {
        self.sheets
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(name))
    }
    pub fn total_cells(&self) -> usize {
        self.sheets.iter().map(|s| s.cells.len()).sum()
    }
    pub fn total_formulas(&self) -> usize {
        self.sheets
            .iter()
            .map(|s| s.cells.values().filter(|c| c.formula.is_some()).count())
            .sum()
    }
}

// ---------------------------------------------------------------------------
// Zip helpers
// ---------------------------------------------------------------------------

/// Read one zip entry, capped per entry. `total` accumulates the
/// ACTUAL bytes read across all entries and errors past the total cap.
///
/// Audit finding H3: the total cap used to be checked only against the
/// central-directory declared sizes, but the `zip` crate's decompressor
/// ignores declared sizes (it decompresses to the end of the deflate
/// stream and only checks the CRC). A file declaring 10 bytes per sheet
/// while actually holding 45 MB each (270 MB total) sailed past the
/// 200 MB cap and parsed fine at 514 MiB RSS. Counting what is really
/// read closes the bypass; the declared-size sum in `load_workbook`
/// stays as a fast pre-filter.
fn read_entry_capped(
    archive: &mut ZipArchive<std::fs::File>,
    name: &str,
    total: &mut u64,
) -> Result<Vec<u8>, String> {
    let file = archive
        .by_name(name)
        .map_err(|e| format!("cannot read zip entry {name}: {e}"))?;
    if file.size() > MAX_ENTRY_BYTES {
        return Err(format!(
            "zip entry {name} is {} bytes, over the {MAX_ENTRY_BYTES}-byte cap",
            file.size()
        ));
    }
    let mut buf = Vec::with_capacity(file.size().min(1_048_576) as usize);
    file.take(MAX_ENTRY_BYTES + 1)
        .read_to_end(&mut buf)
        .map_err(|e| format!("cannot read zip entry {name}: {e}"))?;
    if buf.len() as u64 > MAX_ENTRY_BYTES {
        return Err(format!(
            "zip entry {name} exceeds the {MAX_ENTRY_BYTES}-byte cap while reading"
        ));
    }
    *total = total.saturating_add(buf.len() as u64);
    if *total > MAX_TOTAL_UNCOMPRESSED_BYTES {
        return Err(format!(
            "workbook uncompressed size over the {MAX_TOTAL_UNCOMPRESSED_BYTES}-byte cap (zip bomb guard: actual bytes read)"
        ));
    }
    Ok(buf)
}

fn entry_exists(archive: &mut ZipArchive<std::fs::File>, name: &str) -> bool {
    archive.index_for_name(name).is_some()
}

/// Resolve a rels target relative to `xl/`: targets are usually
/// `worksheets/sheet1.xml`; absolute ones start with `/xl/`.
fn resolve_xl_target(target: &str) -> String {
    let t = target.trim_start_matches('/');
    if let Some(rest) = t.strip_prefix("xl/") {
        format!("xl/{rest}")
    } else if t.starts_with("../") {
        // `../` from xl/ escapes the folder; the target is then relative to
        // the package root (used by external links, handled by callers).
        t.trim_start_matches("../").to_string()
    } else {
        format!("xl/{t}")
    }
}

// ---------------------------------------------------------------------------
// Streaming XML helper
// ---------------------------------------------------------------------------

enum Ev {
    Start(String, Vec<(String, String)>),
    Empty(String, Vec<(String, String)>),
    End(String),
    Text(String),
}

struct EvReader<'a> {
    reader: Reader<&'a [u8]>,
    buf: Vec<u8>,
    stack: Vec<String>,
}

impl<'a> EvReader<'a> {
    fn new(data: &'a [u8]) -> Self {
        // trim_text is OFF on purpose: shared-string / inline-string
        // values may legitimately start or end with spaces, and trimming
        // would silently change them. Whitespace-only text between
        // elements is ignored by the contextual guards in the parsers.
        let reader = Reader::from_reader(data);
        EvReader {
            reader,
            buf: Vec::new(),
            stack: Vec::new(),
        }
    }

    fn attrs_of(e: &quick_xml::events::BytesStart<'_>) -> Result<Vec<(String, String)>, String> {
        let mut out = Vec::new();
        for attr in e.attributes() {
            let attr = attr.map_err(|e| format!("bad XML attribute: {e}"))?;
            let key = String::from_utf8_lossy(attr.key.local_name().as_ref()).into_owned();
            let value = attr
                // quick-xml 0.41: unescape_value() is deprecated; normalized_value()
                // is the spec-correct replacement (XML 1.0 attribute-value
                // normalization: \t \r \n -> space, plus entity unescaping).
                .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                .map_err(|e| format!("bad XML attribute value: {e}"))?
                .into_owned();
            out.push((key, value));
        }
        Ok(out)
    }

    fn next(&mut self) -> Result<Option<Ev>, String> {
        loop {
            self.buf.clear();
            match self
                .reader
                .read_event_into(&mut self.buf)
                .map_err(|e| format!("XML parse error: {e}"))?
            {
                Event::Start(e) => {
                    let name = String::from_utf8_lossy(e.local_name().as_ref()).into_owned();
                    let attrs = Self::attrs_of(&e)?;
                    self.stack.push(name.clone());
                    if self.stack.len() > MAX_XML_DEPTH {
                        return Err(format!(
                            "XML depth over the {MAX_XML_DEPTH} cap at <{name}>"
                        ));
                    }
                    return Ok(Some(Ev::Start(name, attrs)));
                }
                Event::Empty(e) => {
                    let name = String::from_utf8_lossy(e.local_name().as_ref()).into_owned();
                    let attrs = Self::attrs_of(&e)?;
                    return Ok(Some(Ev::Empty(name, attrs)));
                }
                Event::End(e) => {
                    let name = String::from_utf8_lossy(e.local_name().as_ref()).into_owned();
                    self.stack.pop();
                    return Ok(Some(Ev::End(name)));
                }
                Event::Text(e) => {
                    // quick-xml 0.41: BytesText::unescape() was removed, and
                    // xml10_content() does NOT unescape entities (it only
                    // decodes + normalizes EOLs) — using it left formulas
                    // like '&apos;P&amp;L&apos;!D8' un-unescaped, so the
                    // sheet 'P&L' was misread as missing sheet 'PL'.
                    // Faithful port of 0.36 unescape(): decode, then unescape.
                    let decoded = e
                        .decode()
                        .map_err(|e| format!("bad XML text: {e}"))?;
                    let text = quick_xml::escape::unescape(&decoded)
                        .map_err(|e| format!("bad XML text: {e}"))?
                        .into_owned();
                    if text.is_empty() {
                        continue;
                    }
                    return Ok(Some(Ev::Text(text)));
                }
                Event::GeneralRef(r) => {
                    // quick-xml 0.41 splits text at entity references into
                    // separate GeneralRef events (0.36 delivered the whole
                    // raw text in one Text event and unescape() resolved
                    // them). Resolve each ref back to its character so
                    // text like '&apos;P&amp;L&apos;!D8' survives intact —
                    // dropping these events turned the sheet 'P&L' into a
                    // phantom missing sheet 'PL'.
                    let text = match r
                        .resolve_char_ref()
                        .map_err(|e| format!("bad XML character reference: {e}"))?
                    {
                        Some(ch) => ch.to_string(),
                        None => match r
                            .decode()
                            .map_err(|e| format!("bad XML entity reference: {e}"))?
                            .as_ref()
                        {
                            "lt" => "<".to_string(),
                            "gt" => ">".to_string(),
                            "amp" => "&".to_string(),
                            "apos" => "'".to_string(),
                            "quot" => "\"".to_string(),
                            other => {
                                return Err(format!(
                                    "unknown XML entity '&{other};'"
                                ))
                            }
                        },
                    };
                    return Ok(Some(Ev::Text(text)));
                }
                Event::Eof => return Ok(None),
                _ => continue,
            }
        }
    }
}

fn attr<'a>(attrs: &'a [(String, String)], key: &str) -> Option<&'a str> {
    attrs
        .iter()
        .find(|(k, _)| k == key)
        .map(|(_, v)| v.as_str())
}

// ---------------------------------------------------------------------------
// workbook.xml
// ---------------------------------------------------------------------------

struct SheetMeta {
    name: String,
    sheet_id: u32,
    rid: String,
    hidden: bool,
}

struct WorkbookMeta {
    sheets: Vec<SheetMeta>,
    defined_names: Vec<DefinedName>,
    external_rids: Vec<String>,
    full_calc_on_load: bool,
    calc_mode_manual: bool,
}

fn parse_workbook(data: &[u8]) -> Result<WorkbookMeta, String> {
    let mut r = EvReader::new(data);
    let mut meta = WorkbookMeta {
        sheets: Vec::new(),
        defined_names: Vec::new(),
        external_rids: Vec::new(),
        full_calc_on_load: false,
        calc_mode_manual: false,
    };
    let mut in_defined_names = false;
    let mut cur_defined: Option<(String, Option<String>)> = None;
    let mut cur_text = String::new();
    while let Some(ev) = r.next()? {
        let is_empty = matches!(ev, Ev::Empty(..));
        match ev {
            Ev::Start(name, attrs) | Ev::Empty(name, attrs) => {
                match name.as_str() {
                    "sheet" => {
                        let name_attr = attr(&attrs, "name").unwrap_or("").to_string();
                        let sheet_id: u32 = attr(&attrs, "sheetId")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(0);
                        let rid = attr(&attrs, "id").unwrap_or("").to_string();
                        let state = attr(&attrs, "state").unwrap_or("visible");
                        if meta.sheets.len() >= MAX_SHEETS {
                            return Err(format!("workbook has more than {MAX_SHEETS} sheets"));
                        }
                        meta.sheets.push(SheetMeta {
                            name: name_attr,
                            sheet_id,
                            rid,
                            hidden: state != "visible",
                        });
                    }
                    "definedNames" => in_defined_names = true,
                    "definedName" if in_defined_names => {
                        let dname = attr(&attrs, "name").unwrap_or("").to_string();
                        let scope = attr(&attrs, "localSheetId").and_then(|v| {
                            v.parse::<usize>()
                                .ok()
                                .and_then(|i| meta.sheets.get(i).map(|s| s.name.clone()))
                        });
                        cur_defined = Some((dname, scope));
                        cur_text.clear();
                    }
                    "externalReference" => {
                        if let Some(rid) = attr(&attrs, "id") {
                            meta.external_rids.push(rid.to_string());
                        }
                    }
                    "calcPr" => {
                        if attr(&attrs, "fullCalcOnLoad") == Some("1")
                            || attr(&attrs, "fullCalcOnLoad") == Some("true")
                        {
                            meta.full_calc_on_load = true;
                        }
                        if attr(&attrs, "calcMode") == Some("manual") {
                            meta.calc_mode_manual = true;
                        }
                    }
                    _ => {}
                }
                if is_empty && name == "definedName" {
                    if let Some((dname, scope)) = cur_defined.take() {
                        meta.defined_names.push(DefinedName {
                            name: dname,
                            scope,
                            refers_to: String::new(),
                        });
                    }
                }
                if is_empty && name == "definedNames" {
                    in_defined_names = false;
                }
            }
            Ev::Text(t) => {
                if cur_defined.is_some() {
                    cur_text.push_str(&t);
                }
            }
            Ev::End(name) => {
                if name == "definedNames" {
                    in_defined_names = false;
                }
                if name == "definedName" {
                    if let Some((dname, scope)) = cur_defined.take() {
                        meta.defined_names.push(DefinedName {
                            name: dname,
                            scope,
                            refers_to: cur_text.trim().to_string(),
                        });
                        cur_text.clear();
                    }
                }
            }
        }
    }
    Ok(meta)
}

fn parse_rels(data: &[u8]) -> Result<HashMap<String, (String, String)>, String> {
    // rid -> (type, target)
    let mut map = HashMap::new();
    let mut r = EvReader::new(data);
    while let Some(ev) = r.next()? {
        if let Ev::Start(name, attrs) | Ev::Empty(name, attrs) = ev {
            if name == "Relationship" {
                let id = attr(&attrs, "Id").unwrap_or("").to_string();
                let ty = attr(&attrs, "Type").unwrap_or("").to_string();
                let target = attr(&attrs, "Target").unwrap_or("").to_string();
                if !id.is_empty() {
                    map.insert(id, (ty, target));
                }
            }
        }
    }
    Ok(map)
}

// ---------------------------------------------------------------------------
// sharedStrings.xml
// ---------------------------------------------------------------------------

fn parse_shared_strings(data: &[u8]) -> Result<Vec<String>, String> {
    let mut strings = Vec::new();
    let mut r = EvReader::new(data);
    let mut in_si = false;
    let mut in_rph = false;
    let mut cur = String::new();
    while let Some(ev) = r.next()? {
        let is_empty = matches!(ev, Ev::Empty(..));
        match ev {
            Ev::Start(name, _) | Ev::Empty(name, _) => {
                if name == "si" {
                    if strings.len() >= crate::util::MAX_SHARED_STRINGS {
                        return Err(format!(
                            "shared strings over the {}-string cap",
                            crate::util::MAX_SHARED_STRINGS
                        ));
                    }
                    in_si = true;
                    cur.clear();
                } else if name == "rPh" {
                    in_rph = true;
                }
                if is_empty {
                    if name == "si" {
                        strings.push(std::mem::take(&mut cur));
                        in_si = false;
                    } else if name == "rPh" {
                        in_rph = false;
                    }
                }
            }
            Ev::Text(t) => {
                // Only <t> text counts; the stack top tells us the element.
                if in_si && !in_rph && r.stack.last().map(|s| s.as_str()) == Some("t") {
                    cur.push_str(&t);
                }
            }
            Ev::End(name) => {
                if name == "si" {
                    strings.push(std::mem::take(&mut cur));
                    in_si = false;
                } else if name == "rPh" {
                    in_rph = false;
                }
            }
        }
    }
    Ok(strings)
}

// ---------------------------------------------------------------------------
// worksheets/sheetN.xml
// ---------------------------------------------------------------------------

struct CellParts {
    type_attr: Option<String>,
    formula: Option<(String, Option<String>, Option<u32>)>, // (text, f-type, si)
    value: Option<String>,
    inline_text: Option<String>,
}

fn parse_sheet(
    data: &[u8],
    name: String,
    hidden: bool,
    shared_strings: &[String],
    warnings: &mut Vec<String>,
) -> Result<Sheet, String> {
    let mut sheet = Sheet {
        name,
        hidden,
        cells: BTreeMap::new(),
        dimension: None,
        merges: Vec::new(),
        data_validation_count: 0,
    };
    let mut r = EvReader::new(data);
    let mut in_sheet_data = false;
    let mut cur_row: u32 = 0;
    let mut cur_col: u32 = 0;
    let mut cur_cell: Option<CellParts> = None;
    let mut in_f = false;
    let mut f_text = String::new();
    let mut f_type: Option<String> = None;
    let mut f_si: Option<u32> = None;
    let mut in_v = false;
    let mut v_text = String::new();
    let mut in_is = false;
    let mut is_text = String::new();
    // Shared-formula masters: si -> (row, col, text).
    let mut masters: HashMap<u32, (u32, u32, String)> = HashMap::new();
    // Dependents to resolve after the pass: (row, col, si).
    let mut dependents: Vec<(u32, u32, u32)> = Vec::new();

    while let Some(ev) = r.next()? {
        let is_empty = matches!(ev, Ev::Empty(..));
        match ev {
            Ev::Start(n, attrs) | Ev::Empty(n, attrs) => {
                match n.as_str() {
                    "dimension" => {
                        if let Some(dref) = attr(&attrs, "ref") {
                            if let Some((r1, c1, r2, c2)) = parse_dim_ref(dref) {
                                sheet.dimension = Some((r1, c1, r2, c2));
                            }
                        }
                    }
                    "sheetData" => in_sheet_data = true,
                    "row" if in_sheet_data => {
                        cur_row = attr(&attrs, "r").and_then(|v| v.parse().ok()).unwrap_or(0);
                        cur_col = 0;
                    }
                    "c" if in_sheet_data => {
                        let ref_attr = attr(&attrs, "r").map(|s| s.to_string());
                        let type_attr = attr(&attrs, "t").map(|s| s.to_string());
                        if let Some(ra) = &ref_attr {
                            if let Some((rr, cc)) = parse_a1(ra) {
                                cur_row = rr;
                                cur_col = cc;
                            }
                        } else {
                            // No r attribute: sequential cell in the row.
                            cur_col += 1;
                        }
                        cur_cell = Some(CellParts {
                            type_attr,
                            formula: None,
                            value: None,
                            inline_text: None,
                        });
                    }
                    "f" if cur_cell.is_some() => {
                        in_f = true;
                        f_text.clear();
                        f_type = attr(&attrs, "t").map(|s| s.to_string());
                        f_si = attr(&attrs, "si").and_then(|v| v.parse().ok());
                    }
                    "v" if cur_cell.is_some() => {
                        in_v = true;
                        v_text.clear();
                    }
                    "is" if cur_cell.is_some() => {
                        in_is = true;
                        is_text.clear();
                    }
                    "mergeCell" => {
                        if let Some(mref) = attr(&attrs, "ref") {
                            if let Some((r1, c1, r2, c2)) = parse_dim_ref(mref) {
                                sheet.merges.push(((r1, c1), (r2, c2)));
                            }
                        }
                    }
                    "dataValidation" => {
                        sheet.data_validation_count += 1;
                    }
                    _ => {}
                }
                if is_empty {
                    match n.as_str() {
                        "f" => {
                            if let Some(cell) = cur_cell.as_mut() {
                                cell.formula = Some((String::new(), f_type.take(), f_si.take()));
                            }
                            in_f = false;
                        }
                        "v" => {
                            if let Some(cell) = cur_cell.as_mut() {
                                cell.value = Some(String::new());
                            }
                            in_v = false;
                        }
                        "c" => {
                            finish_cell(
                                &mut sheet,
                                &mut cur_cell,
                                cur_row,
                                cur_col,
                                &mut masters,
                                &mut dependents,
                                shared_strings,
                                warnings,
                            )?;
                        }
                        _ => {}
                    }
                }
            }
            Ev::Text(t) => {
                if in_f {
                    f_text.push_str(&t);
                } else if in_v {
                    v_text.push_str(&t);
                } else if in_is && r.stack.last().map(|s| s.as_str()) == Some("t") {
                    is_text.push_str(&t);
                }
            }
            Ev::End(n) => match n.as_str() {
                "sheetData" => in_sheet_data = false,
                "f" => {
                    if let Some(cell) = cur_cell.as_mut() {
                        cell.formula =
                            Some((std::mem::take(&mut f_text), f_type.take(), f_si.take()));
                    }
                    in_f = false;
                }
                "v" => {
                    if let Some(cell) = cur_cell.as_mut() {
                        cell.value = Some(std::mem::take(&mut v_text).trim().to_string());
                    }
                    in_v = false;
                }
                "is" => {
                    if let Some(cell) = cur_cell.as_mut() {
                        cell.inline_text = Some(std::mem::take(&mut is_text));
                    }
                    in_is = false;
                }
                "c" => {
                    finish_cell(
                        &mut sheet,
                        &mut cur_cell,
                        cur_row,
                        cur_col,
                        &mut masters,
                        &mut dependents,
                        shared_strings,
                        warnings,
                    )?;
                }
                _ => {}
            },
        }
    }

    // Resolve shared-formula dependents now that all masters are known.
    for (row, col, si) in dependents {
        match masters.get(&si) {
            Some((mrow, mcol, mtext)) => {
                let d_row = row as i64 - *mrow as i64;
                let d_col = col as i64 - *mcol as i64;
                match crate::formula::translate_shared_formula(mtext, d_row, d_col) {
                    Ok(translated) => {
                        if let Some(cell) = sheet.cells.get_mut(&(row, col)) {
                            cell.formula = Some(translated);
                        }
                    }
                    Err(e) => {
                        warnings.push(format!(
                            "sheet {} cell {}: shared formula translation failed: {e}",
                            sheet.name,
                            a1_ref(row, col)
                        ));
                        if let Some(cell) = sheet.cells.get_mut(&(row, col)) {
                            cell.formula = None;
                        }
                    }
                }
            }
            None => {
                warnings.push(format!(
                    "sheet {} cell {}: shared formula group {si} has no master cell",
                    sheet.name,
                    a1_ref(row, col)
                ));
                if let Some(cell) = sheet.cells.get_mut(&(row, col)) {
                    cell.formula = None;
                }
            }
        }
    }

    Ok(sheet)
}

#[allow(clippy::too_many_arguments)]
fn finish_cell(
    sheet: &mut Sheet,
    cur_cell: &mut Option<CellParts>,
    row: u32,
    col: u32,
    masters: &mut HashMap<u32, (u32, u32, String)>,
    dependents: &mut Vec<(u32, u32, u32)>,
    shared_strings: &[String],
    warnings: &mut Vec<String>,
) -> Result<(), String> {
    let Some(parts) = cur_cell.take() else {
        return Ok(());
    };
    if row == 0 || col == 0 {
        warnings.push(format!(
            "sheet {}: cell with unparsable reference ignored",
            sheet.name
        ));
        return Ok(());
    }
    if sheet.cells.len() >= MAX_CELLS_PER_SHEET {
        return Err(format!(
            "sheet {} has more than {MAX_CELLS_PER_SHEET} cells",
            sheet.name
        ));
    }
    let t = parts.type_attr.as_deref().unwrap_or("n");
    let mut value = CellValue::Empty;
    match t {
        "s" => {
            if let Some(v) = &parts.value {
                match v.parse::<usize>() {
                    Ok(idx) => match shared_strings.get(idx) {
                        Some(s) => value = CellValue::Text(s.clone()),
                        None => {
                            warnings.push(format!(
                                "sheet {} cell {}: shared string index {idx} out of range",
                                sheet.name,
                                a1_ref(row, col)
                            ));
                            value = CellValue::Error("#VALUE!".to_string());
                        }
                    },
                    Err(_) => {
                        warnings.push(format!(
                            "sheet {} cell {}: bad shared string index '{v}'",
                            sheet.name,
                            a1_ref(row, col)
                        ));
                    }
                }
            }
        }
        "str" => {
            if let Some(v) = &parts.value {
                value = CellValue::Text(v.clone());
            }
        }
        "e" => {
            if let Some(v) = &parts.value {
                value = CellValue::Error(v.clone());
            }
        }
        "b" => {
            if let Some(v) = &parts.value {
                value = CellValue::Bool(v == "1" || v.eq_ignore_ascii_case("true"));
            }
        }
        "inlineStr" => {
            if let Some(s) = &parts.inline_text {
                value = CellValue::Text(s.clone());
            }
        }
        _ => {
            if let Some(v) = &parts.value {
                match v.parse::<f64>() {
                    Ok(n) => value = CellValue::Number(n),
                    Err(_) => {
                        if !v.is_empty() {
                            warnings.push(format!(
                                "sheet {} cell {}: unparsable numeric value '{v}'",
                                sheet.name,
                                a1_ref(row, col)
                            ));
                            value = CellValue::Text(v.clone());
                        }
                    }
                }
            }
        }
    }

    let (formula, kind) = match parts.formula {
        Some((text, ftype, si)) => {
            let kind = match ftype.as_deref() {
                Some("shared") => {
                    if text.is_empty() {
                        FormulaKind::SharedDependent
                    } else {
                        FormulaKind::SharedMaster
                    }
                }
                Some("array") => FormulaKind::Array,
                Some("dataTable") => FormulaKind::DataTable,
                _ => FormulaKind::Normal,
            };
            let text = text.trim().to_string();
            if text.chars().count() > MAX_FORMULA_CHARS {
                warnings.push(format!(
                    "sheet {} cell {}: formula over the {MAX_FORMULA_CHARS}-char cap, kept but flagged",
                    sheet.name,
                    a1_ref(row, col)
                ));
            }
            if kind == FormulaKind::SharedMaster {
                if let Some(si) = si {
                    masters.insert(si, (row, col, text.clone()));
                }
            }
            if kind == FormulaKind::SharedDependent {
                if let Some(si) = si {
                    dependents.push((row, col, si));
                }
            }
            (if text.is_empty() { None } else { Some(text) }, kind)
        }
        None => (None, FormulaKind::Normal),
    };

    sheet.cells.insert(
        (row, col),
        Cell {
            value,
            formula,
            kind,
        },
    );
    Ok(())
}

/// Parse a dimension/range reference like "A1:F10" or "A1".
fn parse_dim_ref(dref: &str) -> Option<(u32, u32, u32, u32)> {
    let mut parts = dref.split(':');
    let first = parts.next()?;
    let (r1, c1) = parse_a1(first)?;
    let (r2, c2) = match parts.next() {
        Some(second) => parse_a1(second)?,
        None => (r1, c1),
    };
    Some((r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)))
}

// ---------------------------------------------------------------------------
// externalLinks/externalLinkN.xml
// ---------------------------------------------------------------------------

fn parse_external_link(
    data: &[u8],
    target: String,
    shared_strings: &[String],
    warnings: &mut Vec<String>,
) -> Result<ExternalLink, String> {
    let mut link = ExternalLink {
        target,
        sheet_names: Vec::new(),
        defined_names: Vec::new(),
        cached: HashMap::new(),
    };
    let mut r = EvReader::new(data);
    let mut in_defined_names = false;
    let mut cur_sheet_id: Option<u32> = None;
    let mut cur_row: u32 = 0;
    let mut cur_col: u32 = 0;
    let mut cur_cell_t: Option<String> = None;
    let mut in_v = false;
    let mut v_text = String::new();
    let mut cur_defined: Option<String> = None;
    let mut cur_text = String::new();
    while let Some(ev) = r.next()? {
        let is_empty = matches!(ev, Ev::Empty(..));
        match ev {
            Ev::Start(n, attrs) | Ev::Empty(n, attrs) => {
                match n.as_str() {
                    "sheetNames" => {}
                    "sheetName" => {
                        if let Some(v) = attr(&attrs, "val") {
                            link.sheet_names.push(v.to_string());
                        }
                    }
                    "definedNames" => in_defined_names = true,
                    "definedName" if in_defined_names => {
                        cur_defined = Some(attr(&attrs, "name").unwrap_or("").to_string());
                        cur_text.clear();
                    }
                    "sheetData" => {
                        cur_sheet_id = attr(&attrs, "sheetId").and_then(|v| v.parse().ok());
                    }
                    "row" => {
                        cur_row = attr(&attrs, "r").and_then(|v| v.parse().ok()).unwrap_or(0);
                        cur_col = 0;
                    }
                    "cell" => {
                        let cell_ref = attr(&attrs, "r").map(|s| s.to_string());
                        cur_cell_t = attr(&attrs, "t").map(|s| s.to_string());
                        if let Some(ra) = &cell_ref {
                            if let Some((rr, cc)) = parse_a1(ra) {
                                cur_row = rr;
                                cur_col = cc;
                            }
                        } else {
                            cur_col += 1;
                        }
                    }
                    "v" => {
                        in_v = true;
                        v_text.clear();
                    }
                    _ => {}
                }
                if is_empty {
                    match n.as_str() {
                        "cell" => {
                            finish_ext_cell(
                                &mut link,
                                cur_sheet_id,
                                cur_row,
                                cur_col,
                                cur_cell_t.take(),
                                None,
                                shared_strings,
                                warnings,
                            );
                        }
                        "definedName" => {
                            if let Some(dname) = cur_defined.take() {
                                link.defined_names.push(DefinedName {
                                    name: dname,
                                    scope: None,
                                    refers_to: String::new(),
                                });
                            }
                        }
                        _ => {}
                    }
                }
            }
            Ev::Text(t) => {
                if in_v {
                    v_text.push_str(&t);
                } else if cur_defined.is_some() {
                    cur_text.push_str(&t);
                }
            }
            Ev::End(n) => match n.as_str() {
                "definedNames" => in_defined_names = false,
                "definedName" => {
                    if let Some(dname) = cur_defined.take() {
                        link.defined_names.push(DefinedName {
                            name: dname,
                            scope: None,
                            refers_to: cur_text.trim().to_string(),
                        });
                        cur_text.clear();
                    }
                }
                "v" => {
                    in_v = false;
                }
                "cell" => {
                    let v = std::mem::take(&mut v_text);
                    finish_ext_cell(
                        &mut link,
                        cur_sheet_id,
                        cur_row,
                        cur_col,
                        cur_cell_t.take(),
                        Some(v.trim().to_string()),
                        shared_strings,
                        warnings,
                    );
                }
                _ => {}
            },
        }
    }
    Ok(link)
}

#[allow(clippy::too_many_arguments)]
fn finish_ext_cell(
    link: &mut ExternalLink,
    sheet_id: Option<u32>,
    row: u32,
    col: u32,
    t: Option<String>,
    v: Option<String>,
    shared_strings: &[String],
    warnings: &mut Vec<String>,
) {
    let Some(sid) = sheet_id else { return };
    if row == 0 || col == 0 {
        return;
    }
    let t = t.as_deref().unwrap_or("n");
    let value = match t {
        "s" => match v.as_deref().and_then(|x| x.parse::<usize>().ok()) {
            Some(idx) => match shared_strings.get(idx) {
                Some(s) => CellValue::Text(s.clone()),
                None => {
                    warnings.push(format!(
                        "external link {}: shared string index {idx} out of range",
                        link.target
                    ));
                    CellValue::Error("#VALUE!".to_string())
                }
            },
            None => CellValue::Empty,
        },
        "str" => v.map(CellValue::Text).unwrap_or(CellValue::Empty),
        "e" => v.map(CellValue::Error).unwrap_or(CellValue::Empty),
        "b" => CellValue::Bool(matches!(v.as_deref(), Some("1") | Some("true"))),
        _ => match v.as_deref().and_then(|x| x.parse::<f64>().ok()) {
            Some(n) => CellValue::Number(n),
            None => v.map(CellValue::Text).unwrap_or(CellValue::Empty),
        },
    };
    link.cached
        .entry(sid)
        .or_default()
        .insert((row, col), value);
}

// ---------------------------------------------------------------------------
// Top-level loader
// ---------------------------------------------------------------------------

/// Load a workbook from `path`. Accepts .xlsx/.xlsm/.xltx/.xltm — anything
/// that is a zip containing `xl/workbook.xml`.
pub fn load_workbook(path: &Path) -> Result<Workbook, String> {
    let meta =
        std::fs::metadata(path).map_err(|e| format!("cannot stat {}: {e}", path.display()))?;
    if meta.len() > crate::util::MAX_FILE_BYTES {
        return Err(format!(
            "file {} is {} bytes, over the {}-byte cap",
            path.display(),
            meta.len(),
            crate::util::MAX_FILE_BYTES
        ));
    }
    let file = crate::util::open_regular_file(path)?;
    let mut archive = ZipArchive::new(file)
        .map_err(|e| format!("{} is not a readable zip/xlsx file: {e}", path.display()))?;

    // Zip-bomb guard: total uncompressed size from the central directory.
    // This is only a fast pre-filter — declared sizes can lie (audit
    // finding H3), so the authoritative check counts the ACTUAL bytes
    // read, in `read_entry_capped` via `actual_total` below.
    let mut total: u64 = 0;
    for i in 0..archive.len() {
        let entry = archive
            .by_index(i)
            .map_err(|e| format!("cannot list zip entries: {e}"))?;
        total = total.saturating_add(entry.size());
        if total > MAX_TOTAL_UNCOMPRESSED_BYTES {
            return Err(format!(
                "workbook uncompressed size over the {MAX_TOTAL_UNCOMPRESSED_BYTES}-byte cap (zip bomb guard)"
            ));
        }
    }
    let mut actual_total: u64 = 0;

    let wb_data = read_entry_capped(&mut archive, "xl/workbook.xml", &mut actual_total)?;
    let meta_wb = parse_workbook(&wb_data)?;
    if meta_wb.sheets.is_empty() {
        return Err("workbook has no sheets".to_string());
    }
    let rels_data = if entry_exists(&mut archive, "xl/_rels/workbook.xml.rels") {
        Some(read_entry_capped(
            &mut archive,
            "xl/_rels/workbook.xml.rels",
            &mut actual_total,
        )?)
    } else {
        None
    };
    let rels = match &rels_data {
        Some(d) => parse_rels(d)?,
        None => HashMap::new(),
    };

    let shared_strings = if entry_exists(&mut archive, "xl/sharedStrings.xml") {
        let data = read_entry_capped(&mut archive, "xl/sharedStrings.xml", &mut actual_total)?;
        parse_shared_strings(&data)?
    } else {
        Vec::new()
    };

    let mut warnings = Vec::new();
    let mut sheets = Vec::new();
    for sm in &meta_wb.sheets {
        let (ty, target) = rels
            .get(&sm.rid)
            .map(|(t, tg)| (t.clone(), tg.clone()))
            .unwrap_or_default();
        let _ = ty;
        let entry = resolve_xl_target(&target);
        if !entry_exists(&mut archive, &entry) {
            // Fall back to the conventional name (some writers omit rels).
            let fallback = format!("xl/worksheets/sheet{}.xml", sm.sheet_id);
            if !entry_exists(&mut archive, &fallback) {
                return Err(format!(
                    "sheet '{}' (rId {}) points at missing part {entry}",
                    sm.name, sm.rid
                ));
            }
            let data = read_entry_capped(&mut archive, &fallback, &mut actual_total)?;
            sheets.push(parse_sheet(
                &data,
                sm.name.clone(),
                sm.hidden,
                &shared_strings,
                &mut warnings,
            )?);
            continue;
        }
        let data = read_entry_capped(&mut archive, &entry, &mut actual_total)?;
        sheets.push(parse_sheet(
            &data,
            sm.name.clone(),
            sm.hidden,
            &shared_strings,
            &mut warnings,
        )?);
    }

    let mut external_links = Vec::new();
    for rid in &meta_wb.external_rids {
        if let Some((_, target)) = rels.get(rid) {
            let entry = resolve_xl_target(target);
            if entry_exists(&mut archive, &entry) {
                let data = read_entry_capped(&mut archive, &entry, &mut actual_total)?;
                external_links.push(parse_external_link(
                    &data,
                    target.clone(),
                    &shared_strings,
                    &mut warnings,
                )?);
            } else {
                warnings.push(format!(
                    "external link rId {rid} points at missing part {entry}"
                ));
            }
        }
    }

    Ok(Workbook {
        sheets,
        defined_names: meta_wb.defined_names,
        external_links,
        full_calc_on_load: meta_wb.full_calc_on_load,
        calc_mode_manual: meta_wb.calc_mode_manual,
        parse_warnings: warnings,
    })
}

/// Full text dump of a workbook: every non-empty cell as
/// `Sheet!A1 = value` (formulas shown as `=formula`). This is the "old
/// way" an agent would have to read into context; the benchmark compares
/// its token cost against the audit report.
pub fn dump_text(wb: &Workbook) -> String {
    let mut out = String::new();
    for sheet in &wb.sheets {
        for ((row, col), cell) in &sheet.cells {
            let r = a1_ref(*row, *col);
            out.push_str(&sheet.name);
            out.push('!');
            out.push_str(&r);
            out.push_str(" = ");
            if let Some(f) = &cell.formula {
                out.push('=');
                out.push_str(f);
                out.push_str(" [cached: ");
                out.push_str(&cell.value.display());
                out.push(']');
            } else {
                out.push_str(&cell.value.display());
            }
            out.push('\n');
        }
    }
    for dn in &wb.defined_names {
        out.push_str(&format!("defined name {} = {}\n", dn.name, dn.refers_to));
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn dim_ref_parsing() {
        assert_eq!(parse_dim_ref("A1:F10"), Some((1, 1, 10, 6)));
        assert_eq!(parse_dim_ref("B2"), Some((2, 2, 2, 2)));
        assert_eq!(parse_dim_ref("F10:A1"), Some((1, 1, 10, 6)));
        assert_eq!(parse_dim_ref("nonsense"), None);
    }

    /// Audit finding H3: the total uncompressed-size cap must count the
    /// ACTUAL bytes read, not the central-directory declared sizes
    /// (which can lie — a file declaring 10 bytes per sheet while
    /// holding 45 MB each sailed past the cap). This tests the
    /// accumulation logic at small scale: a running total already near
    /// the cap must trip on a small entry, and a fresh total must grow
    /// by exactly the entry's real size.
    #[test]
    fn read_entry_capped_counts_actual_bytes() {
        let path = std::env::temp_dir().join("xlaudit-it-h3-count.xlsx");
        {
            let f = std::fs::File::create(&path).unwrap();
            let mut zip = zip::ZipWriter::new(f);
            let opts = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            zip.start_file("xl/workbook.xml", opts).unwrap();
            zip.write_all(b"<workbook/>").unwrap();
            zip.finish().unwrap();
        }
        let entry_len = "<workbook/>".len() as u64;
        let open = || ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
        // A running total already near the cap trips on a small entry.
        let mut near = MAX_TOTAL_UNCOMPRESSED_BYTES - 10;
        let err = read_entry_capped(&mut open(), "xl/workbook.xml", &mut near).unwrap_err();
        assert!(err.contains("over the"), "unexpected error: {err}");
        // A fresh total grows by exactly the entry's real size.
        let mut total = 0u64;
        let data = read_entry_capped(&mut open(), "xl/workbook.xml", &mut total).unwrap();
        assert_eq!(data, b"<workbook/>");
        assert_eq!(total, entry_len);
        let _ = std::fs::remove_file(&path);
    }
}
