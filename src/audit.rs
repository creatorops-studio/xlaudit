//! Workbook audit: broken refs, circular refs, volatile functions, cached
//! errors, inconsistent formulas, external links, stale cached values,
//! defined-name problems — all as machine-readable findings.
//!
//! The audit never trusts the workbook: every formula is parsed (failures
//! are findings, not panics), every reference is resolved against the
//! sheets that actually exist, and recalculation uses the limited engine
//! in recalc.rs (unsupported formulas are counted, not mis-evaluated).

use crate::formula::{self, Expr};
use crate::recalc::{Eval, Evaluator};
use crate::util::a1_ref;
use crate::xlsx::{CellValue, Sheet, Workbook};
use serde::Serialize;
use std::collections::{HashMap, HashSet};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum Severity {
    Error,
    Warning,
    Info,
}

#[derive(Debug, Clone, Serialize)]
pub struct Finding {
    pub severity: Severity,
    pub category: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sheet: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cell: Option<String>,
    pub message: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub detail: Option<String>,
}

impl Finding {
    fn error(category: &str, sheet: Option<String>, cell: Option<String>, message: String) -> Self {
        Finding {
            severity: Severity::Error,
            category: category.to_string(),
            sheet,
            cell,
            message,
            detail: None,
        }
    }
    fn warning(
        category: &str,
        sheet: Option<String>,
        cell: Option<String>,
        message: String,
    ) -> Self {
        Finding {
            severity: Severity::Warning,
            category: category.to_string(),
            sheet,
            cell,
            message,
            detail: None,
        }
    }
    fn info(category: &str, sheet: Option<String>, cell: Option<String>, message: String) -> Self {
        Finding {
            severity: Severity::Info,
            category: category.to_string(),
            sheet,
            cell,
            message,
            detail: None,
        }
    }
    fn with_detail(mut self, detail: String) -> Self {
        self.detail = Some(detail);
        self
    }
}

#[derive(Debug, Clone, Serialize)]
pub struct SheetSummary {
    pub name: String,
    pub hidden: bool,
    pub max_row: u32,
    pub max_col: u32,
    pub cells: usize,
    pub formulas: usize,
    pub values: usize,
    pub cached_errors: usize,
    pub merges: usize,
    pub data_validations: usize,
}

#[derive(Debug, Clone, Serialize)]
pub struct DefinedNameSummary {
    pub name: String,
    pub scope: Option<String>,
    pub refers_to: String,
    pub used: bool,
}

#[derive(Debug, Clone, Serialize)]
pub struct ExternalLinkSummary {
    pub target: String,
    pub sheets: Vec<String>,
    pub cached_cells: usize,
}

#[derive(Debug, Clone, Serialize, Default)]
pub struct SummaryCounts {
    pub errors: usize,
    pub warnings: usize,
    pub infos: usize,
    pub cells: usize,
    pub formulas: usize,
    pub cached_errors: usize,
    pub volatile_formulas: usize,
    pub external_references: usize,
    pub recalc_checked: usize,
    pub recalc_mismatch: usize,
    pub recalc_unsupported: usize,
    pub recalc_circular: usize,
}

#[derive(Debug, Clone, Serialize)]
pub struct AuditReport {
    pub file: String,
    pub sheets: Vec<SheetSummary>,
    pub defined_names: Vec<DefinedNameSummary>,
    pub external_links: Vec<ExternalLinkSummary>,
    pub findings: Vec<Finding>,
    pub summary: SummaryCounts,
    pub full_calc_on_load: bool,
    pub calc_mode_manual: bool,
    pub parse_warnings: Vec<String>,
}

impl AuditReport {
    pub fn error_count(&self) -> usize {
        self.summary.errors
    }
}

/// A parsed formula cell, keyed for the dependency graph.
type CellKey = (usize, u32, u32); // (sheet_idx, row, col)

/// Parse every formula once; failures become findings, successes feed the
/// graph, the inconsistency check and the recalc pass.
struct ParsedFormulas {
    exprs: HashMap<CellKey, Expr>,
    parse_failures: Vec<(CellKey, String)>,
}

fn parse_all(wb: &Workbook, findings: &mut Vec<Finding>) -> ParsedFormulas {
    let mut exprs = HashMap::new();
    let mut parse_failures = Vec::new();
    for (si, sheet) in wb.sheets.iter().enumerate() {
        for ((row, col), cell) in sheet.formula_cells() {
            let key = (si, row, col);
            let Some(f) = &cell.formula else { continue };
            match formula::parse_formula(f) {
                Ok(e) => {
                    exprs.insert(key, e);
                }
                Err(msg) => {
                    findings.push(
                        Finding::error(
                            "unparsable_formula",
                            Some(sheet.name.clone()),
                            Some(a1_ref(row, col)),
                            format!("formula could not be parsed: {msg}"),
                        )
                        .with_detail(format!("formula: ={f}")),
                    );
                    parse_failures.push((key, msg));
                }
            }
        }
    }
    ParsedFormulas {
        exprs,
        parse_failures,
    }
}

/// Collect precedent edges from an expression into `out`:
/// `Cell` -> the single cell; `Range` -> every formula cell inside the
/// rect; `SheetRange` -> every formula cell in the sheet span; `Name` ->
/// resolved defined name (recursion capped); `External` -> recorded, no
/// edge (external books are not loaded).
fn collect_precedents(
    wb: &Workbook,
    expr: &Expr,
    from_sheet: usize,
    out: &mut HashSet<CellKey>,
    ext_refs: &mut Vec<String>,
    depth: usize,
) {
    if depth > 8 {
        return;
    }
    match expr {
        Expr::Cell {
            sheet, col, row, ..
        } => {
            // A reference to a sheet that does not exist is a broken ref
            // (reported by check_references) — never fall back to the
            // current sheet, or a broken ref would look like a cycle.
            let idx = match sheet {
                Some(s) => match wb.sheet_index_by_name(s) {
                    Some(i) => i,
                    None => return,
                },
                None => from_sheet,
            };
            if let Some(sh) = wb.sheets.get(idx) {
                if sh
                    .cells
                    .get(&(*row, *col))
                    .map(|c| c.formula.is_some())
                    .unwrap_or(false)
                {
                    out.insert((idx, *row, *col));
                }
            }
        }
        Expr::Range { sheet, start, end } => {
            let idx = match sheet {
                Some(s) => match wb.sheet_index_by_name(s) {
                    Some(i) => i,
                    None => return,
                },
                None => from_sheet,
            };
            if let Some(sh) = wb.sheets.get(idx) {
                collect_range_precedents(sh, idx, *start, *end, out);
            }
        }
        Expr::SheetRange {
            first,
            last,
            start,
            end,
            ..
        } => {
            let mut in_span = false;
            for (idx, sh) in wb.sheets.iter().enumerate() {
                if sh.name.eq_ignore_ascii_case(first) {
                    in_span = true;
                }
                if in_span {
                    collect_range_precedents(sh, idx, *start, *end, out);
                }
                if sh.name.eq_ignore_ascii_case(last) {
                    break;
                }
            }
        }
        Expr::External { book, .. } | Expr::ExternalRange { book, .. } => {
            ext_refs.push(book.clone());
        }
        Expr::Name(name) => {
            if let Some(dn) = wb
                .defined_names
                .iter()
                .find(|d| d.name.eq_ignore_ascii_case(name))
            {
                let refers = dn
                    .refers_to
                    .trim()
                    .strip_prefix('=')
                    .unwrap_or(dn.refers_to.trim());
                if let Ok(e) = formula::parse_formula(refers) {
                    collect_precedents(wb, &e, from_sheet, out, ext_refs, depth + 1);
                }
            }
        }
        Expr::Func { args, .. } => {
            for a in args {
                collect_precedents(wb, a, from_sheet, out, ext_refs, depth);
            }
        }
        Expr::Bin { l, r, .. } => {
            collect_precedents(wb, l, from_sheet, out, ext_refs, depth);
            collect_precedents(wb, r, from_sheet, out, ext_refs, depth);
        }
        Expr::Unary { e, .. } | Expr::Percent(e) => {
            collect_precedents(wb, e, from_sheet, out, ext_refs, depth);
        }
        _ => {}
    }
}

/// Find cycles in the formula dependency graph. Returns each cycle as a
/// list of cells (in evaluation order), deduplicated, capped at 20.
///
/// The DFS is iterative, with an explicit work stack (audit finding
/// H1): the recursive version recursed once per cell of a dependency
/// chain and overflowed the stack at ~20,000 cells. A frame is
/// (cell, next neighbour index to visit); `stack` is the current DFS
/// path, kept in lockstep with `frames`.
fn find_cycles(wb: &Workbook, parsed: &ParsedFormulas) -> Vec<Vec<CellKey>> {
    let mut edges: HashMap<CellKey, Vec<CellKey>> = HashMap::new();
    for (key, expr) in &parsed.exprs {
        let mut out = HashSet::new();
        let mut ext = Vec::new();
        collect_precedents(wb, expr, key.0, &mut out, &mut ext, 0);
        edges.insert(*key, out.into_iter().collect());
    }
    let mut color: HashMap<CellKey, u8> = HashMap::new(); // 0 white, 1 gray, 2 black
    let mut stack: Vec<CellKey> = Vec::new();
    let mut cycles: Vec<Vec<CellKey>> = Vec::new();
    let mut seen: HashSet<String> = HashSet::new();

    let mut keys: Vec<CellKey> = parsed.exprs.keys().copied().collect();
    keys.sort();
    for start in keys {
        if color.get(&start).copied().unwrap_or(0) != 0 {
            continue;
        }
        let mut frames: Vec<(CellKey, usize)> = vec![(start, 0)];
        color.insert(start, 1);
        stack.push(start);
        while let Some(&(node, _)) = frames.last() {
            let i = frames.last().unwrap().1;
            let neigh: &[CellKey] = edges.get(&node).map(|v| v.as_slice()).unwrap_or(&[]);
            if i >= neigh.len() {
                // All neighbours visited: finish this node.
                frames.pop();
                stack.pop();
                color.insert(node, 2);
                continue;
            }
            let n = neigh[i];
            frames.last_mut().unwrap().1 = i + 1;
            match color.get(&n).copied().unwrap_or(0) {
                0 => {
                    color.insert(n, 1);
                    stack.push(n);
                    frames.push((n, 0));
                }
                1 => {
                    // Back edge: cycle = stack from n onward.
                    if let Some(pos) = stack.iter().position(|k| *k == n) {
                        let mut cyc: Vec<CellKey> = stack[pos..].to_vec();
                        cyc.sort();
                        let key = format!("{cyc:?}");
                        if seen.insert(key) && cycles.len() < 20 {
                            cycles.push(stack[pos..].to_vec());
                        }
                    }
                }
                _ => {}
            }
        }
    }
    cycles
}

/// Precedents inside one rectangular range: only cells that exist (and
/// hold a formula) can be precedents. A full-grid range (A1:XFD1048576,
/// ~17 billion cells) used to scan one row at a time — 1,048,576 BTree
/// lookups per formula, ~0.12 s each, so 200 such formulas took 23 s
/// (audit finding M1). Past the expansion cap, scan the cells that
/// actually exist in the row band once, and keep only the ones inside
/// the column span — the same set, without the per-row lookups.
fn collect_range_precedents(
    sh: &Sheet,
    idx: usize,
    start: (u32, u32),
    end: (u32, u32),
    out: &mut HashSet<CellKey>,
) {
    let rows = (end.0 - start.0 + 1) as u64;
    let cols = (end.1 - start.1 + 1) as u64;
    if rows * cols <= crate::util::MAX_RANGE_EXPANSION as u64 {
        // Row-major keys: scan one row at a time, or a lexicographic
        // tuple range would also pick up other columns' cells that sort
        // between the two corners.
        for r in start.0..=end.0 {
            for ((r, c), cell) in sh.cells.range((r, start.1)..=(r, end.1)) {
                if cell.formula.is_some() {
                    out.insert((idx, *r, *c));
                }
            }
        }
    } else {
        for ((r, c), cell) in sh.cells.range((start.0, 0)..=(end.0, u32::MAX)) {
            if *c >= start.1 && *c <= end.1 && cell.formula.is_some() {
                out.insert((idx, *r, *c));
            }
        }
    }
}

/// Check every reference inside an expression for broken targets.
fn check_references(
    wb: &Workbook,
    expr: &Expr,
    sheet_name: &str,
    cell_ref: &str,
    findings: &mut Vec<Finding>,
) {
    match expr {
        Expr::Cell { sheet, .. } => {
            if let Some(s) = sheet {
                if wb.sheet_by_name(s).is_none() {
                    findings.push(Finding::error(
                        "broken_ref",
                        Some(sheet_name.to_string()),
                        Some(cell_ref.to_string()),
                        format!("formula refers to missing sheet '{s}'"),
                    ));
                }
            }
        }
        Expr::Range { sheet, .. } => {
            if let Some(s) = sheet {
                if wb.sheet_by_name(s).is_none() {
                    findings.push(Finding::error(
                        "broken_ref",
                        Some(sheet_name.to_string()),
                        Some(cell_ref.to_string()),
                        format!("formula refers to missing sheet '{s}'"),
                    ));
                }
            }
        }
        Expr::SheetRange { first, last, .. } => {
            if wb.sheet_by_name(first).is_none() {
                findings.push(Finding::error(
                    "broken_ref",
                    Some(sheet_name.to_string()),
                    Some(cell_ref.to_string()),
                    format!("3-D reference starts at missing sheet '{first}'"),
                ));
            }
            if wb.sheet_by_name(last).is_none() {
                findings.push(Finding::error(
                    "broken_ref",
                    Some(sheet_name.to_string()),
                    Some(cell_ref.to_string()),
                    format!("3-D reference ends at missing sheet '{last}'"),
                ));
            }
        }
        Expr::External { book, sheet, .. } | Expr::ExternalRange { book, sheet, .. } => {
            // `book` is the 1-based index of the <externalReference> in
            // workbook.xml — NOT a filename. Compare it against the
            // links in document order.
            let n: Option<usize> = book.parse().ok();
            let link = n.and_then(|n| {
                if (1..=wb.external_links.len()).contains(&n) {
                    Some(&wb.external_links[n - 1])
                } else {
                    None
                }
            });
            match link {
                None => {
                    findings.push(Finding::warning(
                        "external_link",
                        Some(sheet_name.to_string()),
                        Some(cell_ref.to_string()),
                        format!(
                            "formula refers to external book '{book}' with no cached external link in this file"
                        ),
                    ));
                }
                Some(l) => {
                    let sheet_in_link = sheet.as_deref().unwrap_or("");
                    if !l
                        .sheet_names
                        .iter()
                        .any(|s| s.eq_ignore_ascii_case(sheet_in_link))
                    {
                        findings.push(Finding::warning(
                            "external_link",
                            Some(sheet_name.to_string()),
                            Some(cell_ref.to_string()),
                            format!(
                                "external book '{book}' has no sheet '{sheet_in_link}' in its cached link"
                            ),
                        ));
                    } else if let Expr::External { col, row, .. } = expr {
                        let sid = l
                            .sheet_names
                            .iter()
                            .position(|s| s.eq_ignore_ascii_case(sheet_in_link))
                            .unwrap_or(0) as u32;
                        if !l
                            .cached
                            .get(&sid)
                            .map(|m| m.contains_key(&(*row, *col)))
                            .unwrap_or(false)
                        {
                            findings.push(Finding::warning(
                                "external_link",
                                Some(sheet_name.to_string()),
                                Some(cell_ref.to_string()),
                                format!(
                                    "no cached value for '{sheet_in_link}'!{} in external book '{book}' — the value cannot be verified offline",
                                    a1_ref(*row, *col)
                                ),
                            ));
                        }
                    }
                }
            }
        }
        Expr::Name(name) => {
            if !wb
                .defined_names
                .iter()
                .any(|d| d.name.eq_ignore_ascii_case(name))
            {
                findings.push(Finding::error(
                    "broken_ref",
                    Some(sheet_name.to_string()),
                    Some(cell_ref.to_string()),
                    format!("formula refers to undefined name '{name}'"),
                ));
            }
        }
        Expr::Err(e) if e == "#REF!" => {
            findings.push(Finding::error(
                "broken_ref",
                Some(sheet_name.to_string()),
                Some(cell_ref.to_string()),
                "formula contains #REF! (a reference was deleted)".to_string(),
            ));
        }
        Expr::Func { args, .. } => {
            for a in args {
                check_references(wb, a, sheet_name, cell_ref, findings);
            }
        }
        Expr::Bin { l, r, .. } => {
            check_references(wb, l, sheet_name, cell_ref, findings);
            check_references(wb, r, sheet_name, cell_ref, findings);
        }
        Expr::Unary { e, .. } | Expr::Percent(e) => {
            check_references(wb, e, sheet_name, cell_ref, findings);
        }
        _ => {}
    }
}

/// Flag direct arithmetic operands that point at blank cells.
fn check_empty_refs(
    wb: &Workbook,
    expr: &Expr,
    sheet_idx: usize,
    sheet_name: &str,
    cell_ref: &str,
    findings: &mut Vec<Finding>,
) {
    use crate::formula::BinOp;
    if let Expr::Bin { op, l, r } = expr {
        if matches!(
            op,
            BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div | BinOp::Pow
        ) {
            for side in [l.as_ref(), r.as_ref()] {
                if let Expr::Cell {
                    sheet, col, row, ..
                } = side
                {
                    let idx = match sheet {
                        Some(s) => wb.sheet_index_by_name(s).unwrap_or(sheet_idx),
                        None => sheet_idx,
                    };
                    let blank = wb
                        .sheets
                        .get(idx)
                        .and_then(|sh| sh.cells.get(&(*row, *col)))
                        .map(|c| matches!(c.value, CellValue::Empty) && c.formula.is_none())
                        .unwrap_or(true);
                    if blank {
                        findings.push(Finding::warning(
                            "empty_ref",
                            Some(sheet_name.to_string()),
                            Some(cell_ref.to_string()),
                            format!(
                                "arithmetic on blank cell {} (Excel treats it as 0 — usually a missing input)",
                                match sheet {
                                    Some(s) => format!("{s}!{}", a1_ref(*row, *col)),
                                    None => a1_ref(*row, *col),
                                }
                            ),
                        ));
                    }
                }
            }
        }
        check_empty_refs(wb, l, sheet_idx, sheet_name, cell_ref, findings);
        check_empty_refs(wb, r, sheet_idx, sheet_name, cell_ref, findings);
    } else {
        match expr {
            Expr::Func { args, .. } => {
                for a in args {
                    check_empty_refs(wb, a, sheet_idx, sheet_name, cell_ref, findings);
                }
            }
            Expr::Unary { e, .. } | Expr::Percent(e) => {
                check_empty_refs(wb, e, sheet_idx, sheet_name, cell_ref, findings);
            }
            _ => {}
        }
    }
}

/// Is this formula an aggregate (SUM/AVERAGE/...) over a range in the same
/// column? Such "total" rows are exempt from the inconsistent-formula
/// check — they are supposed to differ from the rows above them.
fn is_column_total(expr: &Expr, col: u32) -> bool {
    match expr {
        Expr::Func { name, args } => {
            if !matches!(
                name.as_str(),
                "SUM" | "AVERAGE" | "MIN" | "MAX" | "COUNT" | "COUNTA" | "SUBTOTAL"
            ) {
                return false;
            }
            args.iter().any(|a| match a {
                Expr::Range { start, end, .. } => start.1 == col && end.1 == col,
                _ => false,
            })
        }
        _ => false,
    }
}

fn check_inconsistent_formulas(
    wb: &Workbook,
    parsed: &ParsedFormulas,
    findings: &mut Vec<Finding>,
) {
    for (si, sheet) in wb.sheets.iter().enumerate() {
        // Group formula cells by column.
        let mut by_col: HashMap<u32, Vec<(u32, String)>> = HashMap::new();
        for ((row, col), _cell) in sheet.formula_cells() {
            if let Some(expr) = parsed.exprs.get(&(si, row, col)) {
                let pattern = formula::normalize_r1c1(expr, row, col);
                by_col.entry(col).or_default().push((row, pattern));
            }
        }
        for (col, mut cells) in by_col {
            cells.sort_by_key(|(row, _)| *row);
            // Split into runs of consecutive rows.
            let mut runs: Vec<Vec<(u32, String)>> = Vec::new();
            for item in cells {
                match runs.last_mut() {
                    Some(run) if run.last().map(|(r, _)| *r + 1 == item.0).unwrap_or(false) => {
                        run.push(item);
                    }
                    _ => runs.push(vec![item]),
                }
            }
            for run in runs {
                if run.len() < 3 {
                    continue;
                }
                let mut counts: HashMap<&str, usize> = HashMap::new();
                for (_, p) in &run {
                    *counts.entry(p.as_str()).or_default() += 1;
                }
                let (dominant, dominant_n) = counts
                    .iter()
                    .max_by_key(|(_, n)| **n)
                    .map(|(p, n)| (*p, *n))
                    .unwrap();
                if dominant_n * 5 < run.len() * 3 {
                    continue; // no dominant pattern (>= 60%)
                }
                for (row, pattern) in &run {
                    if pattern != dominant {
                        let count = counts[pattern.as_str()];
                        if count > 1 {
                            continue; // a repeated minority pattern is a second block, not an outlier
                        }
                        let expr = parsed.exprs.get(&(si, *row, col));
                        if expr.map(|e| is_column_total(e, col)).unwrap_or(false) {
                            continue; // total row
                        }
                        findings.push(
                            Finding::warning(
                                "inconsistent_formula",
                                Some(sheet.name.clone()),
                                Some(a1_ref(*row, col)),
                                format!(
                                    "formula differs from the {dominant_n} other formulas in this column run (pattern {pattern} vs dominant {dominant})"
                                ),
                            )
                            .with_detail(format!(
                                "column {} rows {}–{} share one pattern; this cell does not",
                                crate::util::col_to_letters(col),
                                run.first().map(|(r, _)| *r).unwrap_or(0),
                                run.last().map(|(r, _)| *r).unwrap_or(0)
                            )),
                        );
                    }
                }
            }
        }
    }
}

pub fn audit_workbook(wb: &Workbook, file_label: &str) -> AuditReport {
    let mut findings: Vec<Finding> = Vec::new();
    let mut counts = SummaryCounts::default();

    // Parse warnings from the reader.
    for w in &wb.parse_warnings {
        findings.push(Finding::warning("parse_warning", None, None, w.clone()));
    }
    if wb.full_calc_on_load {
        findings.push(Finding::info(
            "structure",
            None,
            None,
            "workbook requests a full recalculation on load (calcPr fullCalcOnLoad) — cached values may be stale".to_string(),
        ));
    }
    if wb.calc_mode_manual {
        findings.push(Finding::warning(
            "structure",
            None,
            None,
            "workbook is in manual calculation mode — cached values may be stale until someone recalculates".to_string(),
        ));
    }

    // Per-sheet summaries + cached-error findings.
    let mut sheets_summary = Vec::new();
    for sheet in &wb.sheets {
        let mut formulas = 0;
        let mut values = 0;
        let mut cached_errors = 0;
        let (max_row, max_col) = sheet.max_row_col();
        for cell in sheet.cells.values() {
            if cell.formula.is_some() {
                formulas += 1;
            } else {
                values += 1;
            }
            if cell.value.is_error() {
                cached_errors += 1;
                counts.cached_errors += 1;
            }
        }
        if sheet.hidden && formulas > 0 {
            findings.push(Finding::info(
                "structure",
                Some(sheet.name.clone()),
                None,
                format!(
                    "hidden sheet contains {formulas} formulas — check nothing important hides here"
                ),
            ));
        }
        sheets_summary.push(SheetSummary {
            name: sheet.name.clone(),
            hidden: sheet.hidden,
            max_row,
            max_col,
            cells: sheet.cells.len(),
            formulas,
            values,
            cached_errors,
            merges: sheet.merges.len(),
            data_validations: sheet.data_validation_count,
        });
        counts.cells += sheet.cells.len();
        counts.formulas += formulas;
    }

    // Parse all formulas once.
    let parsed = parse_all(wb, &mut findings);
    let _ = &parsed.parse_failures;

    // Per-formula checks.
    let mut used_names: HashSet<String> = HashSet::new();
    for (key, expr) in &parsed.exprs {
        let (si, row, col) = *key;
        let sheet = &wb.sheets[si];
        let cell_ref = a1_ref(row, col);
        let cell = &sheet.cells[&(row, col)];

        // Collect used defined names.
        collect_names(expr, &mut used_names);

        // #REF! / broken references.
        check_references(wb, expr, &sheet.name, &cell_ref, &mut findings);

        // Volatile functions.
        let vols = formula::uses_volatile(expr);
        if !vols.is_empty() {
            counts.volatile_formulas += 1;
            findings.push(Finding::warning(
                "volatile_function",
                Some(sheet.name.clone()),
                Some(cell_ref.clone()),
                format!(
                    "uses volatile function(s) {} — recalculates on every pass, cached value goes stale silently",
                    vols.join(", ")
                ),
            ));
        }

        // Cached error value.
        if let CellValue::Error(e) = &cell.value {
            findings.push(Finding::error(
                "cached_error",
                Some(sheet.name.clone()),
                Some(cell_ref.clone()),
                format!("formula's cached value is the error {e}"),
            ));
        }

        // Data-table and array formulas: the limited recalc engine does
        // not evaluate data tables at all, and array formulas only at
        // their top-left cell — say so instead of silently skipping.
        match cell.kind {
            crate::xlsx::FormulaKind::DataTable => {
                findings.push(Finding::info(
                    "unsupported_formula",
                    Some(sheet.name.clone()),
                    Some(cell_ref.clone()),
                    "data-table formula — not evaluated by the limited recalc engine".to_string(),
                ));
            }
            crate::xlsx::FormulaKind::Array => {
                findings.push(Finding::info(
                    "unsupported_formula",
                    Some(sheet.name.clone()),
                    Some(cell_ref.clone()),
                    "array formula — recalculated at its top-left cell only".to_string(),
                ));
            }
            _ => {}
        }

        // Long formula.
        if let Some(f) = &cell.formula {
            if f.chars().count() > 1000 {
                findings.push(Finding::info(
                    "long_formula",
                    Some(sheet.name.clone()),
                    Some(cell_ref.clone()),
                    format!(
                        "formula is {} chars — long formulas are hard to review",
                        f.chars().count()
                    ),
                ));
            }
        }

        // Arithmetic on blank cells.
        check_empty_refs(wb, expr, si, &sheet.name, &cell_ref, &mut findings);

        // External references count.
        let mut ext = Vec::new();
        let mut prec = HashSet::new();
        collect_precedents(wb, expr, si, &mut prec, &mut ext, 0);
        counts.external_references += ext.len();
    }

    // Circular references.
    let cycles = find_cycles(wb, &parsed);
    for cycle in &cycles {
        let cells: Vec<String> = cycle
            .iter()
            .map(|(si, r, c)| format!("{}!{}", wb.sheets[*si].name, a1_ref(*r, *c)))
            .collect();
        let first = cycle[0];
        findings.push(Finding::error(
            "circular_ref",
            Some(wb.sheets[first.0].name.clone()),
            Some(a1_ref(first.1, first.2)),
            format!("circular reference: {}", cells.join(" -> ")),
        ));
    }
    let circular_cells: HashSet<CellKey> = cycles.iter().flatten().copied().collect();

    // Inconsistent formulas.
    check_inconsistent_formulas(wb, &parsed, &mut findings);

    // Stale cached values via the limited recalc engine.
    let mut ev = Evaluator::new(wb);
    for (key, _expr) in &parsed.exprs {
        let (si, row, col) = *key;
        if circular_cells.contains(key) {
            counts.recalc_circular += 1;
            continue;
        }
        let sheet = &wb.sheets[si];
        let cell = &sheet.cells[&(row, col)];
        match ev.eval_cell(si, row, col) {
            Eval::Value(v) => {
                counts.recalc_checked += 1;
                // A formula with no cached value has nothing to go stale
                // against — the file simply has not been calculated yet.
                if matches!(cell.value, CellValue::Empty) {
                    continue;
                }
                if !crate::recalc::values_agree(&cell.value, &v, 1e-9) {
                    // A formula whose cached value is an error is already
                    // reported as cached_error; only report genuine drift.
                    if !cell.value.is_error() {
                        counts.recalc_mismatch += 1;
                        findings.push(
                            Finding::warning(
                                "stale_cached_value",
                                Some(sheet.name.clone()),
                                Some(a1_ref(row, col)),
                                format!(
                                    "cached value {} does not match recalculated {}",
                                    cell.value.display(),
                                    v.display()
                                ),
                            )
                            .with_detail(format!(
                                "formula: ={}",
                                cell.formula.clone().unwrap_or_default()
                            )),
                        );
                    }
                }
            }
            Eval::Unsupported(_) => {
                counts.recalc_unsupported += 1;
            }
            Eval::Circular => {
                counts.recalc_circular += 1;
            }
        }
    }

    // Defined names.
    let mut defined_summaries = Vec::new();
    for dn in &wb.defined_names {
        let used = used_names.contains(&dn.name.to_ascii_uppercase());
        // Validate the reference target.
        let refers = dn
            .refers_to
            .trim()
            .strip_prefix('=')
            .unwrap_or(dn.refers_to.trim());
        if let Some((sheet_name, a1)) = refers.split_once('!') {
            let sheet_name = sheet_name.trim_matches('\'');
            if wb.sheet_by_name(sheet_name).is_none() {
                findings.push(Finding::error(
                    "defined_name",
                    None,
                    None,
                    format!(
                        "defined name '{}' refers to missing sheet '{sheet_name}'",
                        dn.name
                    ),
                ));
            } else if crate::util::parse_a1(a1.trim_matches('$')).is_none() && !refers.contains(':')
            {
                findings.push(Finding::warning(
                    "defined_name",
                    None,
                    None,
                    format!(
                        "defined name '{}' has an unusual target '{refers}'",
                        dn.name
                    ),
                ));
            }
        } else if !used && !refers.is_empty() {
            // A name pointing at a constant is fine; only flag unused
            // range names.
            if crate::util::parse_a1(refers.trim_matches('$')).is_some() {
                findings.push(Finding::info(
                    "defined_name",
                    None,
                    None,
                    format!("defined name '{}' is never used by any formula", dn.name),
                ));
            }
        }
        defined_summaries.push(DefinedNameSummary {
            name: dn.name.clone(),
            scope: dn.scope.clone(),
            refers_to: dn.refers_to.clone(),
            used,
        });
    }

    // External links.
    let mut external_summaries = Vec::new();
    for link in &wb.external_links {
        let cached_cells: usize = link.cached.values().map(|m| m.len()).sum();
        external_summaries.push(ExternalLinkSummary {
            target: link.target.clone(),
            sheets: link.sheet_names.clone(),
            cached_cells,
        });
    }
    if !wb.external_links.is_empty() {
        findings.push(Finding::info(
            "external_link",
            None,
            None,
            format!(
                "workbook links to {} external book(s); only cached values were read — linked files were never opened",
                wb.external_links.len()
            ),
        ));
    }

    counts.errors = findings
        .iter()
        .filter(|f| f.severity == Severity::Error)
        .count();
    counts.warnings = findings
        .iter()
        .filter(|f| f.severity == Severity::Warning)
        .count();
    counts.infos = findings
        .iter()
        .filter(|f| f.severity == Severity::Info)
        .count();

    AuditReport {
        file: file_label.to_string(),
        sheets: sheets_summary,
        defined_names: defined_summaries,
        external_links: external_summaries,
        findings,
        summary: counts,
        full_calc_on_load: wb.full_calc_on_load,
        calc_mode_manual: wb.calc_mode_manual,
        parse_warnings: wb.parse_warnings.clone(),
    }
}

fn collect_names(expr: &Expr, out: &mut HashSet<String>) {
    match expr {
        Expr::Name(n) => {
            out.insert(n.to_ascii_uppercase());
        }
        Expr::Func { args, .. } => {
            for a in args {
                collect_names(a, out);
            }
        }
        Expr::Bin { l, r, .. } => {
            collect_names(l, out);
            collect_names(r, out);
        }
        Expr::Unary { e, .. } | Expr::Percent(e) => collect_names(e, out),
        _ => {}
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xlsx::{Cell, FormulaKind, Sheet, Workbook};
    use std::collections::BTreeMap;

    fn cell_num(n: f64) -> Cell {
        Cell {
            value: CellValue::Number(n),
            formula: None,
            kind: FormulaKind::Normal,
        }
    }
    fn cell_fml(f: &str, cached: CellValue) -> Cell {
        Cell {
            value: cached,
            formula: Some(f.to_string()),
            kind: FormulaKind::Normal,
        }
    }

    fn test_wb() -> Workbook {
        let mut cells = BTreeMap::new();
        cells.insert((1, 1), cell_num(10.0));
        cells.insert((1, 2), cell_num(20.0));
        cells.insert((2, 1), cell_fml("A1+B1", CellValue::Number(30.0)));
        cells.insert(
            (2, 2),
            cell_fml("NOW()", CellValue::Text("2026-01-01".into())),
        );
        cells.insert((2, 3), cell_fml("Missing!A1", CellValue::Number(0.0)));
        cells.insert((3, 1), cell_fml("A3+1", CellValue::Number(0.0))); // self-cycle
        Workbook {
            sheets: vec![Sheet {
                name: "Sheet1".to_string(),
                hidden: false,
                cells,
                dimension: None,
                merges: vec![],
                data_validation_count: 0,
            }],
            defined_names: vec![],
            external_links: vec![],
            full_calc_on_load: false,
            calc_mode_manual: false,
            parse_warnings: vec![],
        }
    }

    #[test]
    fn audit_flags_known_issues() {
        let wb = test_wb();
        let report = audit_workbook(&wb, "test.xlsx");
        let cats: Vec<&str> = report
            .findings
            .iter()
            .map(|f| f.category.as_str())
            .collect();
        assert!(cats.contains(&"broken_ref"), "missing broken_ref: {cats:?}");
        assert!(
            cats.contains(&"volatile_function"),
            "missing volatile: {cats:?}"
        );
        assert!(cats.contains(&"circular_ref"), "missing circular: {cats:?}");
        assert!(report.summary.errors >= 2);
    }
}
