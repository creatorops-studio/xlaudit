//! Integration tests: build real .xlsx fixtures in-test (zip + hand-written
//! OOXML parts), run the CLI end to end, and check exit codes + JSON.
//!
//! The fixture builder writes minimal but spec-shaped workbooks: workbook.xml
//! (sheets + defined names), sharedStrings.xml, and one worksheet XML per
//! sheet. LibreOffice is used separately (see examples/build_samples.py) to
//! produce realistic files with cached values.

use std::io::Write;
use std::path::PathBuf;
use std::process::Command;

use zip::write::SimpleFileOptions;

fn bin() -> PathBuf {
    PathBuf::from(env!("CARGO_BIN_EXE_xlaudit"))
}

fn tmp(name: &str) -> PathBuf {
    let p = std::env::temp_dir().join(format!("xlaudit-it-{name}.xlsx"));
    let _ = std::fs::remove_file(&p);
    p
}

fn run(args: &[&str]) -> (i32, String, String) {
    let out = Command::new(bin())
        .args(args)
        .output()
        .expect("failed to run xlaudit");
    (
        out.status.code().unwrap_or(-1),
        String::from_utf8_lossy(&out.stdout).into_owned(),
        String::from_utf8_lossy(&out.stderr).into_owned(),
    )
}

/// One cell in a fixture sheet: (A1 ref, formula without '=', cached value).
/// cached is the literal `<v>` text, or None for a string cell (uses
/// sharedStrings index 0 = "hello"). `cell_type` is the `t` attribute of
/// the `<c>` element (e.g. "e" for a cached error value).
struct CellSpec<'a> {
    r: &'a str,
    formula: Option<&'a str>,
    cached: Option<&'a str>,
    is_string: bool,
    cell_type: Option<&'a str>,
    /// Inline string value (t="inlineStr"): the cell holds this text
    /// directly, not a shared-string index. Used for values the shared
    /// table cannot express (a 100 KB string, ANSI escapes).
    inline_text: Option<String>,
}

fn cell<'a>(r: &'a str, formula: Option<&'a str>, cached: Option<&'a str>) -> CellSpec<'a> {
    CellSpec {
        r,
        formula,
        cached,
        is_string: false,
        cell_type: None,
        inline_text: None,
    }
}

/// A cell whose cached value is an Excel error (t="e"), e.g. #DIV/0!.
fn err_cell<'a>(r: &'a str, formula: Option<&'a str>, cached: Option<&'a str>) -> CellSpec<'a> {
    CellSpec {
        r,
        formula,
        cached,
        is_string: false,
        cell_type: Some("e"),
        inline_text: None,
    }
}

fn str_cell(r: &str) -> CellSpec<'_> {
    CellSpec {
        r,
        formula: None,
        cached: None,
        is_string: true,
        cell_type: None,
        inline_text: None,
    }
}

/// A cell holding an inline string (no formula, no cached number).
fn inline_str_cell(r: &str, text: String) -> CellSpec<'_> {
    CellSpec {
        r,
        formula: None,
        cached: None,
        is_string: false,
        cell_type: None,
        inline_text: Some(text),
    }
}

struct SheetSpec<'a> {
    name: &'a str,
    cells: Vec<CellSpec<'a>>,
    /// Optional shared-formula master: (master ref, formula, si, cached value).
    shared_master: Option<(&'a str, &'a str, u32, Option<&'a str>)>,
    /// Cells that belong to a shared group: (ref, si, cached value).
    shared_cells: Vec<(&'a str, u32, Option<&'a str>)>,
}

fn sheet<'a>(name: &'a str, cells: Vec<CellSpec<'a>>) -> SheetSpec<'a> {
    SheetSpec {
        name,
        cells,
        shared_master: None,
        shared_cells: vec![],
    }
}

fn sheet_xml(spec: &SheetSpec) -> String {
    let mut rows = String::new();
    // Group cells by row number for well-formed XML.
    let mut by_row: Vec<(u32, Vec<&CellSpec>)> = vec![];
    for c in &spec.cells {
        let row: u32 =
            c.r.trim_start_matches(|ch: char| ch.is_ascii_alphabetic())
                .parse()
                .unwrap();
        if let Some(e) = by_row.iter_mut().find(|(r, _)| *r == row) {
            e.1.push(c);
        } else {
            by_row.push((row, vec![c]));
        }
    }
    by_row.sort_by_key(|(r, _)| *r);
    for (row, cells) in by_row {
        rows.push_str(&format!("<row r=\"{row}\">"));
        for c in cells {
            if let Some(text) = &c.inline_text {
                rows.push_str(&format!(
                    "<c r=\"{}\" t=\"inlineStr\"><is><t>{}</t></is></c>",
                    c.r,
                    xml_escape(text)
                ));
                continue;
            }
            let t = c
                .cell_type
                .map(|t| format!(" t=\"{t}\""))
                .unwrap_or_default();
            rows.push_str(&format!("<c r=\"{}\"{}>", c.r, t));
            if let Some(f) = c.formula {
                rows.push_str(&format!("<f>{}</f>", xml_escape(f)));
            }
            if c.is_string {
                rows.push_str("<v>0</v>");
            } else if let Some(v) = c.cached {
                rows.push_str(&format!("<v>{v}</v>"));
            }
            rows.push_str("</c>");
        }
        rows.push_str("</row>");
    }
    // Shared-formula cells (no <f> text, only the si reference).
    for (r, si, cached) in &spec.shared_cells {
        let row: u32 = r
            .trim_start_matches(|ch: char| ch.is_ascii_alphabetic())
            .parse()
            .unwrap();
        let v = cached.map(|v| format!("<v>{v}</v>")).unwrap_or_default();
        rows.push_str(&format!(
            "<row r=\"{row}\"><c r=\"{r}\"><f t=\"shared\" si=\"{si}\"/>{v}</c></row>"
        ));
    }
    if let Some((master_ref, formula, si, cached)) = spec.shared_master {
        let row: u32 = master_ref
            .trim_start_matches(|ch: char| ch.is_ascii_alphabetic())
            .parse()
            .unwrap();
        let v = cached.map(|v| format!("<v>{v}</v>")).unwrap_or_default();
        rows.push_str(&format!(
            "<row r=\"{row}\"><c r=\"{master_ref}\"><f t=\"shared\" ref=\"{master_ref}\" si=\"{si}\">{}</f>{v}</c></row>",
            xml_escape(formula)
        ));
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{rows}</sheetData></worksheet>"
    )
}

fn xml_escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn build_xlsx(path: &PathBuf, sheets: &[SheetSpec], defined_names: &[(&str, &str)]) {
    let mut buf = std::io::Cursor::new(Vec::new());
    {
        let mut zip = zip::ZipWriter::new(&mut buf);
        let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
        let mut add = |name: &str, data: &str| {
            zip.start_file(name, opts).unwrap();
            zip.write_all(data.as_bytes()).unwrap();
        };
        add(
            "[Content_Types].xml",
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/></Types>",
        );
        add(
            "_rels/.rels",
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>",
        );
        let mut sheets_xml = String::new();
        let mut rels_xml = String::new();
        for (i, s) in sheets.iter().enumerate() {
            let rid = i + 1;
            sheets_xml.push_str(&format!(
                "<sheet name=\"{}\" sheetId=\"{}\" r:id=\"rId{rid}\"/>",
                xml_escape(s.name),
                rid
            ));
            rels_xml.push_str(&format!(
                "<Relationship Id=\"rId{rid}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{rid}.xml\"/>"
            ));
        }
        let mut names_xml = String::new();
        for (name, text) in defined_names {
            names_xml.push_str(&format!(
                "<definedName name=\"{}\">{}</definedName>",
                xml_escape(name),
                xml_escape(text)
            ));
        }
        add(
            "xl/workbook.xml",
            &format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>{sheets_xml}</sheets><definedNames>{names_xml}</definedNames></workbook>"
            ),
        );
        add(
            "xl/_rels/workbook.xml.rels",
            &format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{rels_xml}</Relationships>"
            ),
        );
        add(
            "xl/sharedStrings.xml",
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\" uniqueCount=\"1\"><si><t>hello</t></si></sst>",
        );
        for (i, s) in sheets.iter().enumerate() {
            add(&format!("xl/worksheets/sheet{}.xml", i + 1), &sheet_xml(s));
        }
        zip.finish().unwrap();
    }
    std::fs::write(path, buf.into_inner()).unwrap();
}

fn clean_workbook(name: &str) -> PathBuf {
    let p = tmp(name);
    build_xlsx(
        &p,
        &[sheet(
            "Model",
            vec![
                cell("A1", None, Some("10")),
                cell("A2", None, Some("20")),
                cell("A3", Some("SUM(A1:A2)"), Some("30")),
                cell("B1", Some("A1*2"), Some("20")),
                cell("B2", Some("IF(A1>5,\"big\",\"small\")"), None),
                str_cell("C1"),
            ],
        )],
        &[("Rate", "Model!$A$1")],
    );
    p
}

fn dirty_workbook() -> PathBuf {
    let p = tmp("dirty");
    build_xlsx(
        &p,
        &[sheet(
            "Model",
            vec![
                cell("A1", None, Some("10")),
                // Broken ref: sheet does not exist.
                cell("A2", Some("Missing!A1+1"), None),
                // Circular: A3 refers to itself.
                cell("A3", Some("A3+1"), None),
                // Volatile.
                cell("A4", Some("NOW()"), None),
                // Cached error.
                err_cell("A5", Some("1/0"), Some("#DIV/0!")),
                // Stale cached value: 1+1 is 2, cache says 99.
                cell("A6", Some("1+1"), Some("99")),
                // Inconsistent pattern: column E rows 1-3 are =D*2, row 4
                // differs (=D4+D4). Column D holds plain values so the
                // pattern column does not depend on the broken cells above.
                cell("D1", None, Some("10")),
                cell("D2", None, Some("20")),
                cell("D3", None, Some("30")),
                cell("D4", None, Some("40")),
                cell("E1", Some("D1*2"), Some("20")),
                cell("E2", Some("D2*2"), Some("40")),
                cell("E3", Some("D3*2"), Some("60")),
                cell("E4", Some("D4+D4"), Some("80")),
            ],
        )],
        &[],
    );
    p
}

#[test]
fn audit_clean_exits_zero() {
    let p = clean_workbook("clean-audit");
    let (code, out, err) = run(&["audit", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 0, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["summary"]["errors"], 0);
    assert_eq!(v["summary"]["formulas"], 3);
    // Regression: SUM(A1:A2) must recalc to 30, not 50 — a range scan
    // over row-major (row, col) keys must not pick up B1.
    assert_eq!(v["summary"]["recalc_mismatch"], 0);
    let _ = std::fs::remove_file(&p);
}

#[test]
fn audit_dirty_flags_known_issues() {
    let p = dirty_workbook();
    let (code, out, err) = run(&["audit", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 1, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    let cats: Vec<&str> = v["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|f| f["category"].as_str().unwrap())
        .collect();
    for want in [
        "broken_ref",
        "circular_ref",
        "volatile_function",
        "cached_error",
        "stale_cached_value",
        "inconsistent_formula",
    ] {
        assert!(cats.contains(&want), "missing {want} in {cats:?}");
    }
    let _ = std::fs::remove_file(&p);
}

#[test]
fn diff_detects_changes_and_identical_is_clean() {
    let a = clean_workbook("clean-diff-a");
    let b = tmp("diff-b");
    build_xlsx(
        &b,
        &[sheet(
            "Model",
            vec![
                cell("A1", None, Some("10")),
                cell("A2", None, Some("25")),
                cell("A3", Some("SUM(A1:A2)"), Some("35")),
                cell("B1", Some("A1*3"), Some("30")),
                cell("B2", Some("IF(A1>5,\"big\",\"small\")"), None),
                str_cell("C1"),
                cell("D1", None, Some("7")),
            ],
        )],
        &[("Rate", "Model!$A$1")],
    );
    let (code, out, err) = run(&["diff", a.to_str().unwrap(), b.to_str().unwrap(), "--json"]);
    assert_eq!(code, 1, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    // A2 value 20->25, A3 cached 30->35, B1 value 20->30 + formula A1*2->A1*3.
    assert_eq!(v["summary"]["cells_value_changed"], 3);
    assert_eq!(v["summary"]["cells_added"], 1);
    assert_eq!(v["summary"]["cells_formula_changed"], 1);

    let (code2, out2, _) = run(&["diff", a.to_str().unwrap(), a.to_str().unwrap(), "--json"]);
    assert_eq!(code2, 0);
    let v2: serde_json::Value = serde_json::from_str(&out2).unwrap();
    assert_eq!(v2["summary"]["total_changes"], 0);
    let _ = std::fs::remove_file(&a);
    let _ = std::fs::remove_file(&b);
}

#[test]
fn recalc_reports_mismatch_and_ok() {
    let p = dirty_workbook();
    let (code, out, err) = run(&["recalc", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 1, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["summary"]["mismatch"], 1);
    assert_eq!(v["summary"]["circular"], 1);
    // A6 is the stale cell.
    let stale = v["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["cell"] == "A6")
        .unwrap();
    assert_eq!(stale["status"], "mismatch");
    assert_eq!(stale["recalculated"], "2");
    let _ = std::fs::remove_file(&p);
}

#[test]
fn shared_formula_is_translated() {
    let p = tmp("shared");
    let mut spec = sheet(
        "Data",
        vec![cell("A1", None, Some("5")), cell("A2", None, Some("6"))],
    );
    spec.shared_master = Some(("B1", "A1*2", 0, Some("10")));
    spec.shared_cells = vec![("B2", 0, Some("12"))];
    // B1 cached 10, B2 cached 12 (translated: A2*2).
    build_xlsx(&p, &[spec], &[]);
    let (code, out, err) = run(&["recalc", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 0, "stdout: {out} stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["summary"]["ok"], 2);
    let _ = std::fs::remove_file(&p);
}

#[test]
fn bench_reports_positive_token_saving() {
    // A tiny workbook's audit report can be bigger than its text dump, so
    // bench on a realistic 100-row model where the saving is real.
    let p = tmp("bench");
    let mut keep: Vec<String> = vec![];
    for r in 1..=100u32 {
        keep.push(format!("A{r}"));
        keep.push(format!("A{r}*2"));
        keep.push(format!("B{r}"));
        keep.push(format!("B{r}+A{r}"));
        keep.push(format!("C{r}"));
    }
    let mut cells = vec![];
    for i in 0..100 {
        let a = &keep[i * 5];
        let a2 = &keep[i * 5 + 1];
        let b = &keep[i * 5 + 2];
        let bc = &keep[i * 5 + 3];
        let c = &keep[i * 5 + 4];
        cells.push(cell(a, None, Some("10")));
        cells.push(cell(b, Some(a2), Some("20")));
        cells.push(cell(c, Some(bc), Some("30")));
    }
    build_xlsx(&p, &[sheet("Model", cells)], &[]);
    let (code, out, err) = run(&["bench", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 0, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert!(v["token_estimate"]["savings_ratio"].as_f64().unwrap() > 1.0);
    assert!(v["load_ms"].as_array().unwrap().len() == 3);
    let _ = std::fs::remove_file(&p);
}

#[test]
fn mcp_lists_tools_and_audits() {
    let p = clean_workbook("clean-mcp");
    let input = format!(
        "{{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"initialize\",\"params\":{{}}}}\n{{\"jsonrpc\":\"2.0\",\"id\":2,\"method\":\"tools/list\"}}\n{{\"jsonrpc\":\"2.0\",\"id\":3,\"method\":\"tools/call\",\"params\":{{\"name\":\"audit_workbook\",\"arguments\":{{\"file\":\"{}\"}}}}}}\n",
        p.to_str().unwrap().replace('\\', "\\\\")
    );
    let out = Command::new(bin())
        .arg("mcp")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .spawn()
        .unwrap();
    let mut child = out;
    {
        let mut stdin = child.stdin.take().unwrap();
        stdin.write_all(input.as_bytes()).unwrap();
    }
    let output = child.wait_with_output().unwrap();
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(stdout.contains("audit_workbook"), "stdout: {stdout}");
    assert!(stdout.contains("diff_workbooks"));
    // The audit result rides inside the MCP text content as an escaped
    // JSON string, so the error count appears escaped.
    assert!(stdout.contains("\\\"errors\\\":0"), "stdout: {stdout}");
    let _ = std::fs::remove_file(&p);
}

#[test]
fn invalid_file_exits_two() {
    let p = tmp("invalid");
    std::fs::write(&p, b"this is not a zip file").unwrap();
    let (code, _out, err) = run(&["audit", p.to_str().unwrap()]);
    assert_eq!(code, 2, "stderr: {err}");
    let _ = std::fs::remove_file(&p);
}

#[cfg(unix)]
fn unix_tmp_dir(name: &str) -> PathBuf {
    let p = std::env::temp_dir().join(format!("xlaudit-it-{name}"));
    let _ = std::fs::remove_dir_all(&p);
    std::fs::create_dir_all(&p).unwrap();
    p
}

#[test]
#[cfg(unix)]
fn output_refuses_symlinked_parent_dir() {
    // Audit finding F3 (visdiff-H2 class): --output inside a symlinked
    // directory used to follow the link and truncate the victim file.
    use std::os::unix::fs::symlink;
    let base = unix_tmp_dir("symparent");
    let victim_dir = base.join("victim");
    std::fs::create_dir(&victim_dir).unwrap();
    let victim = victim_dir.join("report.json");
    std::fs::write(&victim, "ORIGINAL-CONTENT").unwrap();
    symlink(&victim_dir, base.join("linkdir")).unwrap();
    let p = clean_workbook("clean-symparent");
    let out = base.join("linkdir").join("report.json");
    let (code, _out, err) = run(&[
        "audit",
        p.to_str().unwrap(),
        "--json",
        "--output",
        out.to_str().unwrap(),
    ]);
    assert_eq!(code, 2, "stderr: {err}");
    assert!(err.contains("symlink"), "stderr: {err}");
    assert_eq!(
        std::fs::read_to_string(&victim).unwrap(),
        "ORIGINAL-CONTENT"
    );
    let _ = std::fs::remove_file(&p);
    let _ = std::fs::remove_dir_all(&base);
}

#[test]
#[cfg(unix)]
fn output_refuses_symlinked_leaf_and_hardlink() {
    use std::os::unix::fs::symlink;
    let base = unix_tmp_dir("symleaf");
    let victim = base.join("victim.json");
    std::fs::write(&victim, "ORIGINAL-CONTENT").unwrap();
    let p = clean_workbook("clean-symleaf");
    // Symlinked leaf.
    let sym_out = base.join("sym.json");
    symlink(&victim, &sym_out).unwrap();
    let (code, _out, err) = run(&[
        "audit",
        p.to_str().unwrap(),
        "--json",
        "--output",
        sym_out.to_str().unwrap(),
    ]);
    assert_eq!(code, 2, "stderr: {err}");
    assert_eq!(
        std::fs::read_to_string(&victim).unwrap(),
        "ORIGINAL-CONTENT"
    );
    // Hardlinked leaf: same inode, nlink 2 — refused before truncating.
    let hard_out = base.join("hard.json");
    std::fs::hard_link(&victim, &hard_out).unwrap();
    let (code, _out, err) = run(&[
        "audit",
        p.to_str().unwrap(),
        "--json",
        "--output",
        hard_out.to_str().unwrap(),
    ]);
    assert_eq!(code, 2, "stderr: {err}");
    assert_eq!(
        std::fs::read_to_string(&victim).unwrap(),
        "ORIGINAL-CONTENT"
    );
    let _ = std::fs::remove_file(&p);
    let _ = std::fs::remove_dir_all(&base);
}

#[test]
#[cfg(unix)]
fn output_refuses_fifo() {
    let base = unix_tmp_dir("fifo");
    let fifo = base.join("report.json");
    let status = Command::new("mkfifo").arg(&fifo).status().unwrap();
    assert!(status.success());
    let p = clean_workbook("clean-fifo");
    let (code, _out, err) = run(&[
        "audit",
        p.to_str().unwrap(),
        "--json",
        "--output",
        fifo.to_str().unwrap(),
    ]);
    assert_eq!(code, 2, "stderr: {err}");
    let _ = std::fs::remove_file(&p);
    let _ = std::fs::remove_dir_all(&base);
}

#[test]
fn audit_sample_dirty_model() {
    // Regression test for the real LibreOffice-built sample: the external
    // link [1]Data!A1 must NOT warn (its cached value 42 is in the file),
    // and the broken ref =Missing!A1+1 must NOT be reported circular
    // (a missing sheet is not the current sheet).
    let p = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("examples")
        .join("dirty-model.xlsx");
    assert!(p.exists(), "run examples/build_samples.py first");
    let (code, out, err) = run(&["audit", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 1, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["summary"]["errors"], 5);
    assert_eq!(v["summary"]["warnings"], 3);
    let cats: Vec<&str> = v["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|f| f["category"].as_str().unwrap())
        .collect();
    assert_eq!(cats.iter().filter(|c| **c == "circular_ref").count(), 1);
    assert!(cats.contains(&"broken_ref"));
    assert!(cats.contains(&"stale_cached_value"));
    assert!(cats.contains(&"inconsistent_formula"));
    assert!(cats.contains(&"volatile_function"));
    // The only external_link finding is the info note about the link
    // itself — no warning for Checks!A10.
    let ext_warns = v["findings"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|f| f["category"] == "external_link" && f["severity"] == "warning")
        .count();
    assert_eq!(ext_warns, 0);
    assert_eq!(v["summary"]["recalc_circular"], 1);
}

#[test]
fn audit_output_flag_writes_file() {
    let p = clean_workbook("clean-out");
    let out_path = std::env::temp_dir().join("xlaudit-it-out.json");
    let _ = std::fs::remove_file(&out_path);
    let (code, _out, err) = run(&[
        "audit",
        p.to_str().unwrap(),
        "--json",
        "--output",
        out_path.to_str().unwrap(),
    ]);
    assert_eq!(code, 0, "stderr: {err}");
    let text = std::fs::read_to_string(&out_path).unwrap();
    let v: serde_json::Value = serde_json::from_str(&text).unwrap();
    assert_eq!(v["summary"]["errors"], 0);
    let _ = std::fs::remove_file(&p);
    let _ = std::fs::remove_file(&out_path);
}

/// A dependency chain A1=A2+1, A2=A3+1, ..., A{n-1}=An+1, An=1 (value).
/// Used by the H1/L1 regression tests.
fn chain_workbook(name: &str, n: u32) -> PathBuf {
    let refs: Vec<String> = (1..=n).map(|r| format!("A{r}")).collect();
    let formulas: Vec<String> = (1..n).map(|r| format!("A{}+1", r + 1)).collect();
    let cached: Vec<String> = (1..=n).map(|r| (n - r + 1).to_string()).collect();
    let mut cells: Vec<CellSpec> = Vec::new();
    for i in 0..n as usize {
        if i + 1 == n as usize {
            // Tail: a plain value cell (1).
            cells.push(cell(refs[i].as_str(), None, Some(cached[i].as_str())));
        } else {
            cells.push(cell(
                refs[i].as_str(),
                Some(formulas[i].as_str()),
                Some(cached[i].as_str()),
            ));
        }
    }
    let p = tmp(name);
    build_xlsx(&p, &[sheet("Sheet1", cells)], &[]);
    p
}

#[test]
fn long_chain_audit_and_recalc_do_not_crash() {
    // Audit finding H1: a 20,000-cell chain overflowed the stack and
    // aborted the process in both `recalc` and `audit` (exit 134).
    let p = chain_workbook("chain-h1", 20_000);
    let (code, out, err) = run(&["audit", p.to_str().unwrap(), "--json"]);
    assert!(code == 0 || code == 1, "audit exit {code}, stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    // Most cells are past the evaluation depth cap: unsupported, not a
    // crash — and a chain is not a cycle.
    assert!(v["summary"]["recalc_unsupported"].as_u64().unwrap() > 10_000);
    let cats: Vec<&str> = v["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|f| f["category"].as_str().unwrap())
        .collect();
    assert!(!cats.contains(&"circular_ref"), "chain flagged circular");
    let (code, out, err) = run(&["recalc", p.to_str().unwrap(), "--json"]);
    assert!(code == 0 || code == 1, "recalc exit {code}, stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert!(v["summary"]["unsupported"].as_u64().unwrap() > 10_000);
    assert_eq!(v["summary"]["circular"], 0);
    let _ = std::fs::remove_file(&p);
}

#[test]
fn flat_formula_is_unparsable_not_a_crash() {
    // Audit finding H2: a flat `1+1+1+...` formula (20,000 terms)
    // overflowed the stack in the AST walkers (exit 134). The parser
    // now rejects it as too deep.
    let flat = vec!["1"; 20_000].join("+");
    let p = tmp("flat-h2");
    build_xlsx(
        &p,
        &[sheet(
            "Sheet1",
            vec![cell("A1", Some(&flat), Some("20000"))],
        )],
        &[],
    );
    let (code, out, err) = run(&["audit", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 1, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    let cats: Vec<&str> = v["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|f| f["category"].as_str().unwrap())
        .collect();
    assert!(cats.contains(&"unparsable_formula"), "findings: {cats:?}");
    let _ = std::fs::remove_file(&p);
}

#[test]
fn concat_chain_recalc_is_capped() {
    // Audit finding H4: B2=A1&A1, B3=B2&B2, ... doubled a 100 KB string
    // at every step and reached ~2 GB of RSS in 12 doublings.
    let big = "x".repeat(100_000);
    let mut cells: Vec<CellSpec> = vec![inline_str_cell("A1", big)];
    let refs: Vec<String> = (2..=13).map(|r| format!("B{r}")).collect();
    let formulas: Vec<String> = (2..=13)
        .map(|r| {
            if r == 2 {
                "A1&A1".to_string()
            } else {
                format!("B{}&B{}", r - 1, r - 1)
            }
        })
        .collect();
    for (i, _r) in (2..=13).enumerate() {
        cells.push(cell(
            refs[i].as_str(),
            Some(formulas[i].as_str()),
            Some("0"),
        ));
    }
    let p = tmp("concat-h4");
    build_xlsx(&p, &[sheet("Sheet1", cells)], &[]);
    let start = std::time::Instant::now();
    let (code, out, err) = run(&["recalc", p.to_str().unwrap(), "--json"]);
    assert!(code == 0 || code == 1, "recalc exit {code}, stderr: {err}");
    assert!(
        start.elapsed().as_secs() < 10,
        "recalc took too long — blowup?"
    );
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    // B5..B13 (9 cells) are past the 1 MiB cap: unsupported.
    assert!(v["summary"]["unsupported"].as_u64().unwrap() >= 9);
    let _ = std::fs::remove_file(&p);
}

#[test]
fn diff_output_refuses_second_input() {
    // Audit finding H5: `diff a.xlsx b.xlsx --output b.xlsx` used to
    // silently truncate the second input workbook with the report.
    let a = clean_workbook("diff-a-h5");
    let b = clean_workbook("diff-b-h5");
    let before = std::fs::read(&b).unwrap();
    let (code, _out, err) = run(&[
        "diff",
        a.to_str().unwrap(),
        b.to_str().unwrap(),
        "--json",
        "--output",
        b.to_str().unwrap(),
    ]);
    assert_eq!(code, 2, "stderr: {err}");
    assert!(err.contains("input file"), "stderr: {err}");
    assert_eq!(
        std::fs::read(&b).unwrap(),
        before,
        "second input was clobbered"
    );
    // The first input is still refused too.
    let (code, _out, err) = run(&[
        "diff",
        a.to_str().unwrap(),
        b.to_str().unwrap(),
        "--json",
        "--output",
        a.to_str().unwrap(),
    ]);
    assert_eq!(code, 2, "stderr: {err}");
    let _ = std::fs::remove_file(&a);
    let _ = std::fs::remove_file(&b);
}

#[test]
fn full_grid_ranges_audit_fast() {
    // Audit finding M1: 200 cells each `=SUM(Sheet1!A1:XFD1048576)`
    // took 23 s, because the precedent scan walked one row at a time
    // (1,048,576 BTree lookups per formula). It must now be fast, and
    // the range must not create false cycles.
    let refs: Vec<String> = (1..=200).map(|r| format!("Z{r}")).collect();
    let mut cells: Vec<CellSpec> = Vec::new();
    for r in &refs {
        cells.push(cell(
            r.as_str(),
            Some("SUM(Sheet1!A1:XFD1048576)"),
            Some("3"),
        ));
    }
    let p = tmp("bigrange-m1");
    build_xlsx(
        &p,
        &[
            sheet(
                "Sheet1",
                vec![cell("A1", None, Some("1")), cell("A2", None, Some("2"))],
            ),
            sheet("Sheet2", cells),
        ],
        &[],
    );
    let start = std::time::Instant::now();
    let (code, out, err) = run(&["audit", p.to_str().unwrap(), "--json"]);
    assert!(start.elapsed().as_secs() < 15, "audit took too long");
    assert_eq!(code, 0, "stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    let cats: Vec<&str> = v["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|f| f["category"].as_str().unwrap())
        .collect();
    assert!(!cats.contains(&"circular_ref"), "false cycle: {cats:?}");
    let _ = std::fs::remove_file(&p);
}

#[test]
fn diff_human_output_escapes_ansi() {
    // Audit finding M2: a cell value carrying ANSI escapes / a bidi
    // override reached the terminal verbatim in the human diff output.
    let a = tmp("diff-a-m2");
    build_xlsx(
        &a,
        &[sheet("Sheet1", vec![inline_str_cell("A1", "hello".into())])],
        &[],
    );
    let b = tmp("diff-b-m2");
    build_xlsx(
        &b,
        &[sheet(
            "Sheet1",
            vec![inline_str_cell(
                "A1",
                "\x1b[31mPWNED\x1b[0m\u{202e}fake".into(),
            )],
        )],
        &[],
    );
    let (code, out, err) = run(&["diff", a.to_str().unwrap(), b.to_str().unwrap()]);
    assert_eq!(code, 1, "stderr: {err}");
    assert!(!out.contains('\x1b'), "raw ESC byte in diff output");
    assert!(
        !out.contains('\u{202e}'),
        "raw bidi override in diff output"
    );
    assert!(out.contains("PWNED"), "cell text lost entirely");
    let _ = std::fs::remove_file(&a);
    let _ = std::fs::remove_file(&b);
}

#[test]
fn broken_pipe_exits_zero() {
    // Audit finding L1: `print!` panicked on a closed stdout pipe and
    // exited 101. The chain audit's JSON is far larger than the 64 KiB
    // pipe buffer, so closing the reader mid-write reliably triggers it.
    use std::io::Read;
    use std::process::{Command, Stdio};
    let p = chain_workbook("chain-pipe", 20_000);
    let mut child = Command::new(bin())
        .args(["audit", p.to_str().unwrap(), "--json"])
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .unwrap();
    let mut stdout = child.stdout.take().unwrap();
    let mut buf = [0u8; 100];
    let _ = stdout.read_exact(&mut buf);
    drop(stdout);
    let status = child.wait().unwrap();
    assert!(status.success(), "exit status: {status}");
    let _ = std::fs::remove_file(&p);
}

#[test]
fn recalc_respects_rounding_direction_optional_arguments_and_invalid_lengths() {
    let p = tmp("rounding-and-text");
    build_xlsx(
        &p,
        &[sheet(
            "Model",
            vec![
                cell("A1", Some("ROUNDUP(-3.14,1)"), Some("-3.2")),
                cell("A2", Some("ROUNDDOWN(-3.14,1)"), Some("-3.1")),
                cell("A3", Some("ROUNDUP(-123,-1)"), Some("-130")),
                cell("A4", Some("ROUNDDOWN(-123,-1)"), Some("-120")),
                cell("A5", Some("LOG(1000)"), Some("3")),
                cell("A6", Some("LOG(8,2)"), Some("3")),
                cell("A7", Some(r#"LEN(LEFT("Hà Nội"))"#), Some("1")),
                cell("A8", Some(r#"LEN(RIGHT("Hà Nội"))"#), Some("1")),
                cell("A9", Some(r#"LEN(LEFT("ABC",0))"#), Some("0")),
                err_cell("A10", Some(r#"RIGHT("ABC",-1)"#), Some("#VALUE!")),
                err_cell("A11", Some(r#"MID("ABC",0,2)"#), Some("#VALUE!")),
                err_cell("A12", Some(r#"MID("ABC",1,-2)"#), Some("#VALUE!")),
                err_cell("A13", Some("LEFT(1/0)"), Some("#DIV/0!")),
            ],
        )],
        &[],
    );
    let (code, out, err) = run(&["recalc", p.to_str().unwrap(), "--json"]);
    assert_eq!(code, 0, "stdout: {out} stderr: {err}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["summary"]["ok"], 13, "{out}");
    let _ = std::fs::remove_file(p);
}
