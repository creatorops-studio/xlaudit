//! Cell-by-cell diff between two workbooks: sheets, cells (value and/or
//! formula), defined names, external links — as machine-readable JSON.

use crate::util::a1_ref;
use crate::xlsx::{CellValue, Workbook};
use serde::Serialize;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Clone, Serialize)]
pub struct CellChange {
    pub sheet: String,
    pub cell: String,
    pub kind: String, // "added" | "removed" | "value" | "formula" | "value+formula"
    #[serde(skip_serializing_if = "Option::is_none")]
    pub old: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub new: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub old_formula: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub new_formula: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct NameChange {
    pub name: String,
    pub kind: String, // "added" | "removed" | "changed"
    #[serde(skip_serializing_if = "Option::is_none")]
    pub old: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub new: Option<String>,
}

#[derive(Debug, Clone, Serialize, Default)]
pub struct DiffSummary {
    pub sheets_added: usize,
    pub sheets_removed: usize,
    pub cells_added: usize,
    pub cells_removed: usize,
    pub cells_value_changed: usize,
    pub cells_formula_changed: usize,
    pub names_changed: usize,
    pub total_changes: usize,
}

#[derive(Debug, Clone, Serialize)]
pub struct DiffReport {
    pub file_a: String,
    pub file_b: String,
    pub sheets_added: Vec<String>,
    pub sheets_removed: Vec<String>,
    pub cell_changes: Vec<CellChange>,
    pub name_changes: Vec<NameChange>,
    pub external_link_changes: Vec<String>,
    pub summary: DiffSummary,
}

fn values_equal(a: &CellValue, b: &CellValue) -> bool {
    match (a, b) {
        (CellValue::Empty, CellValue::Empty) => true,
        (CellValue::Number(x), CellValue::Number(y)) => {
            (x - y).abs() <= 1e-12 * x.abs().max(y.abs()).max(1.0)
        }
        (CellValue::Text(x), CellValue::Text(y)) => x == y,
        (CellValue::Bool(x), CellValue::Bool(y)) => x == y,
        (CellValue::Error(x), CellValue::Error(y)) => x == y,
        _ => false,
    }
}

pub fn diff_workbooks(a: &Workbook, file_a: &str, b: &Workbook, file_b: &str) -> DiffReport {
    let mut report = DiffReport {
        file_a: file_a.to_string(),
        file_b: file_b.to_string(),
        sheets_added: Vec::new(),
        sheets_removed: Vec::new(),
        cell_changes: Vec::new(),
        name_changes: Vec::new(),
        external_link_changes: Vec::new(),
        summary: DiffSummary::default(),
    };

    let a_names: BTreeSet<&str> = a.sheets.iter().map(|s| s.name.as_str()).collect();
    let b_names: BTreeSet<&str> = b.sheets.iter().map(|s| s.name.as_str()).collect();
    for n in b_names.difference(&a_names) {
        report.sheets_added.push(n.to_string());
    }
    for n in a_names.difference(&b_names) {
        report.sheets_removed.push(n.to_string());
    }
    report.summary.sheets_added = report.sheets_added.len();
    report.summary.sheets_removed = report.sheets_removed.len();

    // Cells in sheets present in both.
    for sheet_a in &a.sheets {
        let Some(sheet_b) = b.sheet_by_name(&sheet_a.name) else {
            continue;
        };
        let mut keys: BTreeSet<(u32, u32)> = BTreeSet::new();
        keys.extend(sheet_a.cells.keys().copied());
        keys.extend(sheet_b.cells.keys().copied());
        for (row, col) in keys {
            let ca = sheet_a.cells.get(&(row, col));
            let cb = sheet_b.cells.get(&(row, col));
            let cell_ref = a1_ref(row, col);
            match (ca, cb) {
                (None, Some(cb)) => {
                    report.cell_changes.push(CellChange {
                        sheet: sheet_a.name.clone(),
                        cell: cell_ref,
                        kind: "added".to_string(),
                        old: None,
                        new: Some(cb.value.display()),
                        old_formula: None,
                        new_formula: cb.formula.clone(),
                    });
                    report.summary.cells_added += 1;
                }
                (Some(ca), None) => {
                    report.cell_changes.push(CellChange {
                        sheet: sheet_a.name.clone(),
                        cell: cell_ref,
                        kind: "removed".to_string(),
                        old: Some(ca.value.display()),
                        new: None,
                        old_formula: ca.formula.clone(),
                        new_formula: None,
                    });
                    report.summary.cells_removed += 1;
                }
                (Some(ca), Some(cb)) => {
                    let value_changed = !values_equal(&ca.value, &cb.value);
                    let formula_changed = ca.formula != cb.formula;
                    if !value_changed && !formula_changed {
                        continue;
                    }
                    let kind = match (value_changed, formula_changed) {
                        (true, true) => "value+formula",
                        (true, false) => "value",
                        (false, true) => "formula",
                        (false, false) => unreachable!(),
                    };
                    report.cell_changes.push(CellChange {
                        sheet: sheet_a.name.clone(),
                        cell: cell_ref,
                        kind: kind.to_string(),
                        old: Some(ca.value.display()),
                        new: Some(cb.value.display()),
                        old_formula: ca.formula.clone(),
                        new_formula: cb.formula.clone(),
                    });
                    if value_changed {
                        report.summary.cells_value_changed += 1;
                    }
                    if formula_changed {
                        report.summary.cells_formula_changed += 1;
                    }
                }
                (None, None) => unreachable!(),
            }
        }
    }

    // Defined names (workbook scope compared by name; sheet scope by name+scope).
    let key = |n: &crate::xlsx::DefinedName| {
        format!(
            "{}\u{1f}{}",
            n.name.to_ascii_lowercase(),
            n.scope.clone().unwrap_or_default().to_ascii_lowercase()
        )
    };
    let a_map: BTreeMap<String, &crate::xlsx::DefinedName> =
        a.defined_names.iter().map(|n| (key(n), n)).collect();
    let b_map: BTreeMap<String, &crate::xlsx::DefinedName> =
        b.defined_names.iter().map(|n| (key(n), n)).collect();
    for (k, na) in &a_map {
        match b_map.get(k) {
            None => report.name_changes.push(NameChange {
                name: na.name.clone(),
                kind: "removed".to_string(),
                old: Some(na.refers_to.clone()),
                new: None,
            }),
            Some(nb) if na.refers_to != nb.refers_to => report.name_changes.push(NameChange {
                name: na.name.clone(),
                kind: "changed".to_string(),
                old: Some(na.refers_to.clone()),
                new: Some(nb.refers_to.clone()),
            }),
            _ => {}
        }
    }
    for (k, nb) in &b_map {
        if !a_map.contains_key(k) {
            report.name_changes.push(NameChange {
                name: nb.name.clone(),
                kind: "added".to_string(),
                old: None,
                new: Some(nb.refers_to.clone()),
            });
        }
    }
    report.summary.names_changed = report.name_changes.len();

    // External links compared by target.
    let a_ext: BTreeSet<&str> = a.external_links.iter().map(|l| l.target.as_str()).collect();
    let b_ext: BTreeSet<&str> = b.external_links.iter().map(|l| l.target.as_str()).collect();
    for t in b_ext.difference(&a_ext) {
        report
            .external_link_changes
            .push(format!("added external link: {t}"));
    }
    for t in a_ext.difference(&b_ext) {
        report
            .external_link_changes
            .push(format!("removed external link: {t}"));
    }

    report.summary.total_changes = report.cell_changes.len()
        + report.name_changes.len()
        + report.external_link_changes.len()
        + report.sheets_added.len()
        + report.sheets_removed.len();
    report
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xlsx::{Cell, FormulaKind, Sheet, Workbook};

    fn cell_num(n: f64) -> Cell {
        Cell {
            value: CellValue::Number(n),
            formula: None,
            kind: FormulaKind::Normal,
        }
    }
    fn cell_fml(f: &str, cached: f64) -> Cell {
        Cell {
            value: CellValue::Number(cached),
            formula: Some(f.to_string()),
            kind: FormulaKind::Normal,
        }
    }
    fn wb(cells: BTreeMap<(u32, u32), Cell>, sheet_name: &str) -> Workbook {
        Workbook {
            sheets: vec![Sheet {
                name: sheet_name.to_string(),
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
    fn diff_detects_value_formula_and_added_cells() {
        let mut a_cells = BTreeMap::new();
        a_cells.insert((1, 1), cell_num(10.0));
        a_cells.insert((1, 2), cell_fml("A1*2", 20.0));
        let mut b_cells = BTreeMap::new();
        b_cells.insert((1, 1), cell_num(11.0));
        b_cells.insert((1, 2), cell_fml("A1*3", 33.0));
        b_cells.insert((1, 3), cell_num(5.0));
        let d = diff_workbooks(&wb(a_cells, "S"), "a.xlsx", &wb(b_cells, "S"), "b.xlsx");
        assert_eq!(d.cell_changes.len(), 3);
        assert_eq!(d.summary.cells_value_changed, 2);
        assert_eq!(d.summary.cells_formula_changed, 1);
        assert_eq!(d.summary.cells_added, 1);
    }
}
