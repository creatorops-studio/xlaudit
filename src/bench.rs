//! Benchmarks, measured on this machine — never copied from marketing.
//!
//! - Timing: `Instant` around load + audit of the sample workbook (3 runs).
//! - Memory: peak RSS (VmHWM) from /proc/self/status (Linux).
//! - Binary size: size of the running executable.
//! - Token estimate: `tokens ≈ characters / 4` (standard approximation,
//!   stated in the output — same method as deckit). The "old way" is the
//!   full text dump of the workbook (every non-empty cell as
//!   `Sheet!A1 = value/formula`) that an agent would have to read into
//!   context to audit by hand; the "new way" is the audit report JSON +
//!   the one CLI command that produced it. Both texts are produced by
//!   this tool, so the comparison is reproducible.

use crate::audit::audit_workbook;
use crate::util::{estimate_tokens, peak_rss_kb};
use crate::xlsx::{Workbook, dump_text};
use serde::Serialize;
use std::time::Instant;

#[derive(Debug, Clone, Serialize)]
pub struct TokenEstimate {
    pub method: String,
    pub dump_chars: usize,
    pub dump_tokens: usize,
    pub report_chars: usize,
    pub report_tokens: usize,
    pub command_tokens: usize,
    pub savings_ratio: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct Benchmark {
    pub file: String,
    pub sheets: usize,
    pub cells: usize,
    pub formulas: usize,
    pub load_ms: Vec<f64>,
    pub audit_ms: Vec<f64>,
    pub binary_bytes: u64,
    pub peak_rss_kb: u64,
    pub token_estimate: TokenEstimate,
}

pub fn run_bench(wb: &Workbook, file_label: &str, load_ms: Vec<f64>) -> Benchmark {
    let mut audit_ms = Vec::new();
    for _ in 0..3 {
        let start = Instant::now();
        let _ = audit_workbook(wb, file_label);
        audit_ms.push(start.elapsed().as_secs_f64() * 1000.0);
    }
    let report = audit_workbook(wb, file_label);
    let report_json = serde_json::to_string(&report).unwrap_or_default();
    let dump = dump_text(wb);
    let command = format!("xlaudit audit {file_label} --json");
    let dump_tokens = estimate_tokens(dump.chars().count());
    let report_tokens = estimate_tokens(report_json.chars().count());
    let command_tokens = estimate_tokens(command.chars().count());
    let new_way = report_tokens + command_tokens;
    let ratio = if new_way > 0 {
        dump_tokens as f64 / new_way as f64
    } else {
        0.0
    };
    let binary_bytes = std::env::current_exe()
        .and_then(|p| std::fs::metadata(p))
        .map(|m| m.len())
        .unwrap_or(0);
    Benchmark {
        file: file_label.to_string(),
        sheets: wb.sheets.len(),
        cells: wb.total_cells(),
        formulas: wb.total_formulas(),
        load_ms,
        audit_ms,
        binary_bytes,
        peak_rss_kb: peak_rss_kb(),
        token_estimate: TokenEstimate {
            method: "tokens ≈ characters / 4 (standard approximation)".to_string(),
            dump_chars: dump.chars().count(),
            dump_tokens,
            report_chars: report_json.chars().count(),
            report_tokens,
            command_tokens,
            savings_ratio: (ratio * 10.0).round() / 10.0,
        },
    }
}

/// Time loading the workbook at `path` three times (fresh parse each time).
pub fn time_load(path: &std::path::Path) -> Result<Vec<f64>, String> {
    let mut times = Vec::new();
    for _ in 0..3 {
        let start = Instant::now();
        let _ = crate::xlsx::load_workbook(path)?;
        times.push(start.elapsed().as_secs_f64() * 1000.0);
    }
    Ok(times)
}
