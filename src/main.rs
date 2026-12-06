//! xlaudit — Excel audit & diff CLI for AI agents.
//!
//! Audit formula health, diff two workbooks, and recalculate simple
//! formulas — offline, from one binary, with machine-readable JSON for
//! agents. See README.md for the honest limits (no general formula
//! engine; limited recalc subset only).

mod audit;
mod bench;
mod diff;
mod formula;
mod mcp;
mod recalc;
mod util;
mod xlsx;

use clap::{Parser, Subcommand};
use std::path::PathBuf;
use std::process::ExitCode;

#[derive(Parser)]
#[command(
    name = "xlaudit",
    version,
    about = "Excel audit & diff CLI for AI agents"
)]
struct Cli {
    #[command(subcommand)]
    cmd: Cmd,
}

#[derive(Subcommand)]
enum Cmd {
    /// Audit one workbook: broken refs, circular refs, volatile functions,
    /// cached errors, inconsistent formulas, external links, stale values.
    Audit {
        /// Path to the .xlsx workbook.
        file: PathBuf,
        /// Emit machine-readable JSON instead of the human summary.
        #[arg(long)]
        json: bool,
        /// Write the JSON report to this file instead of stdout.
        #[arg(long)]
        output: Option<PathBuf>,
        /// Maximum findings to print in human mode (default: all).
        #[arg(long)]
        max_findings: Option<usize>,
    },
    /// Diff two workbooks cell by cell (values, formulas, sheets, names).
    Diff {
        /// First workbook (the "before").
        file_a: PathBuf,
        /// Second workbook (the "after").
        file_b: PathBuf,
        /// Emit machine-readable JSON instead of the human summary.
        #[arg(long)]
        json: bool,
        /// Write the JSON report to this file instead of stdout.
        #[arg(long)]
        output: Option<PathBuf>,
    },
    /// Limited recalculation of simple formulas, compared with cached values.
    Recalc {
        /// Path to the .xlsx workbook.
        file: PathBuf,
        /// Emit machine-readable JSON instead of the human summary.
        #[arg(long)]
        json: bool,
        /// Write the JSON report to this file instead of stdout.
        #[arg(long)]
        output: Option<PathBuf>,
        /// Relative tolerance for numeric agreement (default 1e-9).
        #[arg(long, default_value = "1e-9")]
        tolerance: f64,
    },
    /// Benchmark: load + audit timing, peak RSS, token saving vs the
    /// full text dump an agent would otherwise have to read.
    Bench {
        /// Path to the .xlsx workbook.
        file: PathBuf,
        /// Emit machine-readable JSON instead of the human summary.
        #[arg(long)]
        json: bool,
    },
    /// Run the MCP server on stdio (tools: audit_workbook, diff_workbooks,
    /// recalc_workbook, list_sheets).
    Mcp,
}

fn write_output(text: &str, output: &Option<PathBuf>, inputs: &[&PathBuf]) -> Result<(), String> {
    match output {
        Some(path) => {
            let input_paths: Vec<&std::path::Path> = inputs.iter().map(|p| p.as_path()).collect();
            util::check_output_path(path, &input_paths)?;
            // The authoritative open: no symlinks at any level, no
            // hardlinked victim, no FIFO/device (audit finding F3).
            let mut f = util::open_output_file(path)?;
            use std::io::Write;
            f.write_all(text.as_bytes())
                .map_err(|e| format!("cannot write {}: {e}", path.display()))?;
            Ok(())
        }
        None => write_stdout(text),
    }
}

/// Write text to stdout. A closed pipe (e.g. `| head`) is a silent
/// success — the old `print!` panicked on it and exited 101 (audit
/// finding L1). Any other write error is a clean exit-2 error.
fn write_stdout(text: &str) -> Result<(), String> {
    use std::io::Write;
    let stdout = std::io::stdout();
    let mut lock = stdout.lock();
    let r = lock.write_all(text.as_bytes()).and_then(|()| lock.flush());
    match r {
        Ok(()) => Ok(()),
        Err(e) if e.kind() == std::io::ErrorKind::BrokenPipe => Ok(()),
        Err(e) => Err(format!("cannot write to stdout: {e}")),
    }
}

fn human_audit(report: &audit::AuditReport, max_findings: Option<usize>) -> String {
    let mut out = String::new();
    out.push_str(&format!(
        "{}: {} sheet(s), {} cells, {} formulas — {} error(s), {} warning(s), {} info(s)\n",
        util::esc(&report.file),
        report.sheets.len(),
        report.summary.cells,
        report.summary.formulas,
        report.summary.errors,
        report.summary.warnings,
        report.summary.infos
    ));
    for s in &report.sheets {
        out.push_str(&format!(
            "  sheet '{}': {} cells, {} formulas, {} cached error(s)\n",
            s.name, s.cells, s.formulas, s.cached_errors
        ));
    }
    let limit = max_findings.unwrap_or(usize::MAX);
    for (i, f) in report.findings.iter().enumerate() {
        if i >= limit {
            out.push_str(&format!(
                "  ... and {} more finding(s)\n",
                report.findings.len() - i
            ));
            break;
        }
        let sev = match f.severity {
            audit::Severity::Error => "ERROR",
            audit::Severity::Warning => "WARN ",
            audit::Severity::Info => "INFO ",
        };
        let loc = match (&f.sheet, &f.cell) {
            (Some(s), Some(c)) => format!("{s}!{c}"),
            (Some(s), None) => s.clone(),
            _ => String::new(),
        };
        out.push_str(&format!(
            "  [{sev}] [{}] {}: {}\n",
            f.category,
            if loc.is_empty() {
                "-".to_string()
            } else {
                util::esc(&loc)
            },
            util::esc(&f.message)
        ));
        if let Some(d) = &f.detail {
            out.push_str(&format!("         {}\n", util::esc(d)));
        }
    }
    out.push_str(&format!(
        "  recalc: {} checked, {} mismatch, {} unsupported, {} circular\n",
        report.summary.recalc_checked,
        report.summary.recalc_mismatch,
        report.summary.recalc_unsupported,
        report.summary.recalc_circular
    ));
    out
}

fn human_diff(report: &diff::DiffReport) -> String {
    let mut out = String::new();
    out.push_str(&format!(
        "{} vs {}: {} change(s) — {} sheet(s) added, {} removed, {} cell(s) added, {} removed, {} value change(s), {} formula change(s), {} name change(s)\n",
        util::esc(&report.file_a),
        util::esc(&report.file_b),
        report.summary.total_changes,
        report.summary.sheets_added,
        report.summary.sheets_removed,
        report.summary.cells_added,
        report.summary.cells_removed,
        report.summary.cells_value_changed,
        report.summary.cells_formula_changed,
        report.summary.names_changed
    ));
    for s in &report.sheets_added {
        out.push_str(&format!("  sheet added: {}\n", util::esc(s)));
    }
    for s in &report.sheets_removed {
        out.push_str(&format!("  sheet removed: {}\n", util::esc(s)));
    }
    for c in &report.cell_changes {
        // Cell values and formulas come from the workbooks and can
        // carry ANSI escapes / bidi overrides — escape them like the
        // audit and recalc summaries do (audit finding M2). A raw
        // `\x1b[31m` in a cell value used to reach the terminal verbatim.
        out.push_str(&format!(
            "  {}!{} [{}]: {} -> {}\n",
            util::esc(&c.sheet),
            c.cell,
            c.kind,
            util::esc(c.old.as_deref().unwrap_or("-")),
            util::esc(c.new.as_deref().unwrap_or("-"))
        ));
        if let (Some(o), Some(n)) = (&c.old_formula, &c.new_formula) {
            if o != n {
                out.push_str(&format!(
                    "      formula: ={} -> ={}\n",
                    util::esc(o),
                    util::esc(n)
                ));
            }
        }
    }
    for n in &report.name_changes {
        out.push_str(&format!(
            "  name '{}' [{}]: {} -> {}\n",
            util::esc(&n.name),
            n.kind,
            util::esc(n.old.as_deref().unwrap_or("-")),
            util::esc(n.new.as_deref().unwrap_or("-"))
        ));
    }
    for e in &report.external_link_changes {
        out.push_str(&format!("  {}\n", util::esc(e)));
    }
    out
}

fn human_recalc(report: &recalc::RecalcReport) -> String {
    let mut out = String::new();
    out.push_str(&format!(
        "{}: {} formula(s) — {} ok, {} mismatch, {} error, {} unsupported, {} circular\n",
        util::esc(&report.file),
        report.summary.formulas,
        report.summary.ok,
        report.summary.mismatch,
        report.summary.error,
        report.summary.unsupported,
        report.summary.circular
    ));
    for c in &report.cells {
        if c.status == "ok" {
            continue;
        }
        out.push_str(&format!(
            "  {}!{} [{}]: ={}\n      cached {} -> recalculated {}\n",
            util::esc(&c.sheet),
            c.cell,
            c.status,
            util::esc(&c.formula),
            util::esc(&c.cached),
            util::esc(c.recalculated.as_deref().unwrap_or("-"))
        ));
        if let Some(d) = &c.detail {
            out.push_str(&format!("      {}\n", util::esc(d)));
        }
    }
    out
}

fn human_bench(b: &bench::Benchmark) -> String {
    let mut out = String::new();
    out.push_str(&format!(
        "{}: {} sheet(s), {} cells, {} formulas\n",
        util::esc(&b.file),
        b.sheets,
        b.cells,
        b.formulas
    ));
    out.push_str(&format!(
        "  load: {:.2} ms (mean of {})\n",
        b.load_ms.iter().sum::<f64>() / b.load_ms.len() as f64,
        b.load_ms.len()
    ));
    out.push_str(&format!(
        "  audit: {:.2} ms (mean of {})\n",
        b.audit_ms.iter().sum::<f64>() / b.audit_ms.len() as f64,
        b.audit_ms.len()
    ));
    out.push_str(&format!(
        "  binary: {} B; peak RSS: {} KiB\n",
        b.binary_bytes, b.peak_rss_kb
    ));
    out.push_str(&format!(
        "  tokens ({}): full dump {} tokens vs audit report + command {} tokens -> {:.1}x fewer tokens\n",
        b.token_estimate.method,
        b.token_estimate.dump_tokens,
        b.token_estimate.report_tokens + b.token_estimate.command_tokens,
        b.token_estimate.savings_ratio
    ));
    out
}

fn run() -> Result<ExitCode, String> {
    let cli = Cli::parse();
    match cli.cmd {
        Cmd::Audit {
            file,
            json,
            output,
            max_findings,
        } => {
            let wb = xlsx::load_workbook(&file)?;
            let report = audit::audit_workbook(&wb, &file.to_string_lossy());
            let text = if json {
                serde_json::to_string_pretty(&report).map_err(|e| e.to_string())? + "\n"
            } else {
                human_audit(&report, max_findings)
            };
            write_output(&text, &output, &[&file])?;
            if report.error_count() > 0 {
                Ok(ExitCode::from(1))
            } else {
                Ok(ExitCode::SUCCESS)
            }
        }
        Cmd::Diff {
            file_a,
            file_b,
            json,
            output,
        } => {
            let wa = xlsx::load_workbook(&file_a)?;
            let wb = xlsx::load_workbook(&file_b)?;
            let report = diff::diff_workbooks(
                &wa,
                &file_a.to_string_lossy(),
                &wb,
                &file_b.to_string_lossy(),
            );
            let text = if json {
                serde_json::to_string_pretty(&report).map_err(|e| e.to_string())? + "\n"
            } else {
                human_diff(&report)
            };
            // BOTH inputs are guarded (audit finding H5): passing only
            // file_a let `--output <file_b>` silently clobber it.
            write_output(&text, &output, &[&file_a, &file_b])?;
            if report.summary.total_changes > 0 {
                Ok(ExitCode::from(1))
            } else {
                Ok(ExitCode::SUCCESS)
            }
        }
        Cmd::Recalc {
            file,
            json,
            output,
            tolerance,
        } => {
            if !(0.0..=1.0).contains(&tolerance) || !tolerance.is_finite() {
                return Err("tolerance must be a finite number in [0, 1]".to_string());
            }
            let wb = xlsx::load_workbook(&file)?;
            let report = recalc::run_recalc(&wb, &file.to_string_lossy(), tolerance);
            let text = if json {
                serde_json::to_string_pretty(&report).map_err(|e| e.to_string())? + "\n"
            } else {
                human_recalc(&report)
            };
            write_output(&text, &output, &[&file])?;
            if report.summary.mismatch + report.summary.error + report.summary.circular > 0 {
                Ok(ExitCode::from(1))
            } else {
                Ok(ExitCode::SUCCESS)
            }
        }
        Cmd::Bench { file, json } => {
            let load_ms = bench::time_load(&file)?;
            let wb = xlsx::load_workbook(&file)?;
            let b = bench::run_bench(&wb, &file.to_string_lossy(), load_ms);
            let text = if json {
                serde_json::to_string_pretty(&b).map_err(|e| e.to_string())? + "\n"
            } else {
                human_bench(&b)
            };
            write_stdout(&text)?;
            Ok(ExitCode::SUCCESS)
        }
        Cmd::Mcp => Ok(ExitCode::from(mcp::run_mcp() as u8)),
    }
}

fn main() -> ExitCode {
    match run() {
        Ok(code) => code,
        Err(e) => {
            eprintln!("xlaudit: error: {}", util::esc(&e));
            ExitCode::from(2)
        }
    }
}
