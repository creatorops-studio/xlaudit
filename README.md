# xlaudit — Free Open-Source Excel Audit & Diff CLI for AI Agents

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Rust](https://img.shields.io/badge/rust-1.88%2B-orange.svg)](https://www.rust-lang.org/)

xlaudit — Spreadsheet Detective for AI Agents: Audit any Excel workbook in one command instead of pasting the whole sheet into the chat — broken refs, circular refs, volatile functions and stale cached values as machine-readable JSON, using 121.8× fewer tokens on a 1,500-formula model, offline and free.

> **Why this exists:** every AI coding agent can open a spreadsheet — and then spend 10 more turns guessing why the numbers are wrong (a formula pointing at a deleted sheet, a circular reference, a cached value from last Tuesday that no longer matches the formula). `xlaudit` turns that job into one command, with an auditor that tells the agent exactly what's wrong with a workbook instead of letting it guess.

Made by [CreatorOps Studio](https://creatorops-studio.com) — free tools for AI agents. Product page: [creatorops-studio.com/products/xlaudit](https://creatorops-studio.com/products/xlaudit).

[Try the Excel walkthrough (no install required)](https://creatorops-studio.com/guides/audit-ai-generated-excel-workbook-offline/)

## Quickstart (1 minute)

```sh
cargo install --git https://github.com/creatorops-studio/xlaudit

# Audit one workbook — broken refs, circular refs, volatile functions,
# cached errors, inconsistent formulas, external links, stale values
xlaudit audit model.xlsx

# Machine-readable JSON (exit 0 = clean, 1 = findings, 2 = bad input)
xlaudit audit model.xlsx --json

# Diff two workbooks cell by cell (exit 0 = identical, 1 = differs)
xlaudit diff before.xlsx after.xlsx --json

# Limited recalculation of simple formulas vs the cached values Excel stored
xlaudit recalc model.xlsx --json

# Benchmarks: load + audit timing, peak RSS, token saving
xlaudit bench model.xlsx

# MCP server on stdio, for Claude Code / Cursor / Codex
xlaudit mcp
```

Or download the ready-made Linux x86_64 binary from the [latest release](https://github.com/creatorops-studio/xlaudit/releases). (`cargo install xlaudit` from crates.io is coming once the crate is published.)

Example output (`xlaudit audit examples/dirty-model.xlsx` — the sample ships with planted issues):

```
examples/dirty-model.xlsx: 4 sheet(s), 69 cells, 35 formulas — 5 error(s), 3 warning(s), 1 info(s)
  [ERROR] [broken_ref] Checks!A1: formula refers to missing sheet 'missing'
  [ERROR] [circular_ref] Checks!A2: circular reference: Checks!A2
  [WARN ] [volatile_function] Checks!A3: uses volatile function(s) NOW — recalculates on every pass, cached value goes stale silently
  [ERROR] [cached_error] Checks!A4: formula's cached value is the error #DIV/0!
  [WARN ] [inconsistent_formula] Checks!H4: formula differs from the 3 other formulas in this column run
  [WARN ] [stale_cached_value] P&L!D8: cached value 33700 does not match recalculated 32700
  [INFO ] [external_link] -: workbook links to 1 external book(s); only cached values were read — linked files were never opened
  recalc: 32 checked, 1 mismatch, 2 unsupported, 1 circular
```

## MCP setup (Claude Code, Cursor, Codex)

Add this to your MCP config and the agent gets four tools — `audit_workbook`, `diff_workbooks`, `recalc_workbook`, `list_sheets` — no Python, no browser, no cloud:

```json
{
  "mcpServers": {
    "xlaudit": {
      "command": "xlaudit",
      "args": ["mcp"]
    }
  }
}
```

Example agent flow: `list_sheets` → `audit_workbook` (one JSON report, 149 tokens on the 1,500-formula sample) → fix what it flags → `diff_workbooks` to confirm the change. Compare that with the agent loading the whole workbook as text (18,144 tokens, measured — plus the hand-checking) — see [Benchmarks](#benchmarks).

## What the free version does (80% of a real spreadsheet auditor)

| Feature | Free |
|---|---|
| Audit one workbook: broken refs (`#REF!`, missing sheets, undefined names), circular refs, volatile functions, cached errors, inconsistent formulas in a column, external links, stale cached values | ✅ |
| Cell-by-cell diff of two workbooks (values, formulas, sheets, defined names, external links) | ✅ |
| Limited recalc of simple formulas, compared with the cached values Excel stored | ✅ |
| Shared formulas, array formulas, data tables, defined names, hidden sheets, `.xlsm` | ✅ (parsed and reported; data tables are flagged, not evaluated) |
| External links: verified from the cached values inside the file — linked files are never opened | ✅ |
| MCP server (stdio, 4 tools) | ✅ |
| Offline, single static binary | ✅ |

**The 20% deliberately left out** (not hidden — stated here on purpose):

- No general formula engine — **audit/diff/limited recalc only**. The full-engine niche is already occupied by [IronCalc](https://github.com/ironcalc/IronCalc) and [CellRune](https://github.com/cellrune/cellrune); xlaudit does not try to be a third one. About ~450 Excel functions report `unsupported` in recalc instead of returning a wrong number.
- No full Excel compatibility and no full recalc — see [Honest limits](#honest-limits).
- No writing/modifying workbooks (read-only by design), no charts, no pivot tables, no macros (`.xlsm` files are read, macros are never executed).
- Batch review across many workbooks is in **Pro** — see the [product page](https://creatorops-studio.com/products/xlaudit/) for current pricing and availability.

## Comparison

| | xlaudit | Hand-checking with an agent | IronCalc / CellRune | Excel Formula Auditing |
|---|---|---|---|---|
| Offline | ✅ | ✅ | ✅ | ✅ |
| Single static binary | ✅ (1.9 MB, measured below) | ❌ needs Python + openpyxl | ❌ library, not a CLI | ❌ |
| MCP server for AI agents | ✅ | ❌ | ❌ | ❌ |
| Machine-readable audit report | ✅ | ❌ (prose, easy to miss) | ❌ (engine, not auditor) | ❌ (human UI) |
| Token cost to audit a 1,500-formula model | 149 tokens (report + command, measured) | 18,144 tokens (full text dump, measured) | N/A | N/A |
| Price | Free (MIT) | Free | Free (open source) | Paid |

Honest note: this niche is **partly occupied** — IronCalc and CellRune already ship full formula engines, and Excel itself has Trace Precedents/Dependents and Error Checking. xlaudit does not claim an empty niche. Its edge is the Forma-style small surface + validate-first + offline single binary: one command, a JSON report an agent can act on without reading the whole workbook, and a limited recalc that would rather say `unsupported` than compute a wrong number.

## Benchmarks

Measured on this machine with `xlaudit bench` (Linux x86_64, release build, 6 Dec 2026). Timings are 3 runs per file; the range is shown — timings bounce run to run on this shared VM, the token ratio does not. Method: tokens ≈ characters / 4 (standard approximation); the "full dump" is the plain-text dump of every cell an agent would otherwise have to read (`xlaudit`'s own dump, same content the agent would paste); the report is the JSON audit report plus the command that produced it. The sample files are in `examples/` and rebuildable with `python3 examples/build_samples.py` (openpyxl + LibreOffice headless recalc).

| File | Cells | Formulas | Load (ms) | Audit (ms) | Peak RSS | Full dump | Report + cmd | Token saving |
|---|---|---|---|---|---|---|---|---|
| `clean-model.xlsx` | 56 | 26 | 0.38–0.86 | 0.15–0.32 | ~3.9 MB | 411 tok | 235 tok | **1.7×** |
| `dirty-model.xlsx` | 69 | 35 | ~2.6 | ~0.25 | ~3.9 MB | 506 tok | 653 tok | **0.8×** |
| `large-model.xlsx` | 2,004 | 1,500 | 4.1–8.1 | 7.3–9.1 | ~5.1 MB | 18,144 tok | 149 tok | **121.8×** |

Binary: 1,946,048 B (release, stripped, `lto = "fat"`, `codegen-units = 1`; re-measured 12 Dec 2026 for the 742d285 build).

The honest reading: **the saving scales with workbook size**. On a 1,500-formula model the audit report is 121.8× cheaper than reading the whole sheet — that is the number in the hook, measured on `large-model.xlsx`. On a tiny 56-cell model it is 1.7×. On the tiny dirty sample the report (653 tokens, every finding spelled out) is actually *bigger* than the dump (506 tokens) — 0.8×, stated here instead of hidden. If your workbook is small, just read it; xlaudit earns its keep on real models.

## Recalc: what it can and cannot compute

The limited recalc engine handles arithmetic, comparisons, and these functions — anything else reports `unsupported`, never a wrong number:

- Aggregates: `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`
- Logic: `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `TRUE`, `FALSE`
- Math: `ABS`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `MOD`, `SQRT`, `POWER`, `EXP`, `LN`, `LOG`, `LOG10`, `SIN`, `COS`, `TAN`, `PI`
- Text: `LEN`, `UPPER`, `LOWER`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `CONCAT`, `CONCATENATE`, `TEXT` (limited formats), `VALUE`
- Tests: `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISNA`

Not supported (reported `unsupported`): `VLOOKUP`, `XLOOKUP`, `INDEX`/`MATCH`, `SUMIF`/`COUNTIF`, `OFFSET`, `INDIRECT`, `NOW`/`TODAY`/`RAND` (volatile), data-table formulas, external references (checked for presence and cached values, not recalculated), and the other ~450 Excel functions. Cross-sheet refs, defined names, shared formulas, and circular detection work inside the supported subset.

## Demo

![xlaudit demo — audit the dirty sample, diff two workbooks, recalc](demo/demo.gif)

## Honest limits

- **Not a formula engine.** If you need full recalculation of arbitrary workbooks, use IronCalc or CellRune. xlaudit audits and diffs; its recalc is a *check* on simple formulas, not a spreadsheet.
- **Not full Excel compatibility.** It reads the OOXML parts it needs (workbook, sheets, shared strings, defined names, external links). Charts, pivot tables, conditional formatting, data validations beyond a count, and macros are not interpreted.
- **Cached values are trusted only as far as they go.** The stale-value check compares the stored value against the limited recalc; a formula outside the recalc subset cannot be verified that way, and xlaudit says so (`unsupported`) instead of guessing.
- **External links are never opened.** Only the cached values stored inside the file are read. If the linked file changed since the last calculation, xlaudit cannot know — the audit says the value "cannot be verified offline" when no cached value exists.
- **`.xlsb` and legacy `.xls` are not supported** — `.xlsx` / `.xlsm` / `.xltx` / `.xltm` only.

## Pro

**Free (MIT):** Audit a workbook, compare two versions cell by cell, and
run limited recalculation locally. xlaudit does not modify workbooks or
execute macros.

**Pro:** See the [product page](https://creatorops-studio.com/products/xlaudit/)
for current pricing and availability. The free CLI stays MIT forever.

## Anti-REA note

The free core is open source, so there is nothing to hide in it. The defense is for the Pro part: the release binary is stripped (`strip = true`, `lto = "fat"`, `codegen-units = 1`), no secret is ever embedded in the binary (checked by the `upload-security-audit` gate before every push), Pro requires an online license check, and Pro assets/templates stay server-side. No measure makes a binary invulnerable — the goal is to push the cost of reversing it above the value of cloning it. See `docs/ANTI-REA.md`.

## Contributing

Issues and PRs welcome. Run `cargo test` (39 tests: 19 unit + 20 integration) and `cargo fmt --check` before submitting. Security reports: see `SECURITY.md`.

## License

MIT — see [LICENSE](LICENSE).
