# SEO page content — xlaudit (for https://creatorops-studio.com/products/xlaudit)
# Prepared by the free-round builder. The SEO team adds this page to the
# website AFTER the repo is live. Do not publish before the repo exists.

## Page meta
- Slug: /products/xlaudit
- Title: xlaudit — Free Open-Source Excel Audit & Diff CLI for AI Agents | CreatorOps Studio
- Meta description: Audit Excel workbooks for broken refs, circular refs, volatile functions and stale cached values with a free offline Rust CLI. Diff two workbooks cell by cell. MCP server for Claude Code, Cursor & Codex. No cloud, no API key. MIT licensed.
- Keywords: excel audit cli, xlsx audit, excel formula audit, spreadsheet audit tool, excel diff, diff xlsx, excel circular reference finder, stale cached value, mcp excel, claude code excel
- Canonical: https://creatorops-studio.com/products/xlaudit
- Repo: https://github.com/creatorops-studio/xlaudit

## JSON-LD (SoftwareApplication)
```json
{
  "@context": "https://schema.org",
  "@type": "SoftwareApplication",
  "name": "xlaudit",
  "applicationCategory": "DeveloperApplication",
  "operatingSystem": "Windows, macOS, Linux",
  "offers": {"@type": "Offer", "price": "0", "priceCurrency": "USD"},
  "license": "https://opensource.org/licenses/MIT",
  "programmingLanguage": "Rust",
  "url": "https://creatorops-studio.com/products/xlaudit",
  "downloadUrl": "https://github.com/creatorops-studio/xlaudit",
  "softwareVersion": "0.1.0",
  "description": "Free open-source Excel audit & diff CLI for AI agents — audit formulas, diff workbooks, limited recalc, offline, in Rust. MCP server included."
}
```

## H1
xlaudit — Free Open-Source Excel Audit & Diff CLI for AI Agents

## Intro (answers the search query in the first paragraph — OPTIMIZED hook, boss chốt 5 Dec 2026 17:00, use verbatim)
xlaudit — Spreadsheet Detective for AI Agents: Audit any Excel workbook in one command instead of pasting the whole sheet into the chat — broken refs, circular refs, volatile functions and stale cached values as machine-readable JSON, using 121.8× fewer tokens on a 1,500-formula model, offline and free.

## H2 sections
### One command, the whole audit
`xlaudit audit model.xlsx` reports broken refs (#REF!, missing sheets, undefined names), circular refs, volatile functions, cached error values, inconsistent formulas in a column, external links, and stale cached values — as machine-readable JSON with exit codes an agent can branch on (0 clean, 1 findings, 2 bad input).

### Diff two workbooks cell by cell
`xlaudit diff before.xlsx after.xlsx` shows added/removed sheets, added/removed/changed cells (value and/or formula), defined-name changes, and external-link changes. Use it to confirm an agent's edit did exactly what it was supposed to — and nothing else.

### Limited recalc that would rather say "unsupported" than lie
`xlaudit recalc` recomputes simple formulas (arithmetic, SUM/AVERAGE/MIN/MAX, IF/IFERROR, ROUND, text functions and ~30 more) and compares each result with the cached value Excel stored. The other ~450 Excel functions report `unsupported` instead of returning a wrong number — this is an audit check, not a formula engine (IronCalc and CellRune already occupy that niche, and the README says so).

### Built for AI agents first
MCP server with four tools (`audit_workbook`, `diff_workbooks`, `recalc_workbook`, `list_sheets`). A 1,500-formula model that used to cost an agent 18,144 tokens of full text dump now costs 149 tokens of audit report (121.8× saving, measured — see the repo README for the full benchmark, including the honest note that tiny files save little).

### Free, offline, MIT
Single static binary (1.7 MB), no cloud, no account. Read-only by design: it never writes to the workbooks it audits, never executes macros, never opens linked files. Free core is 80% of a real spreadsheet auditor; Pro (coming later, $10–29/month) adds batch audits, scheduled checks and a Cloud API.

## FAQ (for the page + AI search)
- **Is xlaudit really free?** Yes — MIT licensed, free core forever. Pro is a separate paid tier for batch/scheduled/API features.
- **Does it work offline?** Yes. 100% local; no network calls at all in the free build.
- **Does it recalculate my whole workbook?** No — limited recalc of simple formulas only. VLOOKUP, INDEX/MATCH, SUMIF and ~450 other functions report `unsupported`. Use IronCalc or CellRune for a full engine.
- **Does it open files my workbook links to?** No — external links are verified from the cached values stored inside the file only.
- **Does it modify my workbook?** No — read-only by design.
- **How do I use it with Claude Code?** Add the MCP server block from the repo README to your MCP config; the agent gets `audit_workbook`, `diff_workbooks`, `recalc_workbook`, `list_sheets`.

## Screenshots / media to capture for the page
- Terminal: `audit` output on the dirty sample (examples/dirty-model.xlsx) — 5 errors, 3 warnings, 1 info.
- Terminal: `bench` output on the large sample (examples/large-model.xlsx) — 121.8× token saving.
- Architecture diagram (optional): agent -> MCP -> xlaudit -> workbook.xlsx.
