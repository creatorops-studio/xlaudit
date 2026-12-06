# Reddit drafts — xlaudit
# DRAFT ONLY. DO NOT POST. Posting needs the boss's approval (Reddit
# account u/IKnowSecretOfLife — main chat handles posting).
#
# Rules VERIFIED 5 Dec 2026 by a read-only browser check of the rule
# pages (verbatim) for the subs below. Re-check at posting time; rules change.
# - r/opensource: ALLOWED with conditions (self-promo <10% of posts;
#   repo must have an OSI LICENSE file — MIT, OK; take part in the
#   discussion afterwards; flair "Promotional"). TIMING: the account
#   already has ONE combined promo post for the first 3 tools — do NOT
#   post this xlaudit post until that post has aged AND the account has
#   made community contributions in between, or the <10% rule breaks.
#   Check the account's promo ratio at posting time. The combined post
#   stays as the first 3 tools only (boss approved it as such) — xlaudit
#   gets its own LATER post, it is NOT added to the combined post.
# - r/rust: NO standalone showcase now. No "Showcase" flair exists; Rule 7
#   (No Code Dump) + the 4-month rule: this tool launched 6 Dec 2026, so
#   it fails the 4-month condition. Use the combined comment in the
#   weekly "What's Everyone Working on This Week?" thread instead — see
#   REDDIT-DRAFT-COMBINED.md (add xlaudit to that comment if it is still
#   the same week, otherwise its own short comment). Revisit a standalone
#   post after 4 months of regular development + a full write-up
#   (README does not count).
# - r/excel, r/financialmodeling: RULES NOT CHECKED YET — do NOT post
#   until verified the same way as the others. No draft post below for
#   these subs until then.
#
# The old pattern (r/rust Showcase post, standalone r/opensource post
# right after the combined post) is DROPPED — it breaks the rules above.
# Do not use it.

## r/opensource — LATER post (flair: Promotional; only after the combined 3-tool post has aged + community contributions in between)

**Title:**
xlaudit — free open-source Excel audit & diff CLI: broken refs, circular refs, stale values as JSON, offline, Rust + MCP

**Body:**
I built this — a free (MIT) offline Excel audit & diff CLI in Rust. One command audits a workbook: broken refs (#REF!, missing sheets, undefined names), circular refs, volatile functions, cached errors, inconsistent formulas in a column, external links, and stale cached values — as machine-readable JSON. `diff` compares two workbooks cell by cell; `recalc` rechecks simple formulas against the cached values Excel stored. MCP server with 4 tools for Claude Code / Cursor / Codex.

xlaudit — Spreadsheet Detective for AI Agents: Audit any Excel workbook in one command instead of pasting the whole sheet into the chat — broken refs, circular refs, volatile functions and stale cached values as machine-readable JSON, using 121.8× fewer tokens on a 1,500-formula model, offline and free. (121.8× measured on the 1,500-formula sample in the repo: 18,144 tokens of full text dump vs 149 tokens of audit report. Honest note: on tiny files the saving is small — the README benchmark table shows 1.7× on a 56-cell model and 0.8× on the tiny dirty sample.)

One thing to be explicit about: this is audit/diff/limited recalc only — NOT a general formula engine. The full-engine niche is occupied by IronCalc and CellRune; xlaudit does not try to be a third one. Its recalc covers ~44 simple functions and reports `unsupported` for the other ~450 instead of returning a wrong number. It is also read-only: it never writes to your workbooks, never executes macros, never opens linked files.

Quickstart:
```
cargo install --git https://github.com/creatorops-studio/xlaudit
xlaudit audit model.xlsx --json
```

Repo: https://github.com/creatorops-studio/xlaudit

## r/rust — weekly thread comment ONLY (no standalone post)

**Where:** the current week's stickied "What's Everyone Working on This Week?" thread in r/rust. Post as ONE short comment (do not post a separate comment per tool — the first 3 tools share one combined comment in the parent file; add xlaudit to that comment if it is still the same week, otherwise its own short comment).

**Comment:**
This week I also shipped xlaudit — Spreadsheet Detective for AI Agents: a tiny Rust CLI that audits .xlsx workbooks (broken refs, circular refs, volatile functions, stale cached values as JSON), diffs two workbooks cell by cell, and rechecks simple formulas against Excel's cached values — with an MCP server, offline, 121.8× fewer tokens than dumping the whole sheet on a 1,500-formula model (measured). https://github.com/creatorops-studio/xlaudit

**Why a comment, not a post:** r/rust Rule 7 + the 4-month rule — this tool launched 6 Dec 2026, so a standalone showcase post would fail the rules (no "Showcase" flair exists; apps are "not on-topic" unless they are libraries/tools for Rust programmers developed regularly for 4+ months with a full write-up). Revisit a standalone r/rust post after 4 months of regular development + a full write-up.
