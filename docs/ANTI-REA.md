# Anti-REA notes for xlaudit

REA = AI agents + LLM + decompiler (Ghidra) translating a shipped binary
back into clean source in minutes, then cloning it 1:1. This document
records which defences this repo actually applies, and their honest limit.

## What applies here

This free core is **open source (MIT)** — there is nothing to steal from
it by reverse engineering. What needs protecting is the future Pro
license check and Pro assets, which will live server-side, not in a
shipped binary. The release binary is still hardened with the free
layers from the studio's
[ANTI-REA kit](../../ANTI-REA-KIT.md):

1. **Strip symbols** — `strip = true` in the `[profile.release]` of
   `Cargo.toml`.
2. **Release profile** — `lto = "fat"` + `codegen-units = 1`
   (`Cargo.toml`).
3. **No secrets in the binary** — nothing to embed: the tool is fully
   offline, takes no API key, and performs no network call. Verified
   before every push by the `upload-security-audit` skill (test suite
   green + `rg` secret scan over source, staged files, artifact and
   git history).
4. **License check online** — a Pro feature, not built yet. The free
   core has no license check at all (and no code path for one).
5. **Pro assets server-side** — planned Pro batch/scheduled-check assets
   stay on the server / Cloud API; nothing proprietary ships in the
   free binary.

## Honest limit

No measure makes a binary impenetrable — the goal is to raise the cost
of automated reverse engineering above the value of cloning it. The
free core is public anyway; the defences above protect the future Pro
license check and Pro assets, not the open core.
