# Security policy

## Reporting a vulnerability

Do not open a public issue. Email the maintainer via the contact listed on
https://creatorops-studio.com and describe the issue, the affected
version, and steps to reproduce. We will acknowledge within 5 business days.

## Scope notes

- This tool reads `.xlsx` / `.xlsm` / `.xltx` / `.xltm` files you point it at. It never uploads anything anywhere: the free build makes zero network calls.
- It never executes macros (`.xlsm` files are read, macros are never run) and never executes JavaScript or any other embedded code.
- It never opens files a workbook links to: external links are verified from the cached values stored inside the file only.
- It never writes to the workbooks it audits or diffs (read-only by design). `--output` writes only the report file you name, after checking the path is not a symlink and not the input file itself.
