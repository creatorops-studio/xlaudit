#!/usr/bin/env python3
"""Build the xlaudit example workbooks.

Re-runnable: `python3 examples/build_samples.py`

1. Builds the models with openpyxl (formulas, no cached values).
2. Recalculates them with LibreOffice headless so every formula cell has
   a realistic cached value, exactly like a file Excel saved.
3. Post-processes dirty-model.xlsx with zipfile surgery:
   - one stale cached value (P&L total profit, +1000),
   - one external link ([1]Data!A1, cached 42 in the linked file) plus a
     formula that uses it, so `audit` can demonstrate the external-link
     findings without ever opening another file.

Outputs (in this directory):
- clean-model.xlsx — a small P&L model, no issues.
- dirty-model.xlsx — the same model plus planted issues.
- large-model.xlsx — 500 rows, for the benchmark table.
"""

import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
REVENUE = [12000, 14500, 13200, 16800, 15400, 18100]
COSTS = [8200, 9100, 8700, 10300, 9800, 11200]


def build_clean(wb_path: Path) -> None:
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName

    wb = openpyxl.Workbook()
    pnl = wb.active
    pnl.title = "P&L"
    pnl["A1"], pnl["B1"], pnl["C1"] = "Month", "Revenue", "Costs"
    pnl["D1"], pnl["E1"], pnl["F1"] = "Profit", "Margin", "After tax"
    for i, (m, rev, cost) in enumerate(zip(MONTHS, REVENUE, COSTS), start=2):
        pnl.cell(row=i, column=1, value=m)
        pnl.cell(row=i, column=2, value=rev)
        pnl.cell(row=i, column=3, value=cost)
        pnl.cell(row=i, column=4, value=f"=B{i}-C{i}")
        pnl.cell(row=i, column=5, value=f"=IF(B{i}=0,0,D{i}/B{i})")
        pnl.cell(row=i, column=6, value=f"=D{i}*(1-TaxRate)")
    pnl["A8"] = "Total"
    pnl["B8"] = "=SUM(B2:B7)"
    pnl["C8"] = "=SUM(C2:C7)"
    pnl["D8"] = "=SUM(D2:D7)"
    pnl["E8"] = "=AVERAGE(E2:E7)"
    pnl["F8"] = "=SUM(F2:F7)"

    asm = wb.create_sheet("Assumptions")
    asm["A1"] = 0.2
    asm["A2"] = "TaxRate lives in Assumptions!A1"
    wb.defined_names["TaxRate"] = DefinedName(
        name="TaxRate", attr_text="Assumptions!$A$1"
    )

    sm = wb.create_sheet("Summary")
    sm["A1"], sm["B1"] = "Total profit", "='P&L'!D8"
    sm["A2"], sm["B2"] = "Total after tax", "='P&L'!F8"
    sm["A3"], sm["B3"] = "Avg margin", "='P&L'!E8"
    wb.save(wb_path)


def build_dirty(wb_path: Path) -> None:
    import openpyxl

    build_clean(wb_path)
    wb = openpyxl.load_workbook(wb_path)
    chk = wb.create_sheet("Checks")
    # Broken reference: the sheet does not exist.
    chk["A1"] = "=Missing!A1+1"
    # Circular reference: the cell refers to itself.
    chk["A2"] = "=A2+1"
    # Volatile function.
    chk["A3"] = "=NOW()"
    # Cached error (division by zero).
    chk["A4"] = "=1/0"
    # Inconsistent formula: H1:H3 are =G*2, H4 is =G4+G4.
    for i, v in enumerate([10, 20, 30, 40], start=1):
        chk.cell(row=i, column=7, value=v)
    chk["H1"] = "=G1*2"
    chk["H2"] = "=G2*2"
    chk["H3"] = "=G3*2"
    chk["H4"] = "=G4+G4"
    wb.save(wb_path)


def build_large(wb_path: Path) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "Input", "Doubled", "Sum", "Flag"
    for r in range(2, 502):
        ws.cell(row=r, column=1, value=r * 3)
        ws.cell(row=r, column=2, value=f"=A{r}*2")
        ws.cell(row=r, column=3, value=f"=B{r}+A{r}")
        ws.cell(row=r, column=4, value=f"=IF(C{r}>100,\"big\",\"small\")")
    wb.save(wb_path)


def recalc(src: Path, dst: Path) -> None:
    """LibreOffice headless recalc: fills in cached values."""
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(
            [
                "soffice",
                "--headless",
                "--norestore",
                "--convert-to",
                "xlsx",
                "--outdir",
                td,
                str(src),
            ],
            check=True,
            capture_output=True,
            text=True,
            timeout=300,
        )
        shutil.move(Path(td) / src.name, dst)


def sheet_file_for(zf: zipfile.ZipFile, sheet_name: str) -> str:
    """Map a sheet name to its xl/worksheets/sheetN.xml part."""
    import xml.etree.ElementTree as ET

    ns = {
        "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    }
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rid = None
    for sh in wb.find("m:sheets", ns):
        if sh.get("name") == sheet_name:
            rid = sh.get(f"{{{ns['r']}}}id")
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = None
    for rel in rels:
        if rel.get("Id") == rid:
            target = rel.get("Target")
    return "xl/" + target.lstrip("/")


def post_process_dirty(path: Path) -> None:
    """Stale value + external link, via zip surgery on the recalculated file."""
    with zipfile.ZipFile(path, "r") as zf:
        entries = {n: zf.read(n) for n in zf.namelist()}
    pnl_part = sheet_file_for(zipfile.ZipFile(path), "P&L")
    chk_part = sheet_file_for(zipfile.ZipFile(path), "Checks")

    # 1. Stale cached value: P&L!D8 (total profit) +1000.
    total_profit = sum(r - c for r, c in zip(REVENUE, COSTS))
    xml = entries[pnl_part].decode()
    m = re.search(r'(<c r="D8"[^>]*><f[^<]*</f><v>)([^<]*)(</v>)', xml)
    assert m, "P&L!D8 cached value not found"
    stale = total_profit + 1000
    xml = xml[: m.start(2)] + str(stale) + xml[m.end(2) :]
    entries[pnl_part] = xml.encode()
    print(f"  P&L!D8 cached value set stale: {total_profit} -> {stale}")

    # 2. External formula cell in Checks!A10.
    xml = entries[chk_part].decode()
    assert "</sheetData>" in xml
    xml = xml.replace(
        "</sheetData>",
        '<row r="10"><c r="A10"><f>[1]Data!A1*2</f></c></row></sheetData>',
        1,
    )
    entries[chk_part] = xml.encode()

    # 3. External link parts.
    entries["xl/externalLinks/externalLink1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<externalBook r:id="rId1">'
        "<sheetNames><sheetName val=\"Data\"/></sheetNames>"
        "<sheetDataSet><sheetData sheetId=\"0\">"
        '<row r="1"><cell r="A1"><v>42</v></cell></row>'
        "</sheetData></sheetDataSet></externalBook></externalLink>"
    ).encode()
    entries["xl/externalLinks/_rels/externalLink1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
        'Target="../Other.xlsx" TargetMode="External"/>'
        "</Relationships>"
    ).encode()

    # 4. Wire it into workbook.xml + rels + content types.
    wb_xml = entries["xl/workbook.xml"].decode()
    assert "</sheets>" in wb_xml
    wb_xml = wb_xml.replace(
        "</sheets>",
        '</sheets><externalReferences>'
        '<externalReference r:id="rId99"/>'
        "</externalReferences>",
        1,
    )
    entries["xl/workbook.xml"] = wb_xml.encode()

    rels_xml = entries["xl/_rels/workbook.xml.rels"].decode()
    assert "</Relationships>" in rels_xml
    rels_xml = rels_xml.replace(
        "</Relationships>",
        '<Relationship Id="rId99" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" '
        'Target="externalLinks/externalLink1.xml"/>'
        "</Relationships>",
        1,
    )
    entries["xl/_rels/workbook.xml.rels"] = rels_xml.encode()

    ct_xml = entries["[Content_Types].xml"].decode()
    assert "</Types>" in ct_xml
    ct_xml = ct_xml.replace(
        "</Types>",
        '<Override PartName="/xl/externalLinks/externalLink1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>'
        "</Types>",
        1,
    )
    entries["[Content_Types].xml"] = ct_xml.encode()

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in entries.items():
            zf.writestr(name, data)
    print("  external link [1]Data!A1 (cached 42) injected")


def main() -> int:
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        clean_src = td / "clean-model.xlsx"
        dirty_src = td / "dirty-model.xlsx"
        large_src = td / "large-model.xlsx"
        print("building clean-model.xlsx ...")
        build_clean(clean_src)
        print("building dirty-model.xlsx ...")
        build_dirty(dirty_src)
        print("building large-model.xlsx ...")
        build_large(large_src)
        print("recalculating with LibreOffice ...")
        recalc(clean_src, HERE / "clean-model.xlsx")
        recalc(dirty_src, HERE / "dirty-model.xlsx")
        recalc(large_src, HERE / "large-model.xlsx")
    print("post-processing dirty-model.xlsx ...")
    post_process_dirty(HERE / "dirty-model.xlsx")
    for f in ["clean-model.xlsx", "dirty-model.xlsx", "large-model.xlsx"]:
        p = HERE / f
        print(f"  {f}: {p.stat().st_size} B")
    return 0


if __name__ == "__main__":
    sys.exit(main())
