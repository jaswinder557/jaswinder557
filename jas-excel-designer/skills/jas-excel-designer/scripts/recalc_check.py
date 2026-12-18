#!/usr/bin/env python3
"""Recalculate a workbook with LibreOffice (on a copy) and report formula problems.

Usage: python3 recalc_check.py workbook.xlsx [--json]

Checks:
  1. Every formula cell after recalculation: #REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!
  2. Formulas that use Excel 365/2021-only functions (XLOOKUP, FILTER, LET, ...).
     LibreOffice before 24.8 can't calculate these, so they are listed as
     "not verifiable here" rather than errors.
  3. Hard-coded numbers on sheets whose name says they are calculated
     (Calc, Dashboard, Summary, Report): usually a mistake.

The original file is never modified. Exit code 0 = clean, 1 = errors found, 2 = could not check.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
MODERN = ("XLOOKUP", "XMATCH", "FILTER", "UNIQUE", "SORT", "SORTBY", "SEQUENCE",
          "LET", "LAMBDA", "TEXTSPLIT", "TEXTJOIN", "VSTACK", "HSTACK", "TAKE", "DROP",
          "CHOOSECOLS", "CHOOSEROWS", "IFS", "SWITCH", "MAXIFS", "MINIFS", "RANDARRAY")
CALC_SHEETS = re.compile(r"calc|dashboard|summary|report", re.I)


def recalc_copy(src: Path, workdir: Path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None, "LibreOffice (soffice) not found; formulas were not recalculated"
    profile = (workdir / "profile").as_uri()
    out = workdir / "out"
    out.mkdir()
    try:
        subprocess.run([soffice, f"-env:UserInstallation={profile}", "--headless",
                        "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(src)],
                       capture_output=True, timeout=180, check=False)
    except subprocess.TimeoutExpired:
        return None, "LibreOffice timed out; formulas were not recalculated"
    res = out / (src.stem + ".xlsx")
    if not res.exists():
        return None, "LibreOffice did not produce a recalculated copy"
    return res, None


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    src = Path(sys.argv[1]).resolve()
    as_json = "--json" in sys.argv
    formulas = load_workbook(src, data_only=False)

    report = {"file": str(src), "formula_cells": 0, "errors": [], "modern_functions": [],
              "hardcoded_on_calc_sheets": [], "note": None}
    modern_cells = set()
    for ws in formulas.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    report["formula_cells"] += 1
                    up = v.upper()
                    used = [f for f in MODERN if re.search(rf"\b{f}\s*\(", up)]
                    if used:
                        modern_cells.add((ws.title, c.coordinate))
                        report["modern_functions"].append(
                            {"cell": f"{ws.title}!{c.coordinate}", "functions": used})
                elif (isinstance(v, (int, float)) and not isinstance(v, bool)
                      and CALC_SHEETS.search(ws.title)):
                    report["hardcoded_on_calc_sheets"].append(f"{ws.title}!{c.coordinate}={v}")

    with tempfile.TemporaryDirectory() as td:
        res, err = recalc_copy(src, Path(td))
        if err:
            report["note"] = err
        else:
            values = load_workbook(res, data_only=True)
            for ws in formulas.worksheets:
                vws = values[ws.title]
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("="):
                            val = vws[c.coordinate].value
                            if isinstance(val, str) and val.strip() in ERRORS:
                                if (ws.title, c.coordinate) in modern_cells:
                                    continue  # not verifiable in this LibreOffice
                                report["errors"].append(
                                    {"cell": f"{ws.title}!{c.coordinate}", "error": val,
                                     "formula": c.value})

    if as_json:
        print(json.dumps(report, indent=2))
    else:
        print(f"File: {src.name}")
        print(f"Formula cells: {report['formula_cells']}")
        if report["note"]:
            print(f"WARNING: {report['note']}")
        print(f"Errors after recalculation: {len(report['errors'])}")
        for e in report["errors"][:50]:
            print(f"  {e['cell']}: {e['error']}   {e['formula']}")
        if report["modern_functions"]:
            print(f"Excel 365/2021-only formulas (check in Excel, not verifiable here): "
                  f"{len(report['modern_functions'])}")
            for m in report["modern_functions"][:10]:
                print(f"  {m['cell']}: {', '.join(m['functions'])}")
        if report["hardcoded_on_calc_sheets"]:
            print(f"Typed numbers on calculated sheets (review): "
                  f"{len(report['hardcoded_on_calc_sheets'])}")
            for h in report["hardcoded_on_calc_sheets"][:10]:
                print(f"  {h}")
        print("RESULT:", "CLEAN" if not report["errors"] and not report["note"] else "FIX NEEDED")
    sys.exit(2 if report["note"] else (1 if report["errors"] else 0))


if __name__ == "__main__":
    main()
