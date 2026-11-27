#!/usr/bin/env python3
"""
upgrade_dropdowns.py - make the dropdowns of an existing Lineage Template workbook grow with the Lists sheet.

Older templates tied each dropdown to a fixed range (e.g. =Lists!$G$3:$G$11), so values added to the
Lists sheet below that range did not appear. This script swaps each such dropdown for a named range
(lst_<list>) that covers every non-blank cell from row 3 down. All data is kept.

    python upgrade_dropdowns.py MyTemplate.xlsx                 # writes MyTemplate_upgraded.xlsx
    python upgrade_dropdowns.py MyTemplate.xlsx -o Fixed.xlsx

Close the workbook in Excel first. Keep each list without blank rows in between.
"""
import argparse
import os
import re
import sys

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

RX = re.compile(r"^=?'?Lists'?!\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)$", re.I)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook")
    ap.add_argument("-o", "--out")
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.workbook)[0] + "_upgraded.xlsx"

    wb = openpyxl.load_workbook(a.workbook)
    if "Lists" not in wb.sheetnames:
        sys.exit("No 'Lists' sheet in this workbook.")
    lists = wb["Lists"]
    names = {}
    changed = 0
    for ws in wb.worksheets:
        for dv in ws.data_validations.dataValidation:
            m = RX.match((dv.formula1 or "").strip())
            if not m or m.group(1).upper() != m.group(3).upper():
                continue
            col, first = m.group(1).upper(), int(m.group(2))
            header = str(lists[f"{col}{first - 1}"].value or col).strip().lower()
            name = "lst_" + re.sub(r"[^a-z0-9]+", "_", header).strip("_")
            if name not in names:
                names[name] = f"OFFSET(Lists!${col}${first},0,0,MAX(1,COUNTA(Lists!${col}${first}:${col}$1000)),1)"
                if name in wb.defined_names:
                    del wb.defined_names[name]
                wb.defined_names[name] = DefinedName(name, attr_text=names[name])
            dv.formula1 = f"={name}"
            changed += 1
    # move a note sitting inside a list column (it would be counted as a list value)
    for col in {re.search(r"\$([A-Z]+)\$", f).group(1) for f in names.values()}:
        for r in range(3, 1001):
            v = lists[f"{col}{r}"].value
            if isinstance(v, str) and v.startswith("Edit these lists"):
                lists[f"{col}{r}"].value = None
                lists["AA1"].value = v
    wb.save(out)
    print(f"{changed} dropdowns now use growing lists: {', '.join(sorted(names))}")
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
