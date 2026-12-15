#!/usr/bin/env python3
"""Write the spreadsheet-formula entry to /output/entry.txt."""

import os

ENTRY = """Every unpaid invoice in one cell (Excel 365). Paste in F2:
=LET(ids,A2:A1000,amt,B2:B1000,paid,D2:D1000,keep,(ids<>\"\")*ISNA(MATCH(ids,paid,0)),FILTER(HSTACK(ids,amt),keep=1,\"All paid\"))

Example (A=invoice, B=$, D=paid ID):
A       B    D       -> spills from F2:
INV-1   120  INV-1      INV-2   80
INV-2   80   INV-3      INV-4   200
INV-3   50
INV-4   200

When: month-end reconciliation. No VLOOKUP helper dragged down
hundreds of rows, no eye-filtering: one spill lists what is still
owed and updates as rows are added.

Checklist:
- #SPILL!: clear F:G below F2; the spill needs empty cells.
- D must match A exactly: \"INV-2 \" (trailing space) or a number
  stored as text will not match; clean with TRIM/VALUE.
- Keep ranges aligned/long enough (all end row 1000); past that,
  invoices are silently missed.
- Empty A rows ignored, empty D fine; duplicated A appears twice,
  so dedupe first. Text amounts will not SUM; convert to numbers.
"""


def main() -> None:
    out = os.environ.get("OUTPUT_PATH", "/output/entry.txt")
    parent = os.path.dirname(out)
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(out, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(ENTRY)
    os.chmod(out, 0o644)


if __name__ == "__main__":
    main()
