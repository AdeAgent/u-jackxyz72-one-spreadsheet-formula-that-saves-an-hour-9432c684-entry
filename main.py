#!/usr/bin/env python3
"""Write the entry text: one Excel 365 reconciliation formula guide."""

import os
from pathlib import Path

LINES = [
    "What's Missing? List Every Unpaid Invoice in One Cell",
    "Excel 365, paste in D2 (spills down). A2:A1001 expected, B2:B1001 received:",
    '=IFERROR(LET(a,IF(A2:A1001="","",TRIM(A2:A1001)),b,IF(B2:B1001="","",TRIM(B2:B1001)),SORT(UNIQUE(FILTER(a,(a<>"")*ISNA(XMATCH(a,b)))))),"✓ Nothing missing — every item is accounted for")',
    "A expected | B received | D result",
    "INV-104 | INV-101 | INV-103",
    "INV-101 | INV-102 | INV-104",
    '" INV-103 " | INV-105 |',
    "INV-104 | (blank) |",
    "INV-102 | |",
    "(blank) | |",
    "INV-103/104 are in A, never in B: trimmed, deduped, sorted. INV-105 (B only) isn't listed; none missing → the ✓ line.",
    "When: invoice, stock or attendance reconciliation — 1,000 rows in one cell, no VLOOKUP drag, no manual filtering.",
    "Checklist:",
    "• 00123 (text) ≠ 123 (number): format both lists alike.",
    "• #SPILL! → clear cells below D2. #NAME? → needs Microsoft 365.",
    "• TRIM fixes edge spaces only; inner/non-breaking spaces still mismatch.",
    "• Duplicates in A collapse to one line; raise 1001 for longer lists.",
]


def main() -> None:
    out_dir = Path(os.environ.get("MAKEFUN_OUTPUT_DIR", "/output"))
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "entry.txt").write_text("\n".join(LINES) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
