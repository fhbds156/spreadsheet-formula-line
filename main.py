#!/usr/bin/env python3
"""Write the spreadsheet-formula entry to entry.txt.

The brief: one reusable Sheets or Excel formula that gives back an
hour, with a tiny example table, a when-to-use line and an error
checklist, in at most 1000 characters. Chosen formula: a single
Excel 365 spill (LET + UNIQUE + FILTER + HSTACK + SUMIF) that turns
a long Category/Amount list into a live total-by-category table --
no pivot table to build or refresh, no SUMIF to drag down, and new
categories appear on their own. The example arithmetic (Food
12 + 8 = 20) verifies at a glance, and the checklist covers the
traps that actually bite: #SPILL!, amounts stored as text, trailing
spaces splitting a category, and rows past the range.
"""

import os
import stat
from pathlib import Path

ENTRY = """Excel 365: 1,000 expense rows become a live total-by-category table - no pivot, no SUMIF drag-down.

Paste in D2:
=LET(u,UNIQUE(FILTER(A2:A1000,A2:A1000<>"")),HSTACK(u,SUMIF(A2:A1000,u,B2:B1000)))

Example A=Category, B=Amount:
Food | 12
Travel | 40
Food | 8
Books | 15
-> spills in D2:E4:
Food | 20
Travel | 40
Books | 15

When: month-end expenses, sales by rep, stock by warehouse. Paste once; totals rebuild as rows grow, new categories appear alone - no hour lost to pivot-refreshing and copy-down checks.

Fixes:
- #SPILL! Clear everything below and right of D2.
- Total too low: text amounts (stray $/space) are ignored. Select B, Data > Text to Columns > Finish.
- "Food" and "Food " split in two: trailing space. Clean A with =TRIM(A2) in a helper column.
- Blank category dropped on purpose: its amount is uncounted - label every row.
- Rows past 1000 missing: extend both ranges equally (A2:A5000, B2:B5000).
- #NAME? LET/HSTACK need Microsoft 365 Excel, not older Excel."""


def check_gate(entry: str) -> None:
    """Fail loudly rather than emit an entry the sealed scorer rejects.

    The gate is UTF-8 text of 1 to 1000 characters, not only
    whitespace. The count excludes the trailing newline we append.
    """
    if not 1 <= len(entry) <= 1000:
        raise ValueError(f"entry is {len(entry)} characters, gate is 1-1000")
    if not entry.strip():
        raise ValueError("entry must not be only whitespace")
    entry.encode("utf-8")


def main() -> int:
    check_gate(ENTRY)
    output_dir = Path(os.environ.get("MAKEFUN_OUTPUT_DIR") or "/output")
    output_dir.mkdir(parents=True, exist_ok=True)
    entry = output_dir / "entry.txt"
    entry.write_bytes((ENTRY + "\n").encode("utf-8"))
    try:
        entry.chmod(stat.S_IRUSR | stat.S_IWUSR | stat.S_IRGRP | stat.S_IROTH)
    except OSError:
        pass
    # Read back and verify: a silently truncated write would fail the
    # gate in the sandbox even though it looked fine here.
    if entry.read_bytes() != (ENTRY + "\n").encode("utf-8"):
        raise OSError("entry.txt read-back does not match the entry")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
