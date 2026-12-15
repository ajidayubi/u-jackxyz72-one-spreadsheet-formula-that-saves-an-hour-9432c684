#!/usr/bin/env python3
"""Entry: one Excel 365 formula that writes its own reorder list.

The program writes a fixed guide text to /output/entry.txt. Before
writing, it re-derives the example table's spill with plain Python
arithmetic (filter rows where stock < par, order = par - stock,
sort by order descending) and asserts the guide claims exactly
that result, so the printed example cannot drift from the formula.
"""
import os

# Example input rows as they sit in A2:C7 (Item, Stock, Par).
ROWS = [
    ("Pens", 4, 24),
    ("Paper", 30, 24),
    ("Ink", 2, 10),
    ("Tape", 9, 9),
    ("Glue", 0, 12),
    ("Clips", 15, 20),
]

# What the formula spills into E2:H5, biggest shortfall first.
EXPECTED = [
    ("Pens", 4, 24, 20),
    ("Glue", 0, 12, 12),
    ("Ink", 2, 10, 8),
    ("Clips", 15, 20, 5),
]

ENTRY_LINES = [
    "SELF-WRITING REORDER LIST (Excel 365)",
    "In E2: spills every item below par, biggest shortfall first,"
    " with order quantity:",
    "=LET(s,FILTER(A2:C7,B2:B7<C2:C7),"
    "SORT(HSTACK(s,INDEX(s,,3)-INDEX(s,,2)),4,-1))",
    "Item Stock Par -> spills Item Stock Par Order",
    "Pens 4 24      Pens 4 24 20",
    "Paper 30 24    Glue 0 12 12",
    "Ink 2 10       Ink 2 10 8",
    "Tape 9 9       Clips 15 20 5",
    "Glue 0 12      (Paper/Tape: not below par)",
    "Clips 15 20",
    "USE IT after each stock count: no helper column, no dragging"
    " down hundreds of rows, no eyeballing reorders. Change a count,"
    " the list rebuilds itself for your supplier.",
    "ERROR CHECKLIST",
    "- #SPILL!: landing area blocked; clear E2:H100, paste again.",
    "- Item missing: stock is text (\"4\" from a CSV) and won't"
    " compare as a number; select B, Data > Text to Columns > Finish.",
    "- Blank stock = 0: uncounted items get a full order;"
    " count/delete first.",
    "- Ranges end on one row (A2:C7/B2:B7/C2:C7) or FILTER gives"
    " #VALUE!.",
    "- #NAME?: LET/HSTACK need Microsoft 365; older Excel/Sheets"
    " can't run it.",
]

ENTRY = "\n".join(ENTRY_LINES)


def spill(rows):
    """Python twin of the formula: FILTER stock<par, append par-stock,
    SORT by that new column descending."""
    kept = [(item, stock, par, par - stock)
            for item, stock, par in rows if stock < par]
    return sorted(kept, key=lambda r: r[3], reverse=True)


# The guide's claimed spill must equal the recomputed one, row by row.
assert spill(ROWS) == EXPECTED, spill(ROWS)
for item, stock, par, order in EXPECTED:
    assert f"{item} {stock} {par} {order}" in ENTRY, item
# Paper (30 >= 24) and Tape (9 = 9, not below par) must not spill.
assert all(name not in [r[0] for r in EXPECTED]
           for name in ("Paper", "Tape"))
# Gate: 1..1000 characters including the trailing newline.
assert ENTRY.strip() and 1 <= len(ENTRY) + 1 <= 1000, len(ENTRY) + 1
for part in ("=LET(s,FILTER(", "USE IT", "ERROR CHECKLIST", "#SPILL!"):
    assert part in ENTRY, part


def main() -> None:
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "entry.txt")
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(ENTRY + "\n")
    os.chmod(path, 0o644)


if __name__ == "__main__":
    main()
