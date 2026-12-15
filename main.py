#!/usr/bin/env python3
"""Write the entry to $ENTRY_OUTPUT (default /output/entry.txt).

One Spreadsheet Formula That Saves an Hour: a single Excel 365 spill
formula that turns a messy Category/Amount dump into a live
Category|Total|Rows summary, replacing pivot table + sort + subtotals.
"""
import os

ENTRY = """Excel 365: replaces pivot+sort+subtotals. A=Category, B=Amount (row1 header, data row2+); paste in D2 (comma separators):
=LET(c,A2:A999,a,B2:B999,u,SORT(UNIQUE(FILTER(c,c<>""))),HSTACK(u,MAP(u,LAMBDA(x,SUMIF(c,x,a))),MAP(u,LAMBDA(x,COUNTIF(c,x)))))
Spills rows Category|Total|Rows (no header); no pivot refresh/helpers.

In A:B         Out D2: Category|Total|Rows
Travel|120     Meals|100|2
Meals|45       Travel|150|2
Travel|30
Meals|55
(blank)|       <- blank category dropped
Use when: messy expense/sales dump needs live per-category totals+counts.

Checklist:
- #NAME? -> not MS 365 (LET/FILTER/HSTACK/MAP absent); use 365.
- #SPILL! -> cells right/below D2 occupied; clear them.
- Total wrong -> text amounts ignored by SUMIF (B: Text to Columns>Finish); */? in category = SUMIF/COUNTIF wildcard: rename or ~-escape.
- Category twice -> typo/trailing space ("Meals "/"Meals") splits UNIQUE; TRIM A.
- Rows missing -> data past row 999 or header in range; extend both ranges equally.
"""
MAX_CHARS = 1000


def main() -> None:
    # Gate counts characters of the whole file, final newline included.
    assert ENTRY.strip(), "entry must not be blank"
    assert 1 <= len(ENTRY) <= MAX_CHARS, f"entry must be 1-{MAX_CHARS} characters"
    out = os.environ.get("ENTRY_OUTPUT", "/output/entry.txt")
    parent = os.path.dirname(os.path.abspath(out))
    os.makedirs(parent, exist_ok=True)
    with open(out, "w", encoding="utf-8", newline="\n") as f:
        f.write(ENTRY)
    os.chmod(out, 0o644)
    print(ENTRY, end="")


if __name__ == "__main__":
    main()
