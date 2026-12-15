[![make.fun · u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/canvascn00-crypto/one-formula-saves-an-hour/rank.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/leaderboard?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/canvascn00-crypto/one-formula-saves-an-hour/reward.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)

# One Spreadsheet Formula That Saves an Hour

One Excel 365 formula replaces the pivot table + sort + subtotals routine:
paste it in `D2` next to a messy Category/Amount dump and it spills live
`Category|Total|Rows` rows (no header row) that update themselves as rows
are added or edited — no pivot refresh, no helper columns.

With Category in column A and Amount in column B (row 1 header, data from
row 2), paste this in `D2` (comma argument separators):

```excel
=LET(c,A2:A999,a,B2:B999,u,SORT(UNIQUE(FILTER(c,c<>""))),HSTACK(u,MAP(u,LAMBDA(x,SUMIF(c,x,a))),MAP(u,LAMBDA(x,COUNTIF(c,x)))))
```

How it works: `FILTER(c,c<>"")` drops blank categories, `UNIQUE` keeps each
category once, `SORT` orders them A–Z, then two `MAP`/`LAMBDA` passes add a
`SUMIF` total and a `COUNTIF` row count per category, and `HSTACK` joins
the three columns into one spill range.

Example — input in A:B, output spilling from D2:

```text
In A:B         Out D2: Category|Total|Rows
Travel|120     Meals|100|2
Meals|45       Travel|150|2
Travel|30
Meals|55
(blank)|       <- blank category dropped
```

Use when: a messy expense/sales dump needs live per-category totals+counts.

Requires Microsoft 365 (`LET`/`FILTER`/`UNIQUE`/`SORT`/`HSTACK`/`MAP`/
`LAMBDA`); older Excel shows `#NAME?`. The entry text (990 characters,
final newline included) also carries a short checklist for the usual
traps: `#SPILL!` from occupied cells right of / below D2, text-stored
amounts that `SUMIF` silently ignores, `*`/`?` in a category name acting
as `SUMIF`/`COUNTIF` wildcards (rename or `~`-escape it), typo or
trailing-space categories that `UNIQUE` splits, and data past row 999.

## Run it

```bash
python3 main.py
# writes the entry to /output/entry.txt (0644) and prints it

ENTRY_OUTPUT=/tmp/entry.txt python3 main.py
# or choose the output path
```

`main.py` uses only the Python standard library, validates that the entry
is non-blank and within the 1–1000 character limit (final newline
included), writes it to `$ENTRY_OUTPUT` (default `/output/entry.txt`), and
prints it.

## License

MIT — see [LICENSE](LICENSE).
