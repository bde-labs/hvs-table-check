# hvs-table-check

Check a Census Housing Vacancy Survey Table 8 workbook for inventory sums and published rates.

[![Checks](https://github.com/bde-labs/hvs-table-check/actions/workflows/checks.yml/badge.svg)](https://github.com/bde-labs/hvs-table-check/actions/workflows/checks.yml) ![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue) ![Zero Dependencies](https://img.shields.io/badge/dependencies-none-brightgreen) ![MIT License](https://img.shields.io/badge/license-MIT-green)

## Quickstart

Run directly with `uvx` or install with `pipx` (Python 3.9+, zero dependencies):

```sh
# Run without installing. Pass a workbook on your machine.
uvx --from git+https://github.com/bde-labs/hvs-table-check hvs-table-check path/to/histtab8.xlsx

# Or install as a CLI command, then pass a local file
pipx install git+https://github.com/bde-labs/hvs-table-check
hvs-table-check path/to/histtab8.xlsx

# Or clone the repository and run the module
git clone https://github.com/bde-labs/hvs-table-check.git && cd hvs-table-check
python3 -B -m hvs_table_check path/to/histtab8.xlsx
```

`uvx` and `pipx` do not ship a workbook. This repository does not include a Census file. The tests build a made-up Table 8 workbook in memory. A clean run of that workbook ends with:

```
result errors=0 warnings=0 infos=6
counts layout=1 placeholder=1 revised=4
not checked: Tables 1, 3 to 7 and 9 to 13, regions, rental vacancy rates, margins of error, seasonal adjustment, what any number means for the housing market
```

An offline checker for a saved copy of the U.S. Census Bureau's Housing Vacancy Survey "Table 8" workbook (`histtab8.xlsx`, quarterly estimates of the total housing inventory, numbers in thousands, 1965 to now). It tests whether the sheet reads cleanly and whether its counts add up. Given the Census homeownership table (Table 14, `histtab14.xlsx`) or the homeowner vacancy table (Table 2, `histtab2.xlsx`), it also tests whether their published United States rates follow from the Table 8 counts.

This is an engineering demo. It does layout checks and arithmetic only. It says nothing about what vacancy or homeownership means, and it is not housing, lending or investment advice. The Census Bureau's published tables are the authority; when this tool and the Census Bureau disagree, the Census Bureau wins.

It reads only the files you name, writes nothing, and never uses the network. Python 3.9 or later, standard library only (no spreadsheet library: the `.xlsx` file is read as a zip package of XML parts).

## Run

```
python3 -B -m hvs_table_check [--json] [--homeownership TABLE14.xlsx] [--homeowner-vacancy TABLE2.xlsx] TABLE8.xlsx
```

Each finding is one line: `<file> <year>Q<quarter> <vintage> <check> <severity>: <message>`, where the vintage is `orig` (first published) or `r1`, `r2`, ... (a revised block). A line about the whole file uses `-` for the quarter and vintage. After the findings come a `result` line, a `counts` line and a `not checked:` line. `--json` prints one JSON object instead.

Exit codes: 0 when there is no error, 1 when there is at least one error, 2 for a usage problem or a file that is not a readable workbook.

## What it checks

- `layout` (Table 8): the sheet is a run of year blocks. A block is a year row (column A empty, one visible year such as `1966`, `19651` with footnote 1, or `2002r4` for a revised block), a row of quarter headers `1st Qtr` to `4th Qtr` (a leading `*` is allowed), then the 14 labels `All housing units` to `Renter` in order, written with leader dots. Each value is a whole number or empty. A cell hidden inside a merged range is ignored, because Excel does not show it. A column with all 14 values empty is a placeholder (`info`); a column with some empty is an error. A quarter that appears twice in one vintage is an error. A quarter published both first and revised gets an `info` `revised` line.
- `sum` (Table 8): in every complete column, five identities must hold to within 2 (thousand), because every figure is rounded to the nearest thousand: all housing units = vacant + total occupied; total occupied = owner + renter; vacant = year-round vacant + seasonal; year-round vacant = for rent + for sale only + rented or sold + held off market; held off market = occasional use + URE + other. Before 1973 the Census footnote says the year-round types do not add to the total, so that identity is an `info` `sum-pre1973` line there instead of an error.
- `rate` (Tables 14 and 2): the homeownership rate is recomputed as 100 x owner / total occupied, and the homeowner vacancy rate as 100 x for sale only / (owner + for sale only), each rounded half up to one decimal. Each published value is paired with the Table 8 count of the same kind of vintage (a first-published value with the first-published block, a revised value with the revised block). A difference of more than 0.1 is a `warning`, or an `info` `rate-vintage` line when another vintage of the same quarter agrees.

The 2-thousand and 0.1 tolerances were measured on the files published in late 2026. The Census Bureau does not publish them.

## Not checked

Tables 1, 3 to 7 and 9 to 13, the regional rows, rental vacancy rates, margins of error, seasonal adjustment, and anything about the housing market.

## Tests

`bash check` runs the unit tests offline. Every workbook in the tests is made up and built in memory; no Census file is included.

## Contributing

Bug reports and sanitized fixtures are welcome. Open an [issue](https://github.com/bde-labs/hvs-table-check/issues) or start a [discussion](https://github.com/bde-labs/hvs-table-check/discussions). Run `bash check` from the repository root to verify all tests offline.
