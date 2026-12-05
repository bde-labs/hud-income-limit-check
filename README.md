# hud-income-limit-check

Check a HUD Section 8 income-limit workbook for size math, order, and year-over-year caps.

[![Checks](https://github.com/bde-labs/hud-income-limit-check/actions/workflows/checks.yml/badge.svg)](https://github.com/bde-labs/hud-income-limit-check/actions/workflows/checks.yml) ![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue) ![Zero Dependencies](https://img.shields.io/badge/dependencies-none-brightgreen) ![MIT License](https://img.shields.io/badge/license-MIT-green)

## Quickstart

Run directly with `uvx` or install with `pipx` (Python 3.9+, zero dependencies):

```sh
# Run without installing. Pass a workbook on your machine.
uvx --from git+https://github.com/bde-labs/hud-income-limit-check hud-income-limit-check path/to/input.xlsx

# Or install as a CLI command, then pass a local file
pipx install git+https://github.com/bde-labs/hud-income-limit-check
hud-income-limit-check path/to/input.xlsx

# Or clone the repository and run the module
git clone https://github.com/bde-labs/hud-income-limit-check.git && cd hud-income-limit-check
python3 -B -m hud_income_limit_check path/to/input.xlsx
```

`uvx` and `pipx` do not ship a workbook. This repository does not include a HUD file. The tests build a six-area made-up workbook in memory. A clean run of that workbook ends with:

```
result errors=0 warnings=0 infos=4
not checked: the four-person limits themselves (they need HUD's median, rent and poverty data); extremely low-income amounts beyond their order and the very low-income ceiling; nine or more people; whether any household qualifies. HUD's published workbook is the authority; this is not lending, housing, eligibility or legal advice.
```

An offline checker for HUD's yearly Section 8 income-limit workbook (`Section8-FY26.xlsx` and earlier years). It tests the very low-income (50%), extremely low-income and low-income (80%) limits for households of one to eight people against the arithmetic HUD publishes in its income-limits methodology. With last year's workbook it also tests HUD's cap and floor rules.

Engineering demo. It checks that a workbook agrees with HUD's published arithmetic. It does not say whether any household is eligible for anything. It is not lending, housing, eligibility or legal advice. HUD's published workbook is the authority. The cap and floor rule was reproduced exactly only for FY2026 against FY2025.

The tool only reads the files you give it. It never opens a network connection, never writes a file and never corrects a workbook.

## Run

Python 3.9 or later, standard library only.

```
python3 -B -m hud_income_limit_check [--json] [--prior LAST_YEAR.xlsx] [--cap-percent 10] FILE.xlsx
```

- `FILE.xlsx`: the workbook to check.
- `--prior LAST_YEAR.xlsx`: last year's workbook. Needed for the cap and floor check.
- `--cap-percent P`: the cap in force for the year of `FILE.xlsx`, in percent. The default, 10, is the FY2026 value. HUD's FY2025 methodology gives 9.23.
- `--json`: print one JSON object instead of text.

Each finding is one line: `<file> <place> <check> <severity>: <message>`. The place is the area's `fips`, `row-<n>` when the row has no usable `fips`, or `-` for the whole file. At most 10 lines are shown for each file, check and severity; the rest are counted in a `more not shown` line. A `result` line and a `not checked:` line end the output.

Exit codes: 0 with no error, 1 with an error, 2 for a usage error or a file that is not a readable workbook.

## How the workbook is read

The `.xlsx` file is read as a zip package: `xl/workbook.xml` names the first sheet, `xl/_rels/workbook.xml.rels` gives its part, and `xl/sharedStrings.xml` holds the text. The document properties (`docProps`) are never read, so a workbook with a damaged modified date still opens. Parts that contain `<!` (DOCTYPE, ENTITY, comment or CDATA) are refused.

## Checks

- `layout` (error): the 35 columns `fips`, `stusps`, `state`, `state_name`, `hud_area_code`, `hud_area_name`, `county`, `County_Name`, `county_town_name`, `metro`, `median<year>`, `l50_1` to `l50_8`, `ELI_1` to `ELI_8` and `l80_1` to `l80_8`, in that order. A header problem stops the file. In area rows: an empty cell, a text column stored as a number (for `fips` a leading zero may be lost), a number column that is not a whole number, a `fips` that is not 10 digits, a repeated `fips`, a `fips` whose first five digits are not `state` plus `county`, an extra column and an empty row. An `info` line gives the year and the number of areas.
- `median-100`, `step-50`, `order`, `eli-over` (error): every median is a multiple of $100; every `l50` and `l80` value is a multiple of $50; `l50` and `l80` rise with household size and `ELI` never falls; no `ELI` value is above the same-size `l50` value.
- `size-factor-differs` and `size-factor` (info): the family-size factors 70%, 80%, 90%, 108%, 116%, 124% and 132% of the four-person limit, rounded up to $50. A difference is never an error, because the cap and floor can move a value.
- `cap-floor` (error, needs `--prior`): for every size of `l50` and `l80`, `min(cap, max(floor, factor x four-person limit rounded up to $50))`, where the floor is 95% of last year's same-size limit rounded up to $50 and the cap is last year's same-size limit times (1 + cap percent) rounded down to $50. Areas are matched by `fips`, then by county code and area name. `unmatched-area` (warning) lists areas that cannot be matched, and `prior-year` (warning) says when the prior workbook is not for the year before.

## Test

```
bash check
```

The tests build tiny made-up workbooks in memory (six invented areas, a four-person limit of $40,000 and a prior year) with invented numbers. No HUD file is included.

## Contributing

Bug reports and sanitized fixtures are welcome. Open an [issue](https://github.com/bde-labs/hud-income-limit-check/issues) or start a [discussion](https://github.com/bde-labs/hud-income-limit-check/discussions). Run `bash check` from the repository root to verify all tests offline.
