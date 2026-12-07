# CBO Baseline Detail Data

Standardized, machine-readable data derived from the Congressional Budget Office's (CBO) *Baseline Projections for Selected Programs*.

This repository transforms CBO baseline detail spreadsheets into tidy CSV outputs with consistent columns, period-aware organization, and source-cell lineage. It is designed to make this data easier to process programmatically and to allow for reproducible, verifiable analysis across program areas and workbook vintages.

The canonical source of data remains [Baseline Projections for Selected Programs](https://www.cbo.gov/data/baseline-projections-selected-programs).

## Feedback

This is a pipeline for making CBO's baseline detail datasets more machine-readable. Feedback is welcome on the structure of this repository, how best to format individual datasets, and any other improvements. Please send comments to CBO's Office of Communications at communications@cbo.gov.

---

## Data Format

Processed datasets use a **tidy long format**—generally one row per numeric source worksheet cell. Each row records the measure, its period and unit, its location in the source workbook, and a hierarchy-aware category path.

Most processed files contain a common set of 20 columns. USDA files contain three additional hierarchy columns because the USDA workbook includes many distinct tables, sections, and subsections in a single worksheet.

### Common Processed CSV Schema

Most files in `data/processed/`, including `dod_medicare/baseline_2026-02.csv`, contain these columns:

| Column | Type | Description |
|--------|------|-------------|
| `program` | string | Canonical program name, such as `DoD Medicare` |
| `category` | string | Leaf row label from the source worksheet |
| `fiscal_year` | integer or blank | Fiscal year when the row represents a fiscal-year observation; blank for other period types |
| `year` | integer or blank | Single year the observation belongs to, whatever its period basis; blank for multiyear periods |
| `value` | numeric or blank | Source-cell value, interpreted using `unit`; blank when the source prints a marker instead of a number |
| `value_marker` | string | Literal symbol the source prints in place of a number, such as `*` or a footnote letter; blank when `value` is present |
| `value_note` | string | Worksheet legend or footnote text defining `value_marker`; blank when `value` is present |
| `value_status` | string | `reported` when `value` holds the source number, `source_marker` when the source prints a symbol such as `*` or a footnote letter instead, or `not_reported` when the source prints `n.a.` or a dash, or a configured budget-window cell is blank |
| `unit` | string | Source-derived unit of measurement |
| `source_file` | string | Source workbook filename |
| `source_sheet` | string | Source worksheet name |
| `is_total` | boolean | `true` when the row is identified as a subtotal or total |
| `program_id` | string | Stable numeric CBO publication or source identifier |
| `category_path` | string | Full hierarchy-aware path identifying the table context and leaf category |
| `period_type` | string | Normalized period classification |
| `period_start_year` | integer or blank | First year represented by the observation |
| `period_end_year` | integer or blank | Last year represented by the observation |
| `period_label` | string | Normalized source period label |
| `source_row` | integer | One-based source worksheet row |
| `source_column` | integer | One-based source worksheet column |

Actual DoD Medicare example:

```csv
program,category,fiscal_year,year,value,value_marker,value_note,value_status,unit,source_file,source_sheet,is_total,program_id,category_path,period_type,period_start_year,period_end_year,period_label,source_row,source_column
DoD Medicare,Estimated Outlays From the MERHCF,2026,2026,13604.0,,,reported,Millions of dollars,54946-2026-02-dodmedicare.xlsx,DoD-MERHCF_02-2026,true,54946,Department of Defense Medicare-Eligible Retiree Health Care Fund / BUDGET INFORMATION / Estimated Outlays From the MERHCF,fiscal_year,2026,2026,2026,13,4
```

### USDA Additional Fields

USDA processed files, such as `usda_farm_programs/baseline_2026-02.csv`, contain 23 columns. They include all common columns plus the following three fields between `category_path` and `period_type`:

| Column | Type | Description |
|--------|------|-------------|
| `table_title` | string or blank | Highest-level source table containing the observation, such as `PROGRAM PAYMENT SUMMARY` or `CORN SUPPLY AND USE` |
| `section` | string or blank | Section within the source table, such as `Participation`, `Supply`, or `Prices` |
| `subsection` | string or blank | Additional hierarchy level when present; blank when the source row has no subsection |

Actual USDA example:

```csv
program,category,fiscal_year,year,value,value_marker,value_note,value_status,unit,source_file,source_sheet,is_total,program_id,category_path,table_title,section,subsection,period_type,period_start_year,period_end_year,period_label,source_row,source_column
USDA Farm Programs,Commodity Credit Corporation Price Support and Related Programs,2025,2025,3695.0,,,reported,Millions of dollars,51317-2026-02-usda.xlsx,USDA Baseline_02-2026,false,51317,ACCOUNTS COMPARABLE TO THE USDA BASELINE (Summary) / Commodity Credit Corporation Price Support and Related Programs,ACCOUNTS COMPARABLE TO THE USDA BASELINE (Summary),,,fiscal_year,2025,2025,2025,107,3
```

The USDA hierarchy fields make it possible to distinguish repeated category labels. For example, a category such as `Corn`, `Total`, `Outlays`, or `Marketing-Year Average` can occur in multiple tables or sections. Use `category_path`, or the combination of `table_title`, `section`, `subsection`, and `category`, to identify the intended series.

Example:

```python
import pandas as pd

df = pd.read_csv("data/processed/usda_farm_programs/baseline_2026-02.csv")

corn_supply = df[
    (df["table_title"] == "CORN SUPPLY AND USE")
    & (df["section"] == "Supply")
    & (df["category"] == "Production")
]

print(corn_supply[["fiscal_year", "value", "unit"]])
```

### Units

The `unit` column must be used when interpreting or aggregating `value`. Units can vary within the same processed file.

`Percent` values use percentage points: a cell that Excel displays as `4.53%`
is exported as `4.53`, not its stored fraction `0.0453`. Values already given
in percent are not scaled again. An `Index ratio` is not a percentage.

For example, `dod_medicare/baseline_2026-02.csv` includes:

- `Millions of dollars`
- `Thousands of people`
- `Dollars per beneficiary`

The USDA file includes financial and nonfinancial measures, including examples such as:

- `Millions of dollars`
- `Millions`
- `Thousands`
- `Percent`
- `Percentage of base acres`
- `Dollars per bushel`
- `Dollars per pound`
- `Dollars per hundredweight`

Do not aggregate values across different units without first filtering or converting them. Unit labels are preserved from the source-derived output and should be interpreted together with `category_path` and the dataset-specific schema documentation.

> **`is_total` note:** Rows with `is_total=true` may overlap with component rows. Summing totals and components together will generally double-count values. Select the intended hierarchy level before aggregating.

### How Totals Are Identified

A row is marked `is_total=true` when its label names it a total or subtotal, **or** when its
values reproduce the sum of a contiguous run of neighbouring rows in the same measure series
across the periods they share. The second rule matters because CBO often presents a sum under
a descriptive name: PBGC's `Gross Outlays` is the sum of the four benefit and administration
lines above it, and Social Security's `Estimated Outlays for Benefits` is the sum of the
benefit components listed beneath it. Neither label contains the word "total".

A label or heading that starts with "All" and names a plural group, such as "All New Loans" or
"All Disabled Workers", is also treated as a total. "All Milk Price" and "All other ..." are not.

Rows printed beneath a heading that names a total, such as "Total Spending for Pell Grants /
Estimated outlays", report that total and are flagged too. This does not apply to a table
title, to a "... Totals" summary block whose rows add up to one another (Medicare Totals), or
to a panel that prints its own "Total" row. Rows under those headings keep their own status.

Detection proceeds from the innermost subtotal outward, so a grand total is recognized as the
sum of its subtotals rather than double-counting the detail beneath them. The comparison
allows for the independent rounding of each published figure, which is why CBO notes that
components may not sum to totals.

When intervening rows report different measures, a parse plan can identify
a noncontiguous aggregate with `total_rows`. For example, February 2026 SNAP
row 13 sums the budget authority on rows 19, 21, and 23, not the intervening
outlays row. A share labeled “Percent of total funding” is not itself a total.
Conversely, `non_total_rows` rules out an arithmetic coincidence. In June
2024 USDA Appendix B, row 33 is a borrowing limit: subtracting losses from
it gives the remaining authority. The limit is an input, not a subtotal.

The FY2021–FY2024 Student Loans credit reestimate tables have just one
fiscal-year column. Each prints `Subtotal, Direct Loans` twice: once under
Direct Student Loans and once under Guaranteed Student Loans. Use
`category_path` to distinguish them; `category` preserves the printed caption.

### Period Types

The `period_type` column captures the reporting period associated with each observation:

| `period_type` | Meaning |
|---|---|
| `fiscal_year` | Federal fiscal year |
| `calendar_year` | Calendar year, including measures reported as of December 31 |
| `award_year` | Award year, such as `2024-2025` |
| `school_year` | School year, such as `2024-2025` |
| `cumulative_fiscal_years` | Multiyear sum published in its own column, such as `2027-2031` |
| `marketing_year` | USDA supply-and-use panels headed "Marketing Year" or "June-May Year" |
| `average_annual_growth` | Average annual rate of growth over a span, such as `2020-2030 (Percent)` |
| `period_average` | Average over a span, such as average insurance coverage for `2019-2028` |
| `unmapped` | Nonstandard sheet whose period could not be identified from the source headers |

A single worksheet routinely mixes bases. The Social Security workbook reports its budget
panel by fiscal year, its beneficiary counts and average benefits as of December 31, and its
key assumptions by calendar year, all under one set of year headers. The basis is read from
the section labels as the sheet is scanned, so each panel carries the period type the source
states for it.

Use `year` when you need the year for every single-year observation regardless of basis.
`fiscal_year` is populated only for `fiscal_year` rows, so that it never presents a
calendar-year figure as a fiscal-year one. `period_start_year`, `period_end_year`, and
`period_label` describe the full period and are populated for multiyear rows as well.

### Multiyear Columns

Where a source table publishes multiyear sums beside its annual columns, those columns are
included as separate observations with `period_type=cumulative_fiscal_years` and a
`period_label` such as `2027-2031`. They are sums of the annual columns, so exclude them
before aggregating across periods.

The USDA dairy premium schedules printed below the annual dairy tables are
excluded from these time series. Their columns are coverage levels, not
years; for example, February 2026 rows 932–933 report premiums at the
coverage levels in row 931.

### Values the Source Does Not Print

Some source cells report an observation with a symbol rather than a number. CBO uses `*` for a
quantity between zero and $500 million, `**` for fewer than 500 people, and a footnote letter
where a figure is not meaningful, as with the Old-Age and Survivors Insurance trust fund
balance after exhaustion (printed bare, `c`, or in parentheses, `(k)`, which is recorded as `k`).
Those observations are present in the processed files with a blank
`value`, the literal symbol in `value_marker`, and the worksheet's own definition of the
symbol in `value_note`:

```csv
program,category,fiscal_year,year,value,value_marker,value_note,value_status,unit,...
Social Security,Parents of deceased workers,2030,2030,,*,between zero and $500 million,source_marker,Billions of dollars,...
```

Filter on `value_status=reported` when you need only numeric observations. Cells on a data row
that read `n.a.` or a dash (`---`, `–`, `-`) are emitted with a blank `value`, the source text in
`value_marker`, and `value_status=not_reported`; `value_note` carries the worksheet's `n.a.`
legend where one exists. A row whose period cells are all such placeholders is treated as a
heading, and `n.a.` under a multiyear budget total on a calendar-year row is omitted because the
span does not apply. Where a parse plan declares the full budget window, blank cells are also
emitted as `not_reported` so every year in the window is present, as with Federal Mortgages
cash receipts:

```csv
program,category,fiscal_year,year,value,value_marker,value_note,value_status,unit,...
Mortgages,Cash Receipts,2025,2025,,n.a.,not applicable,not_reported,Millions of dollars,...
```

A few rows report a month rather than a quantity, such as `First Month for Which COLA Is
Effective`. Those carry the month number in `value` with `unit` set to `Month of year`; the
year is the observation's own `year`.

`FRA for Worker Reaching 62 This Year` rows report a full retirement age with `unit` set to
`Years of age`. Where the source prints an age across two lines, such as `66 and` above
`4 months`, `value` is the age in years rounded to four decimals (`66.3333`).

---

## Schema and Metadata Model

Stable structure and release-specific information are kept separate:

1. [`schemas/common_fields.schema.json`](schemas/common_fields.schema.json)
   defines reusable field types and constraints.
2. [`schemas/baseline_detail.schema.json`](schemas/baseline_detail.schema.json)
   defines the standard row layout.
3. [`schemas/usda_baseline_detail.schema.json`](schemas/usda_baseline_detail.schema.json)
   extends that layout with USDA hierarchy fields.
4. Each `data/processed/<dataset>/schema.json` fixes the logical dataset's
   program identity and references the appropriate shared row schema.
5. Each release's `.metadata.json` contains its vintage, source files,
   worksheets, row count, period coverage, units, CSV hash, and annotations.

The generated [`schemas/README.md`](schemas/README.md) indexes the dataset
schemas. The root [`catalog.json`](catalog.json) indexes every logical dataset
and release for machine discovery.

## Superscript Notes

During the schema step, the raw XLSX files are opened with rich-text support so
actual superscript markers can be associated with their note definitions.
Resolved annotations are stored in the affected release's `.metadata.json`,
keyed to `category_path` and the exact source label cell.

Some workbooks type the marker into the label instead of formatting it as a
superscript, as in "Amounts Paid to Providers and Recovered (f)" or "Loan
Activity*". A typed trailing "(letters)" marker is treated like a superscript
when every letter has a footnote paragraph in the sheet's notes. A trailing
"*" is dropped from the label when the sheet prints a note that begins with
"*". In both cases `category` and `category_path` carry the base label, and
the original text is kept as the binding's `source_label`.

Annotations are not embedded in the stable row schemas because their wording
and marker assignments can vary by release. Schema generation exits nonzero if
a referenced source file or sheet is unavailable, or if an annotation marker
cannot be resolved.

---

## Pipeline Overview

The pipeline runs six steps in order. Each step logs its start time, completion time, and pass/fail status, and the runner stops on the first failure.

| Step | Command | Description |
|------|---------|-------------|
| download | `python scripts/run_pipeline.py --step download` | Discover and download CBO workbooks to `data/raw/` |
| inspect | `python scripts/run_pipeline.py --step inspect` | Profile workbooks and write `internal_review/docs/inspection_report.md`, including layout findings (repeated year headers, period blocks, cumulative columns, period-basis declarations, unit transitions, marker and text cells, wrapped labels) to check against parse plans |
| validate-plans | `python scripts/run_pipeline.py --step validate-plans` | Reject malformed parse plans in `config/parse_plans/` before transforming |
| transform | `python scripts/run_pipeline.py --step transform` | Parse all workbook sheets into CSVs in `data/processed/` |
| verify | `python scripts/run_pipeline.py --step verify` | Reconcile processed CSVs against source cell values; write `internal_review/docs/verification_report.md` |
| schema | `python scripts/run_pipeline.py --step schema` | Generate schemas, refresh each release's checksum, row count and footnote bindings, and rebuild `catalog.json` |

---

## How to Access the Data Files

```python
import pandas as pd

# Common-schema example: DoD Medicare outlays
dod = pd.read_csv("data/processed/dod_medicare/baseline_2026-02.csv")

outlays = dod[
    dod["category"].eq("Estimated Outlays From the MERHCF")
][["fiscal_year", "value", "unit"]]

print(outlays)
```

```python
import pandas as pd

# USDA example: select a category using its full category path
usda = pd.read_csv("data/processed/usda_farm_programs/baseline_2026-02.csv")

support = usda[
    usda["category_path"].eq(
        "ACCOUNTS COMPARABLE TO THE USDA BASELINE (Summary) / "
        "Commodity Credit Corporation Price Support and Related Programs"
    )
][["fiscal_year", "value", "unit"]]

print(support)
```

```r
# Read processed files in R
dod <- read.csv("data/processed/dod_medicare/baseline_2026-02.csv")
usda <- read.csv("data/processed/usda_farm_programs/baseline_2026-02.csv")
```

---

## How to Install and Run This Code

### 1. Install Conda

Install either the [Anaconda Distribution](https://www.anaconda.com/download) or [Miniconda](https://docs.conda.io/projects/miniconda/en/latest/).

Internet access is required to create the environment and run the `download` step. Later pipeline steps can use workbooks already cached in `data/raw/`.

### 2. Download the Code from GitHub

- **With git installed:** Clone the repository:
  ```bash
  git clone https://github.com/us-cbo/cbo-data-baseline-detail.git
  cd cbo-baseline-detail-data
  ```
- **Without git:** Download a zipped copy of the repository from GitHub, extract it, and navigate to the extracted directory.

### 3. Create the Conda Environment

From the repository root, create the environment defined in `environment.yml`:

```bash
conda env create -f environment.yml
```

This creates an environment named `cbo-baseline-detail-data` with the following project dependencies:

- Python 3.12
- pandas 2.1 or later
- openpyxl 3.1 or later
- requests 2.31 or later
- beautifulsoup4 4.12 or later
- PyYAML 6.0.2 or later
- lxml 4.9 or later

### 4. Activate the Environment

Activate the environment before running the pipeline or individual scripts:

```bash
conda activate cbo-baseline-detail-data
```

If `environment.yml` changes after the environment has been created, update the existing environment with:

```bash
conda env update -f environment.yml --prune
```

### 5. Deactivate the Environment

When finished, deactivate it with:

```bash
conda deactivate
```

---

## Examples of How To Run the Code

All commands below should be run from the repository root while the `cbo-baseline-detail-data` environment is active.

### Full Pipeline

```bash
conda activate cbo-baseline-detail-data
python scripts/run_pipeline.py
```

The full pipeline runs the following steps in order:

1. `download`
2. `inspect`
3. `validate-plans`
4. `transform`
5. `verify`
6. `schema`

The runner stops if any step fails, so schemas and `catalog.json` are only published after verification passes.

Besides reconciling source cells and units, `verify` rejects distinct cells on the same sheet with the same `category_path`, period, and unit. This includes two `Subtotal` rows even if their printed labels and values happen to agree.

After changing a translation, run `transform`, `verify`, and `schema` in that order. Commit the CSVs, their matching metadata, and the catalog together. 

### Single Steps

```bash
python scripts/run_pipeline.py --step download   # download workbooks → data/raw/
python scripts/run_pipeline.py --step inspect    # profile workbooks  → internal_review/docs/inspection_report.md
python scripts/run_pipeline.py --step validate-plans  # check parse plans → config/parse_plans/
python scripts/run_pipeline.py --step transform  # extract CSVs       → data/processed/
python scripts/run_pipeline.py --step verify     # validate outputs   → internal_review/docs/verification_report.md
python scripts/run_pipeline.py --step schema     # refresh schemas, metadata, and catalog
```

### Parse Plans

`config/parse_plans/*.yml` holds one plan per program. Besides header rows, year columns, and units, a sheet entry can carry curated fields: `period_overrides`, `unit_overrides`, `period_window`, `label_joins` (`[first_row, continuation_row]` for a wrapped label), `top_level_rows` (rows that start back at the top level, closing a heading the layout never closes by indentation), `subheading_rows` (heading rows printed at the same indent as the heading they belong to, such as USDA's `Sequestration` beneath each conservation program), `row_labels`, `table_notes`, and `missing_footnotes`. The verify step checks that rows at or below a `top_level_rows` entry carry no heading from above it.

Use `heading_parents: [[parent_row, child_row]]` when the printed headings
are clear but their indentation is misleading. For example, the February
2023 USDA appendix indents its final `Total` below Reconciliation Legislation;
it belongs to the all-programs heading and includes Commodity Credit Corporation
funding as well. Both row numbers refer to headings on the same worksheet.

On comparison sheets, `comparison_sections: [[heading_row, last_member_row]]`
gives the extent of a printed heading in column A; ranges can nest. Each
observation's path starts with its panel caption and column estimate (for
example, coverage vs. deficit effects, then projection vs. actual), followed
by any applicable row headings and the printed leaf. A row of
asterisks with a measure label records source markers, not numeric zeros.

Use `unnamed_groups: [[first_data_row, last_data_row]]` for distinct blocks
that have no printed caption. Their paths include `Source rows N-M` immediately
before the unchanged leaf; this is a worksheet locator, **not** a CBO program
name. For a repeated line in an otherwise flat table, `[N, N]` identifies
only that line as `Source row N`, without grouping its neighbors. For
example, June 2024 USDA Appendix B prints “Remaining Borrowing Authority”
on both rows 37 and 46. The January 2020 Foster Care table has three blocks with
separate maintenance payments and subtotals. Group locators are release-specific,
not identifiers for joining series across vintages.

For cross-vintage **Foster Care** comparisons, the [January 2020 crosswalk](config/crosswalks/foster_care_2020-01.csv) maps those three locators to the headings printed in March 2020: rows 4–12 to Foster Care, 13–16 to Adoption Assistance, and 17–21 to Guardianship. The ordered line items through each subtotal match the respective March block. Match on the January `source_file`, `source_sheet`, and inclusive `source_row` range, then use `comparison_program` alongside the leaf for analysis. This is a comparison aid, not a claim that the January source printed those headings; its CSV retains the original labels and row locators.

Every visible tab must have a parse-plan entry. For `include: false`, give
an `exclusion_reason`, for example `blank` or a description of a table of
contents. The verifier checks tabs against the workbook (not just the
included plans), rejects a `blank` tab that contains values, and lists the
visible exclusions in its report. Hidden template tabs are not data targets.

To add workbooks that a new download brings in, rerun `inspect` and then:

```bash
python scripts/generate_parse_plans.py --dry-run   # list the workbooks and sheets that would be added
python scripts/generate_parse_plans.py             # append them to config/parse_plans/
```

The script never rewrites an existing workbook or sheet entry, so curated fields are kept. It appends only workbooks and sheets the plans do not list yet, and each new entry's `notes` list the inspection's layout findings with the plan field each one may call for. A plan file with nothing new is left byte-for-byte unchanged.

### Direct Step Scripts

Individual modules under `etl/` can also be run directly:

```bash
python -m etl.download --help
python -m etl.inspect --help
python -m etl.transform --help
python -m etl.schema --help
python -m etl.validate --help
```

> **Download behavior:** The download step rechecks existing workbook URLs on every run because CBO occasionally republishes corrected data under the same filename. It uses HTTP validators when available and otherwise compares file hashes, so unchanged workbooks are not rewritten. Use `python -m etl.download --skip-existing` only when a faster inventory update is more important than detecting same-URL corrections.

---

## Acknowledgments
CBO's baseline detail translation code was developed by **Aaron Feinstein**.

CBO staff used generative artificial intelligence tools to help write or review the code and documentation in this repository. Staff reviewed all materials here and CBO is responsible for the final work. Results and analytic appropriateness were verified only for the analyses identified in this repository.


## Contact

Questions may be directed to CBO's Office of Communications at communications@cbo.gov. CBO will respond to inquiries as its workload permits.
