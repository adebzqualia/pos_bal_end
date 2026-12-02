# Positive Balance reporting

Two steps: **country Excel files → one JSON history → an editable Excel report**.
The report keeps the detailed layout, country pages, CORE/NON CORE summaries,
native Excel charts and yellow editable input cells from the manual template.

## Start here

Requires Python 3.10 or later and Microsoft Excel to calculate/display the final
workbook. No Excel installation is needed for extraction or file generation.

```console
python -m pip install -r requirements.txt
python run_reporting.py
```

Enter the year, then Q1, Q2, Q3 or Q4. Or run directly:

```console
python run_reporting.py --year 2026 --quarter Q3
```

Put files in this structure before running:

```text
inputs/
  Q2_2026/
    Taux.xlsx
    ITALY.xlsx
    RCS.xlsx
    ROMANIA.xlsx
    BRAZIL.xlsb
    Base/
      AUSTRIA.xlsx
      BELGIUM.xlsx
      FRANCE.xlsx
      GERMANY.xlsx
      NORDICS.xlsx
      PORTUGAL.xlsx
      SPAIN.xlsx
      UK.xlsx
  Q3_2026/
    ...same structure...
```

Base files may contain **only Base**. Calculation rules are stored separately;
the program does not require the deleted KPI formulas to be present each quarter.
Other countries keep their existing KPI sheets; Brazil keeps its supplied XLSB layout.
File aliases, routes, currency and rule profiles are in `config/extraction.json`.
The folder may contain XLSX, XLSM and Brazil XLSB files; temporary `~$` files are ignored.

Results are in `reports/Positive_Balance_2026Q3.xlsx`. Existing reports are kept:
another run creates `_2`, `_3`, etc. Open the file in Excel and allow automatic
calculation. Fill or amend yellow cells, check the `Checks` sheet, then copy the
country tables/charts into your presentation. Formula cells are locked to avoid
accidental edits; this is convenience protection, not security.

The supplied `data/history.json` already contains the earlier Q1/Q2/Q3 2026
reporting history. With no input files, the command generates from that history.
To explicitly regenerate without importing any files:

```console
python generate_report.py --year 2026 --quarter Q3
```

## Important limits of the supplied examples

- The example Base files were deliberately shortened. Their extracted totals
  are suitable for structure tests, **not** replacement production figures.
  They are not bundled as production inputs and were not imported into the
  supplied historical store.
- The supplied sample `Taux.xlsx` is dated **October 2026**. It is rejected for
  Q2 and Q3; use the actual June/September closing rates. The structure test
  used explicit rates from the previous Q2 history, with that choice recorded.
- UK and Portugal have no supplied Base rule profiles. Obtain their full
  reference workbook once, freeze and validate its rules using the instructions
  below. Base-only UK/Portugal files fail explicitly until configured.
- Austria's original KPI_3 is manually populated, not derived from Base.
  Base-only extraction can calculate KPI_1/KPI_2, but requires explicit manual
  KPI_3 values for a complete distribution. Missing values stay missing.
- Earlier history lacks some Q1 original FX and Nordic CST values. UK and
  South Africa's historical amount-band thresholds are ambiguous. Those data
  are retained in JSON but are not invented or relabelled for the local-currency
  supplement. Use the editable inputs when confirmed figures become available.

## Step 1 — extract and keep the history

```console
python extract_data.py --year 2026 --quarter Q3
```

1. Select the country and its configured Base calculation profile or KPI reader.
2. Read the workbook without changing it. Base calculations run in Python;
   saved Excel formula results are not used to calculate Base-derived KPIs.
3. Keep the complete extracted KPI sections, additional reported tables,
   quality issues and source-cell mappings in `raw_reports`.
4. Map common reporting concepts into standard country records: stock, six
   monthly flows, distributions, currency, CST and Brazil movements.
5. Add/update the quarter in `data/history.json`. Before a change, save an
   immutable copy of the previous history under `data/versions/`.

Example: a France Q3 file updates France in `snapshots.2026Q3.countries.FR`.
Q2 remains unchanged. An absent country can be retained from an existing **Q3**
snapshot, with a warning; Q2 figures are never silently presented as Q3 figures.
An imported country replaces its whole earlier country record, so missing new
fields cannot silently inherit stale values. Reimporting an identical snapshot
does not create another history revision.

This JSON is a reporting history, not a copy of the customer-level Base database.
All extracted reporting data remains available even when it is not shown on a
slide. Extra historical periods inside a source workbook are preserved in raw
data; they are not automatically promoted into separate verified snapshots.

File-level extraction errors stop the normal run before the history changes.
`--allow-partial` explicitly permits saving successful files. A calculation can
also be partial because an independent manual input is missing: examine the
recorded issues and workbook checks before presenting it.

## Step 2 — fill the editable template

```console
python generate_report.py --year 2026 --quarter Q3
```

The mapper selects Q3 and Q2 snapshots, fills the yellow input cells, and leaves
the Excel formulas and charts intact. It writes the exact JSON-to-cell mapping
to `work/2026Q3/report_mapping.json` for checking. `extraction.json` and
`snapshot.json` in that folder document the first step.

The main input sheets are `Taux`, `Stock`, `Flux`, `Repartition stock`,
`Other inputs` and `Comments`. `Historical indicators` appears only when a
previous report supplies an aggregate indicator without its underlying monthly
components. Complete monthly input takes precedence over that fallback.

Manual Excel edits immediately update linked formulas and charts in Excel.
**They do not write back to JSON.** A regenerated report uses the JSON and
source inputs again. To persist a correction, correct the source workbook or
explicit quarter configuration, rerun extraction, then regenerate. Retain your
manually amended Excel as a separate deliverable if you choose not to reimport.

## Calculation rules

| Item | Rule |
|---|---|
| Currency | Rates are local currency units for EUR 1. EUR amount = local amount / rate. |
| Q3/Q2 comparison | Both periods use the Q3 rate, including Q2 stock and flows. |
| Total stock | Pending + balances retained after processing; the retained category follows the country rule. |
| Belgium | Retained category is public-authority refunds, explaining the Q2 add-back. |
| Other standard countries | Retained category is customer not reachable; refunded/false-positive amounts are not added indiscriminately. |
| Nordics | CST is separate from pending stock. Aggregate Nordics is not added again to DK/NO/SE. |
| KPI_3 | Independent stock distribution. Its reported total and detail sums are retained separately and checked. |
| Average monthly new flow | Sum of all six incoming monthly amounts / 6, including genuine zero months. An absent month is not a zero. |
| Average balance | Sum of incoming amount / sum of incoming contracts. |
| Efficiency | Processed / incoming; amount and contract-count ratios are separate. M5 comparison uses the oldest cohort in each snapshot's six-month window. |
| Germany + Austria | Amounts/counts are combined once; ratios are calculated from combined numerators and denominators. |
| Brazil | Stock and monthly IN/OUT are read from its distinct layout; IN orange, OUT green. No invented efficiency. |
| Missing data | Empty input means unavailable; numeric 0 means confirmed zero. Presentation zero displays must be read with Checks. |

Months run oldest to newest, including year boundaries. Efficiency chart axes
end at 100%; CORE stock charts use a common scale. Amount totals tolerate a
one-unit rounding difference; contract counts must reconcile exactly.

## Configuration

- `config/extraction.json`: aliases, routes, Base profiles, calculation mode and
  Brazil source coordinates.
- `report/config.json`: country order/groups, currencies, band labels and
  presentation options. This is the established report layout, not a generic
  arbitrary-country designer.
- `inputs/Q3_2026/config.json`: optional quarter-specific overrides.
- `positive_balance_kpi/data/profiles/`: saved standard-country formula rules.
  `data/nordics_rules.json` holds the distinct Nordic rules.

Minimal quarter override for a nonstandard filename:

```json
{
  "files": {
    "Base/my_country_file.xlsx": {"country_id": "FR", "profile": "france"}
  }
}
```

For explicit exchange rates, add `"fx": {"EUR": 1, "GBP": 0.85}` using your
actual closing rates for every required currency. Explicit rates take precedence
over the workbook and are recorded as such. Otherwise the program reads the
current closing month's `TC` column from `Taux.xlsx`, never `TM`. An incorrect
dated file cannot be relabelled as another month. An undated table requires an
explicit `fx_options.date_override` in quarter configuration.

Use `manual_inputs` within a file override for independent original cells,
for example `"manual_inputs": {"KPI_3!C6": 10, "KPI_3!D6": 500}`.
These are source cell coordinates; review the original country's template and
provide its full required breakdown and totals. They are not report-cell
coordinates. Use numbers, 0 for confirmed zero, and null for unavailable data.

### Add UK/Portugal Base rules once

```console
python freeze_profile.py full_reference_UK.xlsx --output config/profiles/uk.json
```

Review the generated supported formulas against the full reference. Configure
the UK entry's `profile` in `config/extraction.json` as `profiles/uk.json`.
Repeat for Portugal. Global profile paths are relative to the global config;
a file-level profile path in quarter configuration is relative to that quarter
folder. Unsupported formulas/dependencies fail explicitly. Freezing a file is
not a substitute for validating its business definitions.

### Base calculation mode

The default `defaults.calculation_mode` is `dynamic_all_rows`. Nordic calculations
include all Base rows beyond the original row 16638 limit. Stock calendars use
the selected year; later KPI_3 vintages are appended without renaming historical
years. `derive_eur_from_local: true` lets Nordic Base files omit the EUR amount
column or contain EUR formulas whose Parameters sheet has been removed: missing
or formula EUR values are calculated from numeric local amounts and explicit
quarter FX. Existing numeric EUR values remain source values.

`source_compatible` retains the supplied formulas' fixed ranges/calendar for
2026 reproduction. Both modes retain the supplied country status predicates,
amount-band boundaries and known source formula quirks. These findings are
listed in extraction issues; for example, some source formulas use a February
28 cutoff or inconsistent year-end boundaries. They are not silently redefined
as new business rules. Use a Base snapshot for the requested quarter: a current
Base file cannot recreate historical customer statuses merely by changing dates.

Nordic CST is an independent manual input. For example, a file override can
contain `"cst": {"DK": 0, "NO": 0, "SE": 0}` **only when those amounts are
confirmed zero**; otherwise provide confirmed local amounts or leave them absent.

## Structure tests and safe sample runs

```console
python -m unittest discover -s tests -v
python run_reporting.py --input path/to/Q2_2026 --sample --allow-partial
```

Mark a shortened-data quarter config with `"sample_data": true`. It then
requires `--sample`, writes `work/<quarter>/sample_history.json` and a
`SAMPLE_...xlsx`, and leaves the main history untouched. Sample mode uses only
the extracted sample quarter, so prior-quarter comparisons remain empty.

The tests cover Base-only workbooks, FX date/direction, normalization,
missing-versus-zero, source totals, country duplication, repeated partial
imports, backups, history locks, and the editable report formulas/chart setup.
The supplied shortened country files were additionally tested outside the ZIP.

## Project map

```text
run_reporting.py       interactive/command-line orchestration
extract_data.py         first step only
generate_report.py      second step only
freeze_profile.py      save rules from a full new Base template
migrate_history.py     one-time earlier-history migration (already done)
pipeline/extract.py     route files and apply Base/KPI adapters
pipeline/normalize.py   common reporting schema
pipeline/history.py     versioning and atomic history updates
pipeline/report.py      history-to-template input mapping
pipeline/fx.py          closing-rate parsing and validation
pipeline/brazil.py      Brazil XLSB adapter
positive_balance_kpi/   supplied extractor, with explicit Base adaptations
report/                editable Excel template and charts
tests/                 automated checks
data/history.json      initialized reporting history
inputs/                your future quarterly source workbooks
reports/               generated Excel reports
work/                  extraction/mapping diagnostics, created on demand
```

The standard run changes only this project's history, diagnostics and generated
outputs. Your source workbooks and earlier projects remain unchanged.
