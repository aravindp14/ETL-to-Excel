# Excel Report Automation

Python automation for recurring Excel reports: load CSV exports into workbook templates, resize Excel tables, extend formulas, refresh PivotTables, apply report filters, and update summary views.

The project contains four reporting workflows implemented through five executable scripts. A sixth Python file provides shared configuration, file handling, logging, CSV loading, and Excel automation functions.

The public version uses neutral names and configurable workbook layouts. Input data and workbook templates are supplied locally; they are not included in this repository.

## Contents

- [What the project automates](#what-the-project-automates)
- [Repository files](#repository-files)
- [Requirements and setup](#requirements-and-setup)
- [Configuration and file paths](#configuration-and-file-paths)
- [Purchase-order report](#1-purchase-order-report)
- [Forecast loading](#2-forecast-step-1-load-the-workbook)
- [Forecast processing and refresh](#3-forecast-step-2-process-formulas-and-refresh)
- [Receipt spend report](#4-receipt-spend-report)
- [Material trend report](#5-material-trend-report)
- [Shared automation functions](#shared-automation-functions)
- [Preparing workbook templates](#preparing-workbook-templates)
- [Running the workflows](#running-the-workflows)
- [Logging, failures, and reruns](#logging-failures-and-reruns)
- [Troubleshooting](#troubleshooting)
- [Implementation boundaries](#implementation-boundaries)

## What the project automates

A recurring reporting task often starts with a fresh CSV export and an existing Excel workbook. Updating the workbook manually can involve several dependent steps: paste rows, remove obsolete records, adjust the table range, copy formulas, refresh summaries, and save the final report.

These scripts carry out those steps in a defined order. The workbook template supplies the report structure and business formulas; Python supplies the data and coordinates the update.

| Workflow | Starting point | Main result |
| --- | --- | --- |
| Purchase orders | CSV export and an order-report template | Updated table and PivotTables filtered to configured action values |
| Forecast | CSV export and a forecast template | Updated forecast table, numeric values, extended formulas, and a weekly summary rollover |
| Receipt spend | CSV export and a receipts template | Updated spend report with a top-N supplier PivotTable filter |
| Material trend | CSV export and a material-report template | Updated split-layout table and a dated trend column populated from summary ranges |

The scripts use two ways of working with Excel:

| Method | Used for | Why it is used |
| --- | --- | --- |
| pandas | Reading CSV exports into a DataFrame | Provides consistent row and column handling before workbook updates |
| openpyxl | Forecast table updates, numeric conversion, formula translation, and style copying | Edits XLSX files without opening the Excel application |
| Excel COM through pywin32 | Excel refresh, recalculation, PivotTable operations, XLSB editing, and summary updates | Controls desktop Excel for operations that depend on Excel itself |

## Repository files

| File | Responsibility |
| --- | --- |
| `purchase_order_report.py` | Runs the order-table update and action-filter workflow |
| `forecast_step1_load.py` | Loads forecast CSV rows into a working XLSX copy |
| `forecast_step2_refresh.py` | Converts forecast values, extends formulas, refreshes Excel, and updates weekly summary ranges |
| `receipt_spend_report.py` | Runs the receipt-table update and supplier-ranking workflow |
| `material_trend_report.py` | Loads a split column layout and adds a dated trend column |
| `automation_common.py` | Shared configuration, logging, copying, CSV loading, Excel lifecycle, table writing, and PivotTable helpers |
| `config.example.json` | Example settings for all four workflows |
| `requirements.txt` | Python dependencies |
| `.gitignore` | Excludes local settings, workbook files, CSV data, logs, and generated outputs |
| `README.md` | Project behavior, setup, configuration, and operating instructions |

The following directories are local runtime locations referenced by the example configuration. They may not exist immediately after cloning:

| Directory | Contents |
| --- | --- |
| `data/` | Input CSV exports |
| `templates/` | Workbook templates with sheets, tables, formulas, and report structures |
| `work/` | Intermediate workbook copies being processed |
| `output/` | Completed reports |
| `logs/` | Timestamped execution logs |

## Requirements and setup

Use Python 3.10 or newer. Windows with desktop Microsoft Excel is required for every workflow that uses Excel COM.

Forecast step 1 can run without Excel because it only uses pandas and openpyxl. The complete forecast workflow requires Excel during step 2.

| Dependency | Purpose |
| --- | --- |
| `pandas` | CSV reading and DataFrame handling |
| `openpyxl` | XLSX workbook editing |
| `pywin32` | Windows COM access to desktop Excel |

The dependency file installs pywin32 only on Windows. Dependency versions are not pinned in the current repository.

From the repository directory, run:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item config.example.json config.local.json
New-Item -ItemType Directory -Force -Path data, templates, work, output, logs
```

Using the virtual environment's Python executable directly avoids needing to activate the environment. The commands throughout this README use that form.

Populate `data/` and `templates/`, then edit `config.local.json` to match the files and workbook structures you created.

## Configuration and file paths

Each script selects one section from the JSON configuration:

| Script | Configuration section |
| --- | --- |
| `purchase_order_report.py` | `purchase_orders` |
| `forecast_step1_load.py` | `forecast` |
| `forecast_step2_refresh.py` | `forecast` |
| `receipt_spend_report.py` | `receipt_spend` |
| `material_trend_report.py` | `material_trend` |

By default, settings are read from `config.local.json` beside `automation_common.py`. To use another file:

```powershell
.\.venv\Scripts\python.exe purchase_order_report.py --config config.local.json
```

The path supplied to `--config` is resolved by the operating system from the current working directory when it is relative. Inside that JSON file, relative `csv`, `template`, `working`, and `output` values resolve from the directory containing `automation_common.py`, even when the configuration file is stored elsewhere.

### Common settings

| Setting | Meaning |
| --- | --- |
| `csv` | Input CSV file path |
| `template` | Source workbook copied before loading data |
| `working` | Workbook path used during processing |
| `output` | Destination for the completed workbook |
| `sheet` | Worksheet containing the import table |
| `table` | Excel table name, not a worksheet name or cell range |
| `data_start_row` | First data row; the table header is one row above it |
| `text_columns` | Header names whose values must remain text |

Keep the template, working, and output paths distinct. A successful copy to an existing working or output path overwrites that file.

For example:

```json
{
  "csv": "data/forecast.csv",
  "template": "templates/forecast.xlsx",
  "working": "work/forecast.xlsx",
  "output": "output/forecast.xlsx"
}
```

The example settings contain invented workbook names, ranges, and labels. They define an expected layout; the scripts do not create that layout automatically.

## 1. Purchase-order report

**Script:** `purchase_order_report.py`  
**Settings section:** `purchase_orders`

### Purpose

Update a purchase-order report from a CSV export and show only selected action categories in its PivotTables.

An example use is a review workbook where an analyst wants to see orders assigned to specific follow-up actions. The public configuration uses the neutral values `Review` and `Hold`.

### Processing sequence

1. Load the `purchase_orders` settings.
2. Read the CSV as strings and reject a file with no data rows.
3. Copy the source template to the working path.
4. Open that working copy in a separate, hidden Excel instance.
5. Write the CSV into the configured worksheet and table using `write_table()`.
6. Refresh workbook connections and perform a full Excel calculation.
7. Point every workbook PivotTable at the configured Excel table and refresh it.
8. Clear the action-field filters and enable multiple selections.
9. Make all action items visible, then hide items not listed in `filter_values`.
10. Save and close the working workbook.
11. Copy the saved workbook to the output path.

### Table and formula behavior

CSV fields are written in order, beginning in worksheet column A. Imported columns are cleared over the table's previous data rows before new values are written. This removes old imported values when the new CSV has fewer rows.

The Excel table is resized to contain the header row, current data rows, and configured formula columns. Each formula column must have a formula in the first data row. Excel's `FillDown()` extends that formula to the final data row.

### Report-specific settings

| Setting | Example | Meaning |
| --- | --- | --- |
| `sheet` | `Orders` | Worksheet containing the data table |
| `table` | `OrdersTable` | Table used for loading and PivotTable sources |
| `data_start_row` | `3` | Headers are in row 2; data begins in row 3 |
| `formula_columns` | `1` | One formula column follows the imported fields by default |
| `filter_field` | `Action` | PivotTable field whose items are selected |
| `filter_values` | `["Review", "Hold"]` | Action labels to keep visible |

Text-column names and action values are matched exactly, including capitalization. The action-filter code requires at least one configured value to exist in each PivotTable's field; it does not require every configured value to exist.

### Workbook expectations

Every PivotTable in the workbook is processed. All must be compatible with the configured source table and expose the configured action field. The field must support the multiple-item filtering operations used by the script.

If no configured action exists, the script raises an error instead of saving a report with an unintended selection.

### Run

```powershell
.\.venv\Scripts\python.exe purchase_order_report.py
```

With the example paths, the completed report is `output/purchase_orders.xlsx`.

## 2. Forecast step 1: load the workbook

**Script:** `forecast_step1_load.py`  
**Settings section:** `forecast`

### Purpose

Prepare the forecast working workbook by loading fresh CSV records, updating the Excel table boundary, and removing stale rows. This step edits the XLSX file without launching Excel.

The forecast workflow is split into two scripts so that file preparation finishes before Excel is opened for refresh and summary operations.

### Processing sequence

1. Load the forecast settings and read the CSV as strings.
2. Copy the forecast template to the working location.
3. Open the working XLSX workbook using openpyxl.
4. Locate the configured worksheet and Excel table.
5. Read the table boundary to determine its first column, header row, final column, and old final row.
6. Confirm the header row agrees with `data_start_row`.
7. Confirm the imported fields fit within the table width.
8. Compare the CSV headers with the corresponding leading table headers, in order.
9. Write CSV values below the header as string cells.
10. Clear cells in obsolete rows across the full table width when the new data is shorter.
11. Resize the table and its AutoFilter range, if present.
12. Save and close the working workbook.

### Why values are loaded as strings

A value such as `00123` may be an item identifier. Converting it to a number would discard the leading zeros. Step 1 therefore loads all imported values as text. Step 2 converts eligible non-text columns to numbers after the workbook has been populated.

Blank CSV fields remain empty strings during CSV reading rather than being automatically interpreted as missing-number values.

### Header and table checks

For the example settings:

- The worksheet is `Forecast`.
- The Excel table is `ForecastTable`.
- The header row is row 2.
- The first data row is row 3.

The CSV header names and ordering must match the imported portion of the table exactly. The table can include additional formula columns after the imported fields.

Unlike the COM table-writing helper, this script uses the table's actual first column. The forecast table does not have to start in column A.

### Resizing example

If a template table occupies `A2:F100` and the new CSV has 20 data rows, the updated table becomes `A2:F22`: one header row at row 2 followed by 20 data rows. Old cells from rows 23 through 100 are cleared across columns A through F.

Formulas within the remaining rows are not propagated by this step. Formula extension belongs to step 2.

### Output

This script saves only the working workbook, such as `work/forecast.xlsx`. It does not refresh Excel, recalculate formulas, update the weekly summary, or copy the file to the final output path.

### Run

```powershell
.\.venv\Scripts\python.exe forecast_step1_load.py
```

Run step 2 after this completes successfully.

## 3. Forecast step 2: process formulas and refresh

**Script:** `forecast_step2_refresh.py`  
**Settings section:** `forecast`

### Purpose

Complete the workbook prepared by step 1: convert numeric-looking values, extend formulas and styles, refresh and calculate the workbook in Excel, and roll the weekly summary forward.

The script contains three main functions: `parse_number()`, `prepare()`, and `main()`.

### A. Convert eligible values with `parse_number()`

The conversion function accepts numbers represented as strings. It removes commas and dollar signs, supports accounting-style parentheses for negative numbers, and parses the result using `Decimal`.

| Input string | Result |
| --- | --- |
| `"120"` | Integer `120` |
| `"12.5"` | Float `12.5` |
| `"1,250"` | Integer `1250` |
| `"$1,250.50"` | Float `1250.5` |
| `"(150)"` | Integer `-150` |
| `"($1,250.50)"` | Float `-1250.5` |
| `"Example Supplier"` | Original string |
| `"=C3*D3"` | Original formula text |
| `"NaN"` | Original string |

Existing non-string values, empty strings, formula strings beginning with `=`, unparseable text, and non-finite Decimal values are returned unchanged. Dates, percentage strings, and other currency symbols do not have dedicated conversion rules.

`Decimal` is used for parsing; the workbook receives Python integers or floats rather than Decimal objects.

### B. Prepare table values and formulas with `prepare()`

1. Open the existing working workbook with openpyxl.
2. Locate the worksheet, table boundary, and header names.
3. Normalize configured text-column names and workbook headers by trimming surrounding spaces and converting to uppercase.
4. Skip numeric conversion for those text columns.
5. Apply `parse_number()` to cells in all other table columns.
6. Confirm the configured formula column range lies inside the table.
7. Search the first 26 table data rows, or all available rows if fewer, for a formula seed in each configured formula column.
8. Use the first formula found in each column as the seed.
9. Translate that formula into every subsequent row through the table's final row.
10. Copy the seed cell's style to those target cells.
11. Save and close the workbook.

Formula propagation starts below the selected seed. Rows before a seed found farther down the table are not backfilled. Place seeds in the first data row for a complete column.

For example, a seed formula `=C3*D3` in `E3` becomes `=C4*D4` in `E4`. Translation adjusts relative references while retaining absolute references according to the formula translator's behavior.

The example configuration uses `formula_start: "E"` and `formula_end: "F"`. Both columns must contain a suitable seed formula.

### C. Refresh Excel and roll the weekly summary

After `prepare()` saves its changes, `main()` opens the workbook through Excel COM and:

1. Calls the shared refresh and calculation helper.
2. Opens the configured summary worksheet.
3. Copies the current-week range into the previous-week range using Excel's range `Copy()` method.
4. Reads the horizontal weekly source range.
5. Confirms that the source is one row and its width equals the destination's height.
6. Writes the source values vertically into the current-week range.
7. Saves and closes the workbook.
8. Copies the completed workbook to the output path.

The current-to-previous operation copies cells using Excel behavior, including formulas and formatting. The subsequent source-to-current operation assigns values.

### Weekly summary example

| Setting | Example | Operation |
| --- | --- | --- |
| `summary_sheet` | `Weekly Summary` | Worksheet containing source and history ranges |
| `weekly_source` | `B2:D2` | Horizontal row of three values after refresh |
| `previous_week` | `E6:E8` | Receives the previous contents of the current-week range |
| `current_week` | `F6:F8` | Receives the three source values vertically |

The mapping is `B2` to `F6`, `C2` to `F7`, and `D2` to `F8`. Configure the current and previous ranges as equally sized, single-column ranges.

### Output and sequencing

The output is `output/forecast.xlsx` with the example paths. Step 2 does not copy the template first; it expects the working workbook from step 1.

```powershell
.\.venv\Scripts\python.exe forecast_step1_load.py
if ($LASTEXITCODE -eq 0) {
    .\.venv\Scripts\python.exe forecast_step2_refresh.py
}
```

Use the same configuration file for both steps. An old working workbook may still exist after a failed step 1, so do not proceed solely because the file is present.

## 4. Receipt spend report

**Script:** `receipt_spend_report.py`  
**Settings section:** `receipt_spend`

### Purpose

Update receipt or spend records in an Excel template and apply a top-N supplier filter to the workbook's PivotTables.

The report's aggregations are defined in its PivotTables. Python updates their source table and applies the ranking filter; it does not calculate supplier totals in pandas.

### Processing sequence

1. Load the receipt-spend settings and read the CSV.
2. Copy the source template to the working path.
3. Open the working workbook in a separate Excel instance.
4. Clear and populate imported columns while preserving configured text identifiers.
5. Resize the table and fill configured formula columns.
6. Refresh workbook connections and recalculate.
7. Repoint and refresh every workbook PivotTable using the configured table.
8. Clear filters on the configured supplier field.
9. Add an Excel top-items value filter using the configured data field and `top_n`.
10. Refresh each filtered PivotTable.
11. Save, close, and copy the workbook to the output path.

### Report-specific settings

| Setting | Example | Meaning |
| --- | --- | --- |
| `sheet` | `Receipts` | Import worksheet |
| `table` | `ReceiptsTable` | Source table |
| `data_start_row` | `2` | Headers in row 1, data from row 2 |
| `formula_columns` | `1` | One formula column after the CSV fields |
| `supplier_field` | `Supplier` | PivotTable field whose items are ranked |
| `value_field` | `Sum of Amount` | Exact PivotTable data-field caption used for ranking |
| `top_n` | `10` | Number passed to Excel's top-items filter |

The `value_field` setting refers to the displayed PivotTable aggregation caption, not simply the raw CSV column name. If the workbook displays `Total Spend`, configure that exact caption instead of `Sum of Amount`.

All PivotTables must support the configured supplier field and data field. Excel determines the filter's treatment of ties and its interaction with other PivotTable settings.

### Run

```powershell
.\.venv\Scripts\python.exe receipt_spend_report.py
```

With the example settings, the final workbook is `output/receipt_spend.xlsx`.

## 5. Material trend report

**Script:** `material_trend_report.py`  
**Settings section:** `material_trend`

### Purpose

Populate a workbook whose imported fields are separated by formula columns, then append summary values to a new date-labelled trend column.

The example uses an XLSB workbook, which is opened and edited by desktop Excel through COM.

### Why a split layout is needed

Some existing templates place calculated columns between imported fields. Writing a CSV as one continuous block would overwrite those formulas.

The material workflow therefore writes the first group of CSV columns contiguously and sends the final CSV column to a separate target column.

### Example column mapping

The supplied configuration defines:

```json
{
  "primary_columns": 4,
  "extra_target_column": 7,
  "table_width": 7,
  "formula_start_column": 5,
  "formula_columns": 2
}
```

| Worksheet column | Content |
| --- | --- |
| A | CSV field 1 |
| B | CSV field 2 |
| C | CSV field 3 |
| D | CSV field 4 |
| E | Formula column 1 |
| F | Formula column 2 |
| G | CSV field 5 |

The CSV must have exactly `primary_columns + 1` columns: five fields in this example. The table width must cover the final imported column, and the formula range must avoid imported columns.

### Processing sequence

1. Load the settings and read the CSV.
2. Copy the material template to the working location.
3. Open the working workbook in Excel.
4. Load the data using the split mapping.
5. Resize the table and fill the formula gap from the first data row.
6. Refresh and calculate the workbook.
7. Repoint and refresh all PivotTables to the material table.
8. Open the summary and trend worksheets.
9. Find the last populated column in row 1 of the trend sheet.
10. Select the next column and copy formatting from the preceding column.
11. Write the machine's current local date as an ISO label, such as `2026-11-29`.
12. Copy each configured summary block into its assigned rows in the new trend column.
13. Save, close, and copy the completed workbook to the output path.

### Trend block settings

Each entry in `trend_blocks` defines a source range on the summary worksheet and a starting row on the trend worksheet.

| Example source | Target start row | Result in the new trend column |
| --- | --- | --- |
| `B4:B6` | `2` | Three values written to rows 2 through 4 |
| `C4:C6` | `8` | Three values written to rows 8 through 10 |

The target end row is calculated from the source row count. Use single-column source ranges and non-overlapping target blocks.

Formatting is copied for the entire new column. The code then assigns values from the summary; it does not copy summary formulas into the trend column.

### History behavior

Each execution starts by copying `template` to `working`. The trend column is appended to the history in that copied template. The previous output workbook is not read automatically.

To retain successive snapshots, maintain a template containing the desired history or deliberately use a retained prior report as the source for a later run. Merely rerunning with the same unchanged template does not build an accumulating history across output files.

The script does not check whether today's date already exists. If the selected source template already contains a column for today, a further column with the same date can be appended.

### Run

```powershell
.\.venv\Scripts\python.exe material_trend_report.py
```

The example output is `output/materials.xlsb`.

## Shared automation functions

**Module:** `automation_common.py`

This module is imported by the executable scripts. It has no standalone reporting entry point.

### `settings(project)`

Reads the command-line `--config` option, selects a JSON section, resolves file paths, creates `logs/`, and configures console and file logging.

The configuration is accessed directly. Missing section names or required keys raise errors; there is no separate configuration-schema validation layer.

### `copy_file(source, destination)`

Creates the destination's parent directory and copies the source with `shutil.copy2()`. Existing destination files are overwritten if the operating system permits it.

This is used both to prepare a working copy and to publish a completed workbook. It does not implement retry, cloud-sync waiting, atomic replacement, or backup versioning.

### `read_csv(cfg)`

Calls pandas with `dtype=str` and `keep_default_na=False`. It preserves string representations for identifiers and keeps blank fields as empty strings. A DataFrame containing no data rows raises `ValueError`.

The helper logs the row and column counts. It does not log the full dataset.

### `excel_workbook(path)`

A context manager that initializes COM, starts a separate Excel instance using `DispatchEx`, hides its window, disables display alerts, and opens the working workbook with link updates disabled for the open operation.

It rejects a workbook opened read-only. On exit, it attempts to close the workbook, quit its Excel instance, and release the thread's COM initialization.

The context manager closes with `SaveChanges=False`. Workflow scripts must call `workbook.Save()` explicitly after their processing succeeds. This avoids saving uncommitted in-memory changes simply because the context exits.

It does not terminate other Excel processes or close unrelated user workbooks.

### `refresh(excel, workbook)`

Calls the following methods in order:

```python
workbook.RefreshAll()
excel.CalculateUntilAsyncQueriesDone()
excel.CalculateFull()
```

The workbook defines its own connections and calculations. The helper requests refresh, waits through Excel's async-query method, and requests full calculation. It does not inspect every connection's status or impose a timeout.

### `pivots(workbook)`

Iterates through all worksheets and yields every PivotTable. There is no PivotTable-name allowlist.

### `update_pivots(workbook, table_name)`

For each PivotTable, creates a workbook-range PivotCache using the configured table, assigns it, enables formatting preservation, and refreshes the table.

This assumes all workbook PivotTables should use that table. Workbooks containing unrelated PivotTables or incompatible external/Data Model pivots require a different targeting approach.

### `write_table(ws, frame, cfg, split=False)`

Handles the shared COM data-writing sequence:

1. Compute the first and last data rows.
2. Read the existing table's last row.
3. Build either a contiguous column mapping or the material workflow's split mapping.
4. Clear the previous imported cells in each mapped column.
5. Set configured text-column target ranges to Excel text format.
6. Convert numeric-looking values in other columns when possible.
7. Write each imported column to Excel as a range assignment.
8. Resize the table to the configured width and current row count.
9. Require formula seeds in the first data row and fill their ranges down.

COM numeric conversion removes commas and dollar signs and writes finite parsed values as floats. It does not use the forecast parser's accounting-parentheses logic. An unparseable value is left as text.

`text_columns` matching in this helper is exact and case-sensitive. In forecast step 2, text-header matching is normalized instead.

The helper preserves formula columns while clearing imported columns. If a new report is shorter, formulas below the resized table can remain in worksheet cells outside the table; those cells are not explicitly cleared by this COM helper.

### COM table-layout options

| Setting | Default or requirement | Meaning |
| --- | --- | --- |
| `formula_columns` | `0` when omitted | Number of formula columns to fill |
| `formula_start_column` | First column after the CSV fields | One-based worksheet column index of the first formula |
| `table_width` | CSV column count plus formula count | Final table width, beginning at column A |
| `primary_columns` | Required when split mode is used | Count of CSV fields written contiguously from column A |
| `extra_target_column` | Required when split mode is used | One-based worksheet column for the final CSV field |

## Preparing workbook templates

### Common structure

Create the configured worksheet and a real Excel table with the configured table name. A formatted range alone is not an Excel table. Set its header row to `data_start_row - 1`.

For COM loading, place imported fields from column A in CSV order, except for the material workflow's split mapping. For forecast loading, place them from the actual table start column.

Keep formula columns separate from imported fields and include those formula columns within the table width. Put usable formula seeds in the first data row. Formula rules belong in the template; these scripts do not generate report-specific business calculations from scratch.

### Template checklist by workflow

| Workflow | Required report structures |
| --- | --- |
| Purchase orders | Import table, formula seeds, and compatible PivotTables containing the configured action field |
| Forecast | XLSX import table, formula seeds, and a summary worksheet with the configured horizontal and vertical ranges |
| Receipt spend | Import table, formula seeds, and compatible supplier PivotTables with the configured aggregation caption |
| Material trend | Split-layout import table, formula seeds, summary ranges, and a trend worksheet with an existing header/format column |

Before using a template, confirm that its formulas, PivotTables, and summary references work when operated manually in Excel. These scripts update an existing report design; they do not construct PivotTables, worksheets, or summary models.

## Running the workflows

Run commands from the repository directory after preparing configuration, CSV files, and templates.

| Task | Command |
| --- | --- |
| Purchase-order report | `.\.venv\Scripts\python.exe purchase_order_report.py` |
| Forecast load | `.\.venv\Scripts\python.exe forecast_step1_load.py` |
| Forecast refresh | `.\.venv\Scripts\python.exe forecast_step2_refresh.py` |
| Receipt spend report | `.\.venv\Scripts\python.exe receipt_spend_report.py` |
| Material trend report | `.\.venv\Scripts\python.exe material_trend_report.py` |

The order, receipt, and material workflows are independent. The forecast scripts are dependent: step 1 must succeed before step 2 uses its working file.

All scripts run immediately when invoked. The project contains no scheduler, folder watcher, or automatic CSV download step.

## Logging, failures, and reruns

### Logging

Each script configures console logging and a timestamped file under `logs/`. The filename includes the configuration section, for example:

```text
purchase_orders_20261129_090000.log
forecast_20261129_090100.log
```

The shared helpers record CSV dimensions and, for COM loading, completion of the table/formula update. Logging is lightweight: the scripts do not log a checkpoint for every processing step or write explicit success/failure records for every operation.

Unhandled exceptions are normally visible in the terminal. They are not explicitly captured with `logging.exception()` in the current implementation, so the log file alone may not contain the full traceback. Both forecast scripts use the same project label; their log filenames can coincide if started in the same second.

### Save and failure behavior

The scripts publish to `output` only after completing their preceding processing and save steps. This does not make the overall workflow transactional.

Forecast step 1 saves its working file, and step 2's `prepare()` saves its changes before Excel refresh begins. If a later operation fails, the working file can contain partial progress. A previous successful output can also remain after a failed run, so an existing output file is not proof that the latest execution succeeded.

Output copying can itself fail or be interrupted. There is no automatic rollback, backup, or atomic file swap.

### Rerun behavior

| Workflow | Starting state on another execution |
| --- | --- |
| Purchase orders | Working copy is recreated from the template |
| Receipt spend | Working copy is recreated from the template |
| Material trend | Working copy and its existing trend history are recreated from the template |
| Forecast step 1 | Working copy is recreated from the template |
| Forecast step 2 | Existing working copy is modified again |

Rerunning forecast step 2 repeats the current-to-previous weekly copy. Rerunning the full forecast workflow resets the starting summary to the template's state. Neither mode automatically identifies a reporting week or retrieves the prior output.

Close the working workbook before running. Do not run multiple processes against the same working or output path at the same time. File-lock retries and concurrent-run coordination are not implemented.

## Troubleshooting

| Symptom | Likely cause | What to check |
| --- | --- | --- |
| `config.local.json` cannot be found | Local settings have not been created | Copy the example configuration or provide `--config` |
| JSON decode error | Invalid JSON syntax | Check quotation marks, commas, and Windows path escaping; forward slashes work in example paths |
| Missing configuration key | Selected section lacks a required setting | Compare that section with `config.example.json` and the workflow documentation |
| Input or template file not found | Incorrect path or missing local files | Remember that data paths inside JSON resolve from the shared module's directory |
| Empty input error | CSV contains no data rows | Supply a non-empty export |
| Worksheet or table not found | Configured names differ from workbook names | Check the worksheet tab and Excel table name separately |
| CSV headers do not match | Forecast headers differ in spelling or order | Align the leading table headers with the CSV exactly |
| Leading zeros disappear | Identifier column was not protected as text | Add its header to `text_columns`; COM matching is case-sensitive |
| Formula seed error | A configured formula column has no usable seed | Put formulas in the first data row and confirm the column settings |
| Formula-range error | Forecast formula columns lie outside the table | Correct the table boundary or `formula_start`/`formula_end` |
| Split-layout width error | Material CSV has an unexpected number of fields | Match `primary_columns + 1` and ensure the target column fits the table |
| Pivot field or data-field error | Field name, caption, layout, or source is incompatible | Check every PivotTable, including those on other worksheets |
| No configured action exists | Action labels do not occur in a purchase-order PivotTable | Check `filter_field`, exact item names, and `filter_values` |
| Weekly range-size error | Source is not a single row of the expected width | Match the source width to the current-week vertical range's height |
| Permission error or read-only workbook | Workbook is open, locked, or not writable | Close Excel/preview windows and verify access to working and output files |
| COM import or Excel startup failure | pywin32 or desktop Excel is unavailable | Use the intended Windows Python environment with desktop Excel installed |
| Report refresh appears incomplete | A connection has provider-specific background behavior | Inspect connections and refresh completion in the actual workbook |
| Trend history does not accumulate | Each run starts from the same template | Retain the desired history in the selected source workbook |

## Implementation boundaries

- **Local file workflow:** Input CSV files must already exist. No API extraction, email delivery, database loading, or cloud-sync orchestration is implemented.
- **Template-dependent:** The repository supplies Python code and example configuration, not ready-to-run workbook templates or input datasets.
- **Source anonymization:** The public version uses neutral identifiers and configurable settings. It is an adaptation of reporting workflows, so its example layout must be configured for the workbook being used.
- **Forecast file format:** The forecast path is designed for XLSX. Its openpyxl calls do not enable macro preservation and do not support XLSB. Unsupported workbook features may not survive an openpyxl save unchanged.
- **Excel calculations:** openpyxl writes formulas without calculating their results. Excel performs refresh and calculation later in forecast step 2.
- **All-pivot targeting:** COM workflows repoint all workbook PivotTables to one configured table. They do not selectively preserve unrelated pivot sources.
- **Refresh scope:** Disabling link updates when opening a workbook does not disable connections later invoked by `RefreshAll()`. Connection behavior and credentials remain workbook-specific.
- **Formula assumptions:** Formula translation and fill-down assume the template's formulas can be extended over the intended rows. Complex workbook-specific formulas need compatible templates.
- **Data checks:** Empty files and selected structural mismatches are checked. Comprehensive business-rule validation, duplicate detection, date parsing, and schema validation across all workflows are not implemented.
- **CSV alignment:** COM loading uses positional column mapping rather than validating each CSV header against the worksheet. Forecast step 1 performs an exact header-order check.
- **Numeric precision:** Numeric cells are ultimately written as Python integers or floats. Long identifiers should remain in configured text columns; this is not an arbitrary-precision financial calculation engine.
- **Formatting inheritance:** COM numeric writes inherit existing template formatting. The helper sets text format for protected fields but does not standardize all numeric formats.
- **History management:** Weekly rollover and trend updates operate on workbook state supplied to the current run. There is no persistent history store or duplicate-date prevention.
- **Source control:** `.gitignore` excludes common local data, workbook, settings, and output files. Files already tracked by Git remain tracked until removed from the index. Keep public examples synthetic and inspect staged content before publishing.
