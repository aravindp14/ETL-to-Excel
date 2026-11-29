# Excel Report Automation

Five anonymized Python scripts adapted from Excel reporting workflows. They demonstrate CSV loading, Excel table resizing, formula propagation, PivotTable refresh, and summary updates.

## Scripts

| Script | Purpose |
| --- | --- |
| `purchase_order_report.py` | Load orders, extend formulas, refresh pivots and select configured actions |
| `forecast_step1_load.py` | Copy an XLSX template, load CSV rows, resize the table and clear stale rows using openpyxl |
| `forecast_step2_refresh.py` | Convert numeric values, translate formulas and styles, refresh Excel and roll weekly summary values |
| `receipt_spend_report.py` | Preserve text identifiers and apply a top-N supplier filter |
| `material_trend_report.py` | Populate a split column layout and append summary blocks to a dated trend column |

Common file, logging and Excel COM operations are in `automation_common.py`.

## Setup and use

Use Python 3.10 or newer. COM workflows require Windows, desktop Microsoft Excel, and pywin32. Forecast step 1 uses pandas and openpyxl without launching Excel.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
Copy-Item config.example.json config.local.json
```

Edit `config.local.json` to match your own synthetic CSV files and workbook templates. Relative paths resolve from the project folder. The example configuration contains invented names, ranges, filter values and layouts; it does not describe a real company workbook.

Run an individual workflow, for example:

```powershell
python purchase_order_report.py
python receipt_spend_report.py
python material_trend_report.py
```

Run the forecast workflow in order, as separate processes:

```powershell
python forecast_step1_load.py
python forecast_step2_refresh.py
```

Use `--config path/to/config.json` to choose a different configuration.

## Workbook contracts

Provide templates containing the configured sheet and Excel table. Imported CSV columns must match the template's imported columns in order. Forecast step 1 validates those headers. Set `data_start_row` to the first data row; the table header is one row above it.

Place formula seeds in the first data row of each configured formula column. The COM workflows expect the CSV columns to start in column A. The material workflow writes the first `primary_columns` fields contiguously and the final field to `extra_target_column`, leaving a formula gap.

The order and receipt reports expect applicable PivotTables with the configured fields and value captions. The forecast summary expects a horizontal source range and equally sized vertical current/previous ranges. Material trend blocks must be single-column ranges. That workflow appends a new dated column on each run, including repeated runs on the same date.

Use only synthetic workbooks for public demonstrations. Workbooks and CSV files are deliberately excluded from this source package.

## Scope and limitations

These are sanitized portfolio adaptations, not drop-in replacements for the original workplace scripts. Company, customer, site, employee, internal path, report and schema identifiers have been replaced. Shared logic has been consolidated and original fixed layouts have become configurable. Numeric conversion and formula counts were made consistent, global Excel process termination was removed, COM cleanup was added, and trend destination lengths now match their source lengths.

The scripts write a working copy and publish to the configured output path after success; that output path is overwritten on subsequent successful runs. They do not terminate other Excel sessions. Close the working workbook before running.

openpyxl does not calculate formulas or refresh pivots and may alter unsupported workbook features. Use simple XLSX templates for the forecast workflow. XLSB support applies to the Excel COM material workflow.

`RefreshAll` can execute workbook connections. Async query waiting does not guarantee completion of every provider-specific background refresh. Validate completion for your own workbook connections. COM filters and refresh errors propagate rather than being silently ignored.

No workplace input data, formulas, pivot caches, query connections or workbook metadata are included. The code has no bundled workbook templates, so configuration and matching templates are required before an end-to-end run.

## Validation

All Python files were syntax-checked. The non-COM forecast path was exercised with temporary synthetic data, including leading-zero identifiers, numeric conversion, formula translation, table resizing and stale-row removal. Excel COM refresh, PivotTable filters, XLSB processing and workbook connection behavior have not been validated end to end with the required templates.

## Publishing

Upload the contents of this folder as a new repository. Keep local config, workbooks, CSV exports, generated reports and logs out of commits; `.gitignore` covers these common paths and extensions. Files already tracked by Git remain tracked even after adding ignore rules.

Before publishing, inspect the staged file list with `git diff --cached --name-only`. This package has no Git history and contains only the anonymized source and documentation. Source anonymization does not establish permission to publish employer-owned code.
