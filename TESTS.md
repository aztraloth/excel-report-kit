# Tests

29 tests in 2 files, plus the linter. Everything runs offline.

## How to run

```bash
pip install -e ".[dev]"
ruff check src tests
pytest
```

Or with `uv`: `uv run --extra dev pytest`.

## What CI runs

`.github/workflows/ci.yml` runs on every push to `main`, every pull request and
on manual dispatch (`workflow_dispatch`):

- **OS**: `ubuntu-latest`
- **Python**: 3.11, 3.12, 3.13
- **Steps**: `ruff check src tests` then `pytest`

## Test list

### `tests/test_cleaner.py` (23 tests)

| Test | What it proves |
| --- | --- |
| `test_parse_number` (13 cases) | `1.234,56 €`, `1,234.56`, `(12,5)` (negative), `1.234` (thousands, not 1.234), `N/A`, empty and `None` all become the expected number or empty. Numbers that are already numeric pass through. |
| `test_parse_date` (7 cases) | Day-first `12/03/2025`, ISO `2025-03-12`, `12-ene-2025`, `12-Mar-2025` are parsed; free text, garbage and empty become empty. |
| `test_clean_normalizes_and_deduplicates` | Trims and upper-cases client names, parses amounts and dates, drops the 2 duplicate/N/A rows, and reports a `duplicate` issue with before/after row counts. |
| `test_clean_reports_missing_columns` | Mapping to a column that is not in the file raises `ColumnError`. |
| `test_amount_is_required` | A config without `amount` raises `ColumnError`. |

### `tests/test_report.py` (6 tests)

| Test | What it proves |
| --- | --- |
| `test_build_report_creates_all_sheets` | The workbook has `Cover`, `Summary`, `Detail`, `Data quality` and `Chart data`; Summary shows the `Total amount` KPI and at least one chart. |
| `test_detail_has_autofilter` | The `Detail` sheet is an Excel table, so it has filters. |
| `test_charts_use_one_colour_for_one_series` | The bar/line charts use a single colour per series (`varyColors=0`) and the pie chart colours each slice (`varyColors=1`). |
| `test_monthly_series_sorted_across_years` | Monthly chart data is sorted across years: `12/2024`, `01/2025`, `02/2025`. |
| `test_empty_report_fails` | A file with no usable rows raises `ValueError` instead of writing an empty workbook. |
| `test_read_csv_with_bom_and_semicolon` | A UTF-8 BOM + `;` CSV is read with clean column names and raw values. |

## Manual checks

| Command | Expected |
| --- | --- |
| `excel-report demo` | Creates the sample dirty CSV and `report_demo.xlsx` (5 sheets, charts). |
| `excel-report validate my_report.toml` | Prints the data quality summary without writing the workbook. |
| `excel-report generate my_report.toml` | Builds the workbook from a real config. |
