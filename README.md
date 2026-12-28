# excel-report-kit

**Turn a messy CSV or Excel file into a professional Excel report with one command.**

![CI](https://github.com/aztraloth/excel-report-kit/actions/workflows/ci.yml/badge.svg)
![MIT license](https://img.shields.io/badge/license-MIT-blue)
![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue)

```bash
excel-report demo
```

That generates sample data (with the usual mess of a real export) and a
`report_demo.xlsx` with a cover page, KPIs, charts, a filterable detail sheet
and a data quality sheet.

![Summary sheet](docs/summary.png)

_This is the summary sheet. More screenshots: [cover](docs/cover.png) · [detail](docs/detail.png)._

---

## The problem

Every month someone in the company does the same thing:

1. Exports data from three different systems.
2. Pastes it into Excel.
3. Fixes dates, comma decimals, extra spaces and duplicates.
4. Builds tables and charts by hand.
5. Repeats it in 30 days.

This automates steps 2 to 4. You run one command.

## Install

```bash
pip install excel-report-kit
```

Or from the repository:

```bash
git clone https://github.com/aztraloth/excel-report-kit.git
cd excel-report-kit
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # Linux / macOS
pip install -e ".[dev]"
```

## Usage

### Try it with sample data

```bash
excel-report demo
```

### With your own data

```bash
cp config.example.toml my_report.toml
# edit my_report.toml
excel-report generate my_report.toml
```

### Check data quality only, without building the Excel file

```bash
excel-report validate my_report.toml
```

### Minimal configuration

```toml
[report]
title = "Monthly sales report"
company = "My Company Ltd."
output = "report.xlsx"

[data]
source = "data/sales.csv"
separator = "auto"          # detects ; , tab or pipe

[columns]
date = "Date"
amount = "Total"            # required
client = "Client"
category = "Family"
```

Only `amount` is required. The more columns you map, the more complete the
report.

## What's in the workbook

| Sheet | Contents |
|---|---|
| **Cover** | Title, company, period, total and generation date |
| **Summary** | KPIs (total, rows, average ticket, clients, units) and 4 charts |
| **Detail** | Cleaned data in a table with filters, frozen header and data bars |
| **Data quality** | Dropped rows, duplicates and values that could not be interpreted |
| **Chart data** | The totals behind the charts, so you can audit them |

## What it cleans automatically

| Real-world case | Result |
|---|---|
| `1.234,56 €` or `1,234.56` | `1234.56` |
| `12/03/2025`, `2025-03-12`, `12-Mar-2025` | a real Excel date |
| `"  ACME  "` / `"ACME"` / `"acme"` | the same client |
| Repeated rows | removed and counted |
| `N/A` or empty amounts | dropped and counted |
| CSV with BOM, `;`, tab or pipe | separator detected automatically |

Nothing is dropped silently: everything that is removed shows up in the
**Data quality** sheet.

## Use cases

- Monthly sales or purchasing report for management.
- Month-end close in an accounting firm, straight from the billing export.
- Consolidating exports from several branches or suppliers into one workbook.
- A quick deliverable in a data consulting project.

## Roadmap

- [ ] Compare two periods (current vs previous month) with % change.
- [ ] Customisable Excel template (`template.xlsx`).
- [ ] PDF export.
- [ ] Direct PostgreSQL / MySQL connector.
- [ ] Optional web panel for teams.

## Want it with your data?

If you would rather have it working with your files, your format and your
specific reports, [open an issue](https://github.com/aztraloth/excel-report-kit/issues/new)
describing what you have and what you need. You get a proposal within 24 hours.

## Tests

```bash
pip install -e ".[dev]"
ruff check src tests
pytest
```

There are 29 tests covering the cleaner (numbers, dates, deduplication) and the
workbook builder (sheets, charts, filters). The full list, with what each test
proves, is in [TESTS.md](TESTS.md).

## License

MIT. Use it, change it and sell it; just keep the copyright notice.
