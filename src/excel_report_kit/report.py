"""Building the workbook: cover, summary with charts, detail and data quality."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

from .cleaner import CleanResult
from .config import ReportConfig

BLUE = "1F3864"
BLUE_MID = "2F5597"
BLUE_LIGHT = "D9E2F3"
GREY_TEXT = "808080"
GRID = "D9D9D9"
WHITE = "FFFFFF"
RED = "C00000"
AMBER = "BF8F00"
GREEN = "548235"

COLUMN_LABELS = {
    "date": "Date",
    "client": "Client",
    "category": "Category",
    "region": "Region",
    "units": "Units",
    "amount": "Amount",
}

SYMBOLS = {"EUR": "€", "USD": "$", "GBP": "£", "MXN": "$", "ARS": "$", "COP": "$"}

SHEET_COVER = "Cover"
SHEET_SUMMARY = "Summary"
SHEET_DETAIL = "Detail"
SHEET_QUALITY = "Data quality"
SHEET_DATA = "Chart data"


def _currency_symbol(cfg: ReportConfig) -> str:
    return SYMBOLS.get(cfg.currency.upper(), cfg.currency)


def _money_format(cfg: ReportConfig) -> str:
    return f'#,##0.00 "{_currency_symbol(cfg)}"'


def _header(ws, text: str, last_col: int = 8) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    cell = ws.cell(row=1, column=1, value=text)
    cell.font = Font(size=16, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=BLUE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32


def _styled_table(ws, ref: str, name: str) -> None:
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)


def _autofit(ws, columns: dict[str, int], minimum: int = 10, maximum: int = 45) -> None:
    for column, width in columns.items():
        ws.column_dimensions[column].width = max(minimum, min(maximum, width))


def _cover(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> None:
    ws = wb.active
    ws.title = SHEET_COVER
    ws.sheet_view.showGridLines = False

    for row in range(1, 8):
        for column in range(1, 9):
            ws.cell(row=row, column=column).fill = PatternFill("solid", fgColor=BLUE)

    for row, height in {1: 6, 2: 18, 3: 26, 4: 26, 5: 18, 6: 8}.items():
        ws.row_dimensions[row].height = height

    ws.merge_cells("B2:H3")
    title = ws["B2"]
    title.value = cfg.title
    title.font = Font(size=24, bold=True, color=WHITE)
    title.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.merge_cells("B4:H5")
    company = ws["B4"]
    company.value = cfg.company or " "
    company.font = Font(size=13, color=BLUE_LIGHT)
    company.alignment = Alignment(horizontal="left", vertical="center")

    df = res.df
    if "date" in df.columns and not df.empty:
        period = f"{df['date'].min():%d/%m/%Y} – {df['date'].max():%d/%m/%Y}"
    else:
        period = "—"

    rows = [
        ("Period", period, None),
        ("Data rows", res.rows_out, "#,##0"),
        ("Total amount", float(df["amount"].sum()), _money_format(cfg)),
        ("Generated", date.today().strftime("%d/%m/%Y"), None),
        ("Author", cfg.author or "—", None),
    ]
    for index, (label, value, number_format) in enumerate(rows):
        row = 8 + index * 2
        label_cell = ws.cell(row=row, column=2, value=label)
        label_cell.font = Font(size=9, bold=True, color=GREY_TEXT)
        value_cell = ws.cell(row=row + 1, column=2, value=value)
        value_cell.font = Font(size=12, color="262626")
        if number_format:
            value_cell.number_format = number_format

    ws.merge_cells("B18:H18")
    note = ws["B18"]
    note.value = "Generated with excel-report-kit · github.com/aztraloth/excel-report-kit"
    note.font = Font(size=8, italic=True, color=GREY_TEXT)

    for column in ("A", "B", "C", "D", "E", "F", "G", "H"):
        ws.column_dimensions[column].width = 14


def _kpis(ws, cfg: ReportConfig, res: CleanResult) -> None:
    df = res.df
    total = float(df["amount"].sum()) if not df.empty else 0.0
    rows = len(df)
    average = total / rows if rows else 0.0
    money = _money_format(cfg)

    kpis = [
        ("Total amount", total, money),
        ("Rows", rows, "#,##0"),
        ("Average ticket", average, money),
    ]
    if "client" in df.columns:
        kpis.append(("Unique clients", int(df["client"].nunique()), "#,##0"))
    if "units" in df.columns:
        kpis.append(("Units", float(df["units"].sum()), "#,##0"))

    for index, (label, value, number_format) in enumerate(kpis):
        column = 1 + index * 2
        label_cell = ws.cell(row=3, column=column, value=label)
        label_cell.font = Font(size=9, bold=True, color=GREY_TEXT)
        value_cell = ws.cell(row=4, column=column, value=value)
        value_cell.font = Font(size=14, bold=True, color=BLUE)
        value_cell.number_format = number_format


def _block(ws, column: int, title: str, label: str, data: pd.DataFrame, number_format: str) -> int:
    """Write title, header and rows. Return the number of data rows."""
    ws.cell(row=1, column=column, value=title).font = Font(size=11, bold=True, color=BLUE)
    ws.cell(row=2, column=column, value=label).font = Font(size=9, bold=True, color=GREY_TEXT)
    ws.cell(row=2, column=column + 1, value="Amount").font = Font(
        size=9, bold=True, color=GREY_TEXT
    )
    for offset, (_, row) in enumerate(data.iterrows()):
        ws.cell(row=3 + offset, column=column, value=row.iloc[0])
        cell = ws.cell(row=3 + offset, column=column + 1, value=float(row.iloc[1]))
        cell.number_format = number_format
    return len(data)


def _aggregates(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> dict[str, tuple[int, int]]:
    """Sheet with the data behind the charts. Returns column and row counts."""
    ws = wb.create_sheet(SHEET_DATA)
    ws.sheet_view.showGridLines = False
    df = res.df
    money = _money_format(cfg)
    output: dict[str, tuple[int, int]] = {}

    _autofit(
        ws,
        {get_column_letter(column): 26 for column in (1, 2, 4, 5, 7, 8, 10, 11)},
        minimum=14,
        maximum=30,
    )

    if "client" in df.columns and not df.empty:
        top = (
            df.groupby("client", as_index=False)["amount"]
            .sum()
            .sort_values("amount", ascending=False)
            .head(cfg.top_clients)
        )
        output["clients"] = (1, _block(ws, 1, f"Top {cfg.top_clients} clients", "Client", top, money))

    if "date" in df.columns and not df.empty:
        monthly = df.copy()
        # Group by a real month, not by the label: sorting "12/2024" and
        # "01/2025" as text would put January before December.
        monthly["month"] = monthly["date"].dt.to_period("M")
        series = (
            monthly.groupby("month", as_index=False)["amount"].sum().sort_values("month")
        )
        series["month"] = series["month"].dt.strftime("%m/%Y")
        output["monthly"] = (4, _block(ws, 4, "Monthly evolution", "Month", series, money))

    if "category" in df.columns and not df.empty:
        by_category = (
            df.groupby("category", as_index=False)["amount"]
            .sum()
            .sort_values("amount", ascending=False)
        )
        output["category"] = (
            7,
            _block(ws, 7, "Sales by category", "Category", by_category, money),
        )

    if "region" in df.columns and not df.empty:
        by_region = (
            df.groupby("region", as_index=False)["amount"]
            .sum()
            .sort_values("amount", ascending=False)
        )
        output["region"] = (10, _block(ws, 10, "Sales by region", "Region", by_region, money))

    return output


def _chart(ws_data, kind: str, title: str, column: int, rows: int):
    if kind == "bar":
        chart = BarChart()
        chart.type = "bar"
    elif kind == "line":
        chart = LineChart()
    else:
        chart = PieChart()

    chart.title = title
    chart.style = 10
    chart.width = 18
    chart.height = 9
    # One series, one colour. Excel's default varies colours per point, which
    # turns a bar chart into a rainbow and cuts the line into coloured pieces.
    chart.varyColors = 1 if kind == "pie" else 0
    if kind == "pie":
        # Leave room for the title and the legend instead of letting the
        # plot area grow until it overlaps them.
        chart.layout = Layout(
            manualLayout=ManualLayout(x=0.02, y=0.14, w=0.62, h=0.80)
        )
    if kind != "pie":
        chart.legend = None

    data = Reference(ws_data, min_col=column + 1, min_row=2, max_row=2 + rows)
    chart.add_data(data, titles_from_data=True)

    # Paint the single series in the report colour instead of Excel's default.
    for series in chart.ser:
        if kind == "bar":
            series.graphicalProperties.solidFill = BLUE_MID
        elif kind == "line":
            series.graphicalProperties.line.solidFill = BLUE_MID
            series.graphicalProperties.line.width = 25400  # 2 pt
            # Straight segments: a smoothed curve invents values between months.
            series.smooth = False

    # Categories are text: declare them as strRef or Excel will not draw
    # the axis labels at all.
    letter = get_column_letter(column)
    reference = f"'{ws_data.title}'!${letter}$3:${letter}${2 + rows}"
    for series in chart.ser:
        series.cat = AxDataSource(strRef=StrRef(f=reference))

    if kind != "pie":
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.majorTickMark = "out"
        chart.y_axis.majorTickMark = "out"
        chart.y_axis.numFmt = "#,##0"
        # Excel's default gridlines read as black bars behind the data.
        chart.y_axis.majorGridlines = ChartLines(
            spPr=GraphicalProperties(
                ln=LineProperties(solidFill=GRID, w=12700)
            )
        )
        if kind == "bar":
            chart.x_axis.axPos = "l"
            chart.y_axis.axPos = "b"
        else:
            chart.x_axis.axPos = "b"
            chart.y_axis.axPos = "l"

    return chart


def _summary(wb: Workbook, cfg: ReportConfig, res: CleanResult, aggregates: dict) -> None:
    ws = wb.create_sheet(SHEET_SUMMARY, 1)
    ws.sheet_view.showGridLines = False
    _header(ws, "Executive summary", last_col=17)

    for column in range(1, 18):
        ws.column_dimensions[get_column_letter(column)].width = 16

    _kpis(ws, cfg, res)

    ws_data = wb[SHEET_DATA]
    positions = [(6, 1), (6, 10), (30, 1), (30, 10)]
    charts = [
        ("bar", "Top clients by amount", "clients"),
        ("line", "Monthly evolution", "monthly"),
        ("pie", "Split by category", "category"),
        ("bar", "Sales by region", "region"),
    ]
    position = 0
    for kind, title, key in charts:
        if key not in aggregates:
            continue
        column, rows = aggregates[key]
        chart = _chart(ws_data, kind, title, column, rows)
        row, col = positions[position]
        ws.add_chart(chart, f"{get_column_letter(col)}{row}")
        position += 1


def _detail(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> None:
    ws = wb.create_sheet(SHEET_DETAIL)
    df = res.df
    columns = [column for column in df.columns if column in COLUMN_LABELS]
    money = _money_format(cfg)

    ws.cell(row=1, column=1, value="Cleaned data").font = Font(size=13, bold=True, color=BLUE)
    ws.row_dimensions[1].height = 22

    for index, column in enumerate(columns, start=1):
        cell = ws.cell(row=2, column=index, value=COLUMN_LABELS[column])
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE_MID)
        cell.alignment = Alignment(horizontal="center")

    for row_index, (_, row) in enumerate(df.iterrows(), start=3):
        for column_index, column in enumerate(columns, start=1):
            cell = ws.cell(row=row_index, column=column_index, value=row[column])
            if column == "date":
                cell.number_format = "DD/MM/YYYY"
            elif column == "amount":
                cell.number_format = money
            elif column == "units":
                cell.number_format = "#,##0"
            else:
                cell.alignment = Alignment(horizontal="left")

    last_row = max(2, len(df) + 2)
    last_col = get_column_letter(len(columns))
    _styled_table(ws, f"A2:{last_col}{last_row}", "DetailTable")
    ws.freeze_panes = "A3"

    widths = {
        "date": 12,
        "client": 32,
        "category": 20,
        "region": 16,
        "units": 11,
        "amount": 16,
    }
    for index, column in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(index)].width = widths.get(column, 16)

    if "amount" in columns:
        amount_col = get_column_letter(columns.index("amount") + 1)
        ws.conditional_formatting.add(
            f"{amount_col}3:{amount_col}{last_row}",
            DataBarRule(start_type="min", end_type="max", color="5B9BD5"),
        )


def _quality(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> None:
    ws = wb.create_sheet(SHEET_QUALITY)
    ws.sheet_view.showGridLines = False
    _header(ws, "Data quality", last_col=5)

    summary = [
        ("Rows in file", res.rows_in),
        ("Valid rows", res.rows_out),
        ("Dropped rows", res.dropped),
        ("Issues", len(res.issues)),
    ]
    for index, (label, value) in enumerate(summary):
        ws.cell(row=3 + index, column=1, value=label).font = Font(
            size=9, bold=True, color=GREY_TEXT
        )
        cell = ws.cell(row=3 + index, column=2, value=value)
        cell.font = Font(size=12, bold=True, color=BLUE)
        cell.number_format = "#,##0"

    headers = ["Column", "Type", "Rows", "Detail"]
    for index, text in enumerate(headers, start=1):
        cell = ws.cell(row=10, column=index, value=text)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE_MID)

    if not res.issues:
        ws.cell(row=11, column=1, value="No issues found.").font = Font(color=GREEN)
    else:
        for offset, issue in enumerate(res.issues):
            row = 11 + offset
            ws.cell(row=row, column=1, value=issue.column)
            ws.cell(row=row, column=2, value=issue.kind)
            cell = ws.cell(row=row, column=3, value=issue.rows)
            cell.number_format = "#,##0"
            ws.cell(row=row, column=4, value=issue.detail)
            colour = RED if issue.kind in ("format", "dropped") else AMBER
            ws.cell(row=row, column=2).font = Font(color=colour, bold=True)

    _autofit(ws, {"A": 14, "B": 14, "C": 10, "D": 48}, minimum=10, maximum=60)


def _order_sheets(wb: Workbook) -> None:
    """Cover, summary, detail and quality first; internal data last."""
    order = [SHEET_COVER, SHEET_SUMMARY, SHEET_DETAIL, SHEET_QUALITY, SHEET_DATA]
    wb._sheets = [wb[name] for name in order if name in wb.sheetnames]


def _setup_printing(wb: Workbook) -> None:
    """Leave the workbook ready to print or export to PDF."""
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_options.horizontalCentered = True
        ws.page_margins.left = 0.4
        ws.page_margins.right = 0.4
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5

    wb[SHEET_COVER].page_setup.orientation = "portrait"
    wb[SHEET_DETAIL].print_title_rows = "2:2"


def build_report(res: CleanResult, cfg: ReportConfig) -> Workbook:
    """Create the whole workbook in memory."""
    if res.df.empty:
        raise ValueError("No valid rows left after cleaning.")

    wb = Workbook()
    wb.properties.title = cfg.title
    wb.properties.creator = cfg.author or "excel-report-kit"
    wb.properties.description = "Report generated automatically with excel-report-kit"

    _cover(wb, cfg, res)
    aggregates = _aggregates(wb, cfg, res)
    _summary(wb, cfg, res, aggregates)
    _detail(wb, cfg, res)
    _quality(wb, cfg, res)
    _order_sheets(wb)
    _setup_printing(wb)

    wb.active = 0
    return wb


def save_report(wb: Workbook, path: str | Path) -> Path:
    """Save the workbook and return the absolute path."""
    path = Path(path).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
