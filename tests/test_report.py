from __future__ import annotations

import pandas as pd
import pytest
from openpyxl import load_workbook

from excel_report_kit.cleaner import clean
from excel_report_kit.config import ReportConfig
from excel_report_kit.loader import read_table
from excel_report_kit.report import build_report, save_report

EXPECTED_SHEETS = {"Cover", "Summary", "Detail", "Data quality", "Chart data"}


@pytest.fixture()
def result():
    df = pd.DataFrame(
        {
            "date": ["05/01/2025", "12/01/2025", "20/02/2025", "03/03/2025", "15/03/2025"],
            "client": ["ACME", "ACME", "Beta", "Gamma", "Beta"],
            "category": ["A", "B", "A", "B", "A"],
            "region": ["Madrid", "Madrid", "Seville", "Madrid", "Seville"],
            "units": ["2", "5", "1", "10", "3"],
            "amount": ["100,50 €", "250", "80", "400", "120,25"],
        }
    )
    return clean(
        df,
        {
            "date": "date",
            "client": "client",
            "category": "category",
            "region": "region",
            "units": "units",
            "amount": "amount",
        },
    )


def _config(tmp_path) -> ReportConfig:
    return ReportConfig(
        title="Test report",
        company="Test company",
        output="report.xlsx",
        source="data.csv",
        columns={"date": "date", "amount": "amount"},
        base_dir=tmp_path,
    )


def test_build_report_creates_all_sheets(tmp_path, result):
    wb = build_report(result, _config(tmp_path))
    path = save_report(wb, tmp_path / "report.xlsx")

    assert path.exists()
    book = load_workbook(path)
    assert EXPECTED_SHEETS.issubset(set(book.sheetnames))
    assert book["Summary"]["A3"].value == "Total amount"
    assert len(book["Summary"]._charts) >= 1


def test_detail_has_autofilter(tmp_path, result):
    wb = build_report(result, _config(tmp_path))
    assert len(wb["Detail"].tables) == 1


def test_empty_report_fails(tmp_path):
    df = pd.DataFrame({"amount": ["N/A"], "date": [""]})
    res = clean(df, {"amount": "amount", "date": "date"})
    with pytest.raises(ValueError):
        build_report(res, _config(tmp_path))


def test_read_csv_with_bom_and_semicolon(tmp_path):
    path = tmp_path / "data.csv"
    path.write_text("\ufeffdate;amount\n01/02/2025;10,5\n", encoding="utf-8")
    df = read_table(path)
    assert list(df.columns) == ["date", "amount"]
    assert df.iloc[0]["amount"] == "10,5"
