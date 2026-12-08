from __future__ import annotations

import pandas as pd
import pytest

from excel_report_kit.cleaner import ColumnError, clean, parse_date, parse_number


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("1.234,56 €", 1234.56),
        ("1,234.56", 1234.56),
        ("1.234", 1234.0),
        ("0.123", 0.123),
        ("12", 12.0),
        ("(12,5)", -12.5),
        ("-8,25", -8.25),
        ("1.234.567,89", 1234567.89),
        ("N/A", None),
        ("", None),
        (None, None),
        (42, 42.0),
        (3.5, 3.5),
    ],
)
def test_parse_number(value, expected):
    assert parse_number(value) == expected


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("12/03/2025", "2025-03-12"),
        ("2025-03-12", "2025-03-12"),
        ("12-ene-2025", "2025-01-12"),
        ("12-Mar-2025", "2025-03-12"),
        ("1 de febrero de 2025", None),
        ("garbage", None),
        ("", None),
    ],
)
def test_parse_date(value, expected):
    result = parse_date(value)
    if expected is None:
        assert pd.isna(result)
    else:
        assert result.strftime("%Y-%m-%d") == expected


def test_clean_normalizes_and_deduplicates():
    df = pd.DataFrame(
        {
            "d": ["01/02/2025", "02/02/2025", "02/02/2025", "", "03/02/2025"],
            "a": ["10,5 €", "20", "20", "N/A", "30"],
            "c": [" ACME ", "acme", "ACME", "Other", "Beta"],
        }
    )
    res = clean(df, {"date": "d", "amount": "a", "client": "c"})

    assert res.rows_in == 5
    assert res.rows_out == 3
    assert res.dropped == 2
    assert str(res.df["date"].dtype).startswith("datetime64")
    assert res.df["amount"].tolist() == [10.5, 20.0, 30.0]
    assert res.df["client"].tolist() == ["ACME", "ACME", "Beta"]
    assert any(issue.kind == "duplicate" for issue in res.issues)


def test_clean_reports_missing_columns():
    df = pd.DataFrame({"amount": ["1"]})
    with pytest.raises(ColumnError):
        clean(df, {"amount": "amount", "client": "does_not_exist"})


def test_amount_is_required():
    df = pd.DataFrame({"client": ["a"]})
    with pytest.raises(ColumnError):
        clean(df, {"client": "client"})
