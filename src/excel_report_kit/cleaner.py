"""Cleaning and normalization of the data before the report is built.

The goal is to turn a "real world" CSV (dd/mm/yyyy dates, amounts with
thousands dots and decimal commas, extra whitespace, repeated rows) into a
typed table without the user touching anything.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime

import pandas as pd

# Order in which the columns will appear in the report.
ORDER = ["date", "client", "category", "region", "units", "amount"]

# English and Spanish abbreviations: real exports come in both.
MONTHS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
    "ene": 1, "abr": 4, "ago": 8, "dic": 12,
}

_RE_DMA = re.compile(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$")
_RE_YMD = re.compile(r"^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$")
_RE_TEXT = re.compile(r"^(\d{1,2})[\s\-/.]*([a-záéíóúü]+)[\s\-/.]*(\d{2,4})$")


class ColumnError(ValueError):
    """A column is missing or an unknown role was given."""


@dataclass
class Issue:
    """A problem found while cleaning."""

    column: str
    kind: str
    rows: int
    detail: str


@dataclass
class CleanResult:
    """Cleaning output, ready to build the report."""

    df: pd.DataFrame
    issues: list[Issue] = field(default_factory=list)
    rows_in: int = 0
    rows_out: int = 0

    @property
    def dropped(self) -> int:
        return self.rows_in - self.rows_out


def _text(value: object) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    cleaned = re.sub(r"\s+", " ", str(value).replace("\u00a0", " ")).strip()
    return cleaned or None


def parse_number(value: object) -> float | None:
    """Turn '1,234.56', '1.234,56 €', '(12.5)' or '12' into a float.

    Returns None when it cannot be interpreted as a number.
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and math.isnan(value):
            return None
        return float(value)

    text = str(value).replace("\u00a0", " ").strip()
    if not text:
        return None
    text = text.replace("€", "").replace("$", "").replace("£", "").replace(" ", "")

    negative = text.startswith("-") or (text.startswith("(") and text.endswith(")"))
    text = text.strip("()").lstrip("+-")
    if not text:
        return None

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(".", "").replace(",", ".")
    elif "." in text:
        parts = text.split(".")
        if len(parts) > 2:
            # 1.234.567 -> millions with thousands dots
            text = "".join(parts)
        elif len(parts[-1]) == 3 and parts[0] != "0" and len(parts[0]) <= 3:
            # 1.234 -> one thousand two hundred thirty-four (European format)
            text = "".join(parts)

    try:
        number = float(text)
    except ValueError:
        return None
    return -number if negative else number


def parse_date(value: object) -> pd.Timestamp:
    """Interpret dates in the formats European exports usually use."""
    if value is None:
        return pd.NaT
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(value)

    text = str(value).replace("\u00a0", " ").strip()
    if not text:
        return pd.NaT

    match = _RE_DMA.match(text)
    if match:
        day, month, year = (int(group) for group in match.groups())
        if year < 100:
            year += 2000
        try:
            return pd.Timestamp(year=year, month=month, day=day)
        except ValueError:
            return pd.NaT

    match = _RE_YMD.match(text)
    if match:
        year, month, day = (int(group) for group in match.groups())
        try:
            return pd.Timestamp(year=year, month=month, day=day)
        except ValueError:
            return pd.NaT

    match = _RE_TEXT.match(text.lower())
    if match:
        day, month_name, year = match.groups()
        month = MONTHS.get(month_name[:3])
        if month:
            year_int = int(year)
            if year_int < 100:
                year_int += 2000
            try:
                return pd.Timestamp(year=year_int, month=month, day=int(day))
            except ValueError:
                return pd.NaT

    try:
        return pd.to_datetime(text, dayfirst=True)
    except (ValueError, TypeError):
        return pd.NaT


def _unify_variants(series: pd.Series) -> tuple[pd.Series, int]:
    """Merge 'ACME', 'acme' and '  Acme ' keeping the most frequent spelling."""
    values = series.dropna()
    if values.empty:
        return series, 0

    canonical: dict[str, str] = {}
    for value in values.value_counts().index:
        canonical.setdefault(str(value).casefold(), value)

    unified = series.map(
        lambda value: canonical.get(value.casefold(), value) if isinstance(value, str) else value
    )
    both = series.notna() & unified.notna()
    changed = int((unified[both] != series[both]).sum())
    return unified, changed


def _map_columns(df: pd.DataFrame, columns: dict[str, str]) -> dict[str, str]:
    unknown = sorted(set(columns) - set(ORDER))
    if unknown:
        raise ColumnError(f"Unknown roles: {unknown}. Valid roles: {ORDER}.")

    missing = [source for source in columns.values() if source not in df.columns]
    if missing:
        raise ColumnError(
            f"Columns not found in the file: {missing}. "
            f"Available columns: {list(df.columns)}."
        )
    if "amount" not in columns:
        raise ColumnError("The 'amount' column is required.")

    return {source: role for role, source in columns.items()}


def clean(
    df: pd.DataFrame,
    columns: dict[str, str],
    deduplicate: bool = True,
) -> CleanResult:
    """Normalize the DataFrame and return typed data plus the issues found."""
    mapping = _map_columns(df, columns)
    work = df[list(mapping)].rename(columns=mapping)
    work = work[[column for column in ORDER if column in work.columns]].copy()

    issues: list[Issue] = []
    rows_in = len(work)

    for column in ("client", "category", "region"):
        if column in work.columns:
            work[column] = work[column].map(_text)

    for column in ("client", "category", "region"):
        if column in work.columns:
            work[column], changed = _unify_variants(work[column])
            if changed:
                issues.append(
                    Issue(
                        column,
                        "variant",
                        changed,
                        "Same value with different case or spacing unified",
                    )
                )

    if "date" in work.columns:
        original = work["date"].map(_text)
        parsed = original.map(parse_date)
        invalid = int((original.notna() & parsed.isna()).sum())
        empty = int(original.isna().sum())
        if invalid:
            issues.append(Issue("date", "format", invalid, "Dates that could not be parsed"))
        if empty:
            issues.append(Issue("date", "empty", empty, "Rows without a date"))
        work["date"] = parsed

    original_amount = work["amount"].map(_text)
    amount = pd.to_numeric(original_amount.map(parse_number), errors="coerce")
    invalid = int((original_amount.notna() & amount.isna()).sum())
    empty = int(original_amount.isna().sum())
    if invalid:
        issues.append(Issue("amount", "format", invalid, "Amounts that could not be parsed"))
    if empty:
        issues.append(Issue("amount", "empty", empty, "Rows without an amount"))
    work["amount"] = amount

    if "units" in work.columns:
        work["units"] = pd.to_numeric(
            work["units"].map(_text).map(parse_number), errors="coerce"
        )

    required = ["amount"] + (["date"] if "date" in work.columns else [])
    before = len(work)
    work = work.dropna(subset=required)
    dropped = before - len(work)
    if dropped:
        issues.append(
            Issue("—", "dropped", dropped, "Rows dropped because required values were invalid")
        )

    if deduplicate and not work.empty:
        key = work.copy()
        for column in ("client", "category", "region"):
            if column in key.columns:
                key[column] = key[column].fillna("").str.casefold()
        duplicates = int(key.duplicated().sum())
        if duplicates:
            issues.append(Issue("—", "duplicate", duplicates, "Duplicate rows removed"))
            work = work[~key.duplicated()]

    if "date" in work.columns:
        work = work.sort_values("date").reset_index(drop=True)

    negatives = int((work["amount"] < 0).sum())
    if negatives:
        issues.append(
            Issue("amount", "negative", negatives, "Negative amounts (possible refunds)")
        )

    return CleanResult(
        df=work,
        issues=issues,
        rows_in=rows_in,
        rows_out=len(work),
    )
