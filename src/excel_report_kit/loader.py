"""Reading data files: CSV (with separator detection) and Excel."""

from __future__ import annotations

import csv
import io
from pathlib import Path

import pandas as pd


def _detect_separator(text: str) -> str:
    sample = text[:8192]
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return ";"


def read_table(
    path: str | Path,
    encoding: str = "utf-8",
    separator: str = "auto",
) -> pd.DataFrame:
    """Read a CSV or Excel file and return everything as text.

    Reading as text is intentional: cleaning decides how to interpret dates
    and amounts instead of letting pandas guess halfway.
    """
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Data file not found: {path}")

    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path, dtype=str, keep_default_na=False)

    text = path.read_text(encoding=encoding, errors="replace").lstrip("\ufeff")
    if separator in ("auto", "", None):
        separator = _detect_separator(text)

    return pd.read_csv(
        io.StringIO(text),
        sep=separator,
        dtype=str,
        keep_default_na=False,
    )
