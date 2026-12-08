"""Lectura de ficheros de datos: CSV (con detección de separador) y Excel."""

from __future__ import annotations

import csv
import io
from pathlib import Path

import pandas as pd


def _detectar_separador(texto: str) -> str:
    muestra = texto[:8192]
    try:
        return csv.Sniffer().sniff(muestra, delimiters=",;\t|").delimiter
    except csv.Error:
        return ";"


def leer_tabla(
    ruta: str | Path,
    encoding: str = "utf-8",
    separador: str = "auto",
) -> pd.DataFrame:
    """Lee un CSV o Excel y devuelve todo como texto.

    Se lee como texto a propósito: así la limpieza decide cómo interpretar
    fechas e importes, en lugar de que pandas adivine a medias.
    """
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(f"No existe el fichero de datos: {ruta}")

    sufijo = ruta.suffix.lower()
    if sufijo in {".xlsx", ".xlsm"}:
        return pd.read_excel(ruta, dtype=str, keep_default_na=False)
    if sufijo == ".xls":
        return pd.read_excel(ruta, dtype=str, keep_default_na=False)

    texto = ruta.read_text(encoding=encoding, errors="replace").lstrip("\ufeff")
    if separador in ("auto", "", None):
        separador = _detectar_separador(texto)

    return pd.read_csv(
        io.StringIO(texto),
        sep=separador,
        dtype=str,
        keep_default_na=False,
    )
