"""Limpieza y normalización de los datos antes de pintar el informe.

El objetivo es que un CSV "real" (fechas en dd/mm/aaaa, importes con
punto de miles y coma decimal, espacios de más, filas repetidas) se
convierta en una tabla tipada sin que el usuario toque nada.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime

import pandas as pd

# Orden en el que aparecerán las columnas en el informe.
ORDEN = ["fecha", "cliente", "categoria", "provincia", "unidades", "importe"]

MESES = {
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "set": 9, "oct": 10, "nov": 11, "dic": 12,
}

_RE_FECHA_DMA = re.compile(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$")
_RE_FECHA_AMD = re.compile(r"^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$")
_RE_FECHA_TEXTO = re.compile(r"^(\d{1,2})[\s\-/.]*([a-záéíóúü]+)[\s\-/.]*(\d{2,4})$")


class ColumnasError(ValueError):
    """Faltan columnas o sobran roles no reconocidos."""


@dataclass
class Issue:
    """Una incidencia detectada durante la limpieza."""

    columna: str
    tipo: str
    filas: int
    detalle: str


@dataclass
class CleanResult:
    """Resultado de la limpieza, listo para construir el informe."""

    df: pd.DataFrame
    issues: list[Issue] = field(default_factory=list)
    filas_entrada: int = 0
    filas_salida: int = 0

    @property
    def descartadas(self) -> int:
        return self.filas_entrada - self.filas_salida


def _texto(valor: object) -> str | None:
    if valor is None:
        return None
    if isinstance(valor, float) and math.isnan(valor):
        return None
    limpio = re.sub(r"\s+", " ", str(valor).replace("\u00a0", " ")).strip()
    return limpio or None


def parse_numero(valor: object) -> float | None:
    """Convierte '1.234,56 €', '1234.56', '(12,5)' o '12' a float.

    Devuelve None si no hay manera de interpretarlo como número.
    """
    if valor is None:
        return None
    if isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        if isinstance(valor, float) and math.isnan(valor):
            return None
        return float(valor)

    texto = str(valor).replace("\u00a0", " ").strip()
    if not texto:
        return None
    texto = texto.replace("€", "").replace("$", "").replace(" ", "")

    negativo = texto.startswith("-") or (texto.startswith("(") and texto.endswith(")"))
    texto = texto.strip("()").lstrip("+-")
    if not texto:
        return None

    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "." in texto:
        partes = texto.split(".")
        if len(partes) > 2:
            # 1.234.567 -> millones con puntos de miles
            texto = "".join(partes)
        elif len(partes[-1]) == 3 and partes[0] != "0" and len(partes[0]) <= 3:
            # 1.234 -> mil doscientos treinta y cuatro (formato español)
            texto = "".join(partes)

    try:
        numero = float(texto)
    except ValueError:
        return None
    return -numero if negativo else numero


def parse_fecha(valor: object) -> pd.Timestamp:
    """Interpreta fechas en formatos españoles habituales."""
    if valor is None:
        return pd.NaT
    if isinstance(valor, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(valor)

    texto = str(valor).replace("\u00a0", " ").strip()
    if not texto:
        return pd.NaT

    coincidencia = _RE_FECHA_DMA.match(texto)
    if coincidencia:
        dia, mes, anio = (int(g) for g in coincidencia.groups())
        if anio < 100:
            anio += 2000
        try:
            return pd.Timestamp(year=anio, month=mes, day=dia)
        except ValueError:
            return pd.NaT

    coincidencia = _RE_FECHA_AMD.match(texto)
    if coincidencia:
        anio, mes, dia = (int(g) for g in coincidencia.groups())
        try:
            return pd.Timestamp(year=anio, month=mes, day=dia)
        except ValueError:
            return pd.NaT

    coincidencia = _RE_FECHA_TEXTO.match(texto.lower())
    if coincidencia:
        dia, nombre_mes, anio = coincidencia.groups()
        mes = MESES.get(nombre_mes[:3])
        if mes:
            anio_int = int(anio)
            if anio_int < 100:
                anio_int += 2000
            try:
                return pd.Timestamp(year=anio_int, month=mes, day=int(dia))
            except ValueError:
                return pd.NaT

    try:
        return pd.to_datetime(texto, dayfirst=True)
    except (ValueError, TypeError):
        return pd.NaT


def _unificar_variantes(serie: pd.Series) -> tuple[pd.Series, int]:
    """Unifica 'ACME', 'acme' y '  Acme ' conservando la grafía más frecuente."""
    valores = serie.dropna()
    if valores.empty:
        return serie, 0

    canonico: dict[str, str] = {}
    for valor in valores.value_counts().index:
        canonico.setdefault(str(valor).casefold(), valor)

    unificada = serie.map(
        lambda v: canonico.get(v.casefold(), v) if isinstance(v, str) else v
    )
    ambos = serie.notna() & unificada.notna()
    cambiados = int((unificada[ambos] != serie[ambos]).sum())
    return unificada, cambiados


def _mapear_columnas(df: pd.DataFrame, columnas: dict[str, str]) -> dict[str, str]:
    roles_desconocidos = sorted(set(columnas) - set(ORDEN))
    if roles_desconocidos:
        raise ColumnasError(
            f"Roles desconocidos: {roles_desconocidos}. Válidos: {ORDEN}."
        )

    faltantes = [origen for origen in columnas.values() if origen not in df.columns]
    if faltantes:
        raise ColumnasError(
            f"No encuentro estas columnas en el fichero: {faltantes}. "
            f"Columnas disponibles: {list(df.columns)}."
        )
    if "importe" not in columnas:
        raise ColumnasError("La columna 'importe' es obligatoria.")

    return {origen: rol for rol, origen in columnas.items()}


def limpiar(
    df: pd.DataFrame,
    columnas: dict[str, str],
    deduplicar: bool = True,
) -> CleanResult:
    """Normaliza el DataFrame y devuelve datos tipados + incidencias."""
    mapeo = _mapear_columnas(df, columnas)
    trabajo = df[list(mapeo)].rename(columns=mapeo)
    trabajo = trabajo[[col for col in ORDEN if col in trabajo.columns]].copy()

    issues: list[Issue] = []
    filas_entrada = len(trabajo)

    for columna in ("cliente", "categoria", "provincia"):
        if columna in trabajo.columns:
            trabajo[columna] = trabajo[columna].map(_texto)

    for columna in ("cliente", "categoria", "provincia"):
        if columna in trabajo.columns:
            trabajo[columna], cambiados = _unificar_variantes(trabajo[columna])
            if cambiados:
                issues.append(
                    Issue(
                        columna,
                        "variante",
                        cambiados,
                        "Variantes del mismo valor unificadas (mayúsculas/espacios)",
                    )
                )

    if "fecha" in trabajo.columns:
        original = trabajo["fecha"].map(_texto)
        parseadas = original.map(parse_fecha)
        invalidas = int((original.notna() & parseadas.isna()).sum())
        vacias = int(original.isna().sum())
        if invalidas:
            issues.append(Issue("fecha", "formato", invalidas, "Fechas no interpretables"))
        if vacias:
            issues.append(Issue("fecha", "vacio", vacias, "Filas sin fecha"))
        trabajo["fecha"] = parseadas

    original_importe = trabajo["importe"].map(_texto)
    importe = pd.to_numeric(original_importe.map(parse_numero), errors="coerce")
    invalidos = int((original_importe.notna() & importe.isna()).sum())
    vacios = int(original_importe.isna().sum())
    if invalidos:
        issues.append(Issue("importe", "formato", invalidos, "Importes no interpretables"))
    if vacios:
        issues.append(Issue("importe", "vacio", vacios, "Filas sin importe"))
    trabajo["importe"] = importe

    if "unidades" in trabajo.columns:
        trabajo["unidades"] = pd.to_numeric(
            trabajo["unidades"].map(_texto).map(parse_numero), errors="coerce"
        )

    obligatorias = ["importe"] + (["fecha"] if "fecha" in trabajo.columns else [])
    antes = len(trabajo)
    trabajo = trabajo.dropna(subset=obligatorias)
    descartadas = antes - len(trabajo)
    if descartadas:
        issues.append(
            Issue("—", "descartada", descartadas, "Filas descartadas por datos obligatorios no válidos")
        )

    if deduplicar and not trabajo.empty:
        clave = trabajo.copy()
        for columna in ("cliente", "categoria", "provincia"):
            if columna in clave.columns:
                clave[columna] = clave[columna].fillna("").str.casefold()
        duplicadas = int(clave.duplicated().sum())
        if duplicadas:
            issues.append(Issue("—", "duplicado", duplicadas, "Filas duplicadas eliminadas"))
            trabajo = trabajo[~clave.duplicated()]

    if "fecha" in trabajo.columns:
        trabajo = trabajo.sort_values("fecha").reset_index(drop=True)

    negativos = int((trabajo["importe"] < 0).sum())
    if negativos:
        issues.append(
            Issue("importe", "negativo", negativos, "Importes negativos (posibles devoluciones)")
        )

    return CleanResult(
        df=trabajo,
        issues=issues,
        filas_entrada=filas_entrada,
        filas_salida=len(trabajo),
    )
