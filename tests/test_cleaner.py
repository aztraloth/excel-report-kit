from __future__ import annotations

import pandas as pd
import pytest

from informes_excel.cleaner import ColumnasError, limpiar, parse_fecha, parse_numero


@pytest.mark.parametrize(
    ("entrada", "esperado"),
    [
        ("1.234,56 €", 1234.56),
        ("1234.56", 1234.56),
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
def test_parse_numero(entrada, esperado):
    assert parse_numero(entrada) == esperado


@pytest.mark.parametrize(
    ("entrada", "esperado"),
    [
        ("12/03/2025", "2025-03-12"),
        ("2025-03-12", "2025-03-12"),
        ("12-ene-2025", "2025-01-12"),
        ("1 de febrero de 2025", None),
        ("basura", None),
        ("", None),
    ],
)
def test_parse_fecha(entrada, esperado):
    resultado = parse_fecha(entrada)
    if esperado is None:
        assert pd.isna(resultado)
    else:
        assert resultado.strftime("%Y-%m-%d") == esperado


def test_limpiar_normaliza_y_deduplica():
    df = pd.DataFrame(
        {
            "f": ["01/02/2025", "02/02/2025", "02/02/2025", "", "03/02/2025"],
            "imp": ["10,5 €", "20", "20", "N/A", "30"],
            "cli": [" ACME ", "acme", "ACME", "Otro", "Beta"],
        }
    )
    res = limpiar(df, {"fecha": "f", "importe": "imp", "cliente": "cli"})

    assert res.filas_entrada == 5
    assert res.filas_salida == 3
    assert res.descartadas == 2
    assert str(res.df["fecha"].dtype).startswith("datetime64")
    assert res.df["importe"].tolist() == [10.5, 20.0, 30.0]
    assert res.df["cliente"].tolist() == ["ACME", "ACME", "Beta"]
    assert any(issue.tipo == "duplicado" for issue in res.issues)


def test_limpiar_avisa_de_columnas_faltantes():
    df = pd.DataFrame({"importe": ["1"]})
    with pytest.raises(ColumnasError):
        limpiar(df, {"importe": "importe", "cliente": "no_existe"})


def test_importe_es_obligatorio():
    df = pd.DataFrame({"cliente": ["a"]})
    with pytest.raises(ColumnasError):
        limpiar(df, {"cliente": "cliente"})
