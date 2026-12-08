from __future__ import annotations

import pandas as pd
import pytest
from openpyxl import load_workbook

from informes_excel.cleaner import limpiar
from informes_excel.config import ReportConfig
from informes_excel.loader import leer_tabla
from informes_excel.report import construir_informe, guardar_informe

HOJAS_ESPERADAS = {"Portada", "Resumen", "Detalle", "Calidad de datos", "Datos de gráficos"}


@pytest.fixture()
def resultado():
    df = pd.DataFrame(
        {
            "fecha": ["05/01/2025", "12/01/2025", "20/02/2025", "03/03/2025", "15/03/2025"],
            "cliente": ["ACME", "ACME", "Beta", "Gamma", "Beta"],
            "categoria": ["A", "B", "A", "B", "A"],
            "provincia": ["Madrid", "Madrid", "Sevilla", "Madrid", "Sevilla"],
            "unidades": ["2", "5", "1", "10", "3"],
            "importe": ["100,50 €", "250", "80", "400", "120,25"],
        }
    )
    return limpiar(
        df,
        {
            "fecha": "fecha",
            "cliente": "cliente",
            "categoria": "categoria",
            "provincia": "provincia",
            "unidades": "unidades",
            "importe": "importe",
        },
    )


def _config(tmp_path) -> ReportConfig:
    return ReportConfig(
        titulo="Informe de prueba",
        empresa="Empresa de prueba",
        salida="informe.xlsx",
        fuente="datos.csv",
        columnas={"fecha": "fecha", "importe": "importe"},
        base_dir=tmp_path,
    )


def test_construir_informe_crea_todas_las_hojas(tmp_path, resultado):
    wb = construir_informe(resultado, _config(tmp_path))
    ruta = guardar_informe(wb, tmp_path / "informe.xlsx")

    assert ruta.exists()
    libro = load_workbook(ruta)
    assert HOJAS_ESPERADAS.issubset(set(libro.sheetnames))
    assert libro["Resumen"]["A3"].value == "Importe total"
    assert len(libro["Resumen"]._charts) >= 1


def test_detalle_tiene_autofiltro(tmp_path, resultado):
    wb = construir_informe(resultado, _config(tmp_path))
    hoja = wb["Detalle"]
    assert len(hoja.tables) == 1


def test_informe_vacio_falla(tmp_path):
    df = pd.DataFrame({"importe": ["N/A"], "fecha": [""]})
    res = limpiar(df, {"importe": "importe", "fecha": "fecha"})
    with pytest.raises(ValueError):
        construir_informe(res, _config(tmp_path))


def test_leer_csv_con_bom_y_punto_y_coma(tmp_path):
    ruta = tmp_path / "datos.csv"
    ruta.write_text("\ufefffecha;importe\n01/02/2025;10,5\n", encoding="utf-8")
    df = leer_tabla(ruta)
    assert list(df.columns) == ["fecha", "importe"]
    assert df.iloc[0]["importe"] == "10,5"
