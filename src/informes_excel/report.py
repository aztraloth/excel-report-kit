"""Construcción del libro Excel: portada, resumen con gráficos, detalle y calidad."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

from .cleaner import CleanResult
from .config import ReportConfig

AZUL = "1F3864"
AZUL_MEDIO = "2F5597"
AZUL_CLARO = "D9E2F3"
GRIS_TEXTO = "808080"
GRIS_LINEA = "D9D9D9"
BLANCO = "FFFFFF"
ROJO = "C00000"
AMBAR = "BF8F00"

NOMBRES = {
    "fecha": "Fecha",
    "cliente": "Cliente",
    "categoria": "Categoría",
    "provincia": "Provincia",
    "unidades": "Unidades",
    "importe": "Importe",
}

SIMBOLOS = {"EUR": "€", "USD": "$", "GBP": "£", "MXN": "$", "ARS": "$", "COP": "$"}


def _simbolo(cfg: ReportConfig) -> str:
    return SIMBOLOS.get(cfg.moneda.upper(), cfg.moneda)


def _formato_moneda(cfg: ReportConfig) -> str:
    return f'#,##0.00 "{_simbolo(cfg)}"'


def _cabecera(ws, texto: str, ultima_col: int = 8) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ultima_col)
    celda = ws.cell(row=1, column=1, value=texto)
    celda.font = Font(size=16, bold=True, color=BLANCO)
    celda.fill = PatternFill("solid", fgColor=AZUL)
    celda.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32


def _tabla_estilizada(ws, ref: str, nombre: str) -> None:
    tabla = Table(displayName=nombre, ref=ref)
    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tabla)


def _autoajustar(ws, columnas: dict[str, int], minimo: int = 10, maximo: int = 45) -> None:
    for columna, ancho in columnas.items():
        ws.column_dimensions[columna].width = max(minimo, min(maximo, ancho))


def _portada(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> None:
    ws = wb.active
    ws.title = "Portada"
    ws.sheet_view.showGridLines = False

    for fila in range(1, 8):
        for columna in range(1, 9):
            ws.cell(row=fila, column=columna).fill = PatternFill("solid", fgColor=AZUL)

    for fila, alto in {1: 6, 2: 18, 3: 26, 4: 26, 5: 18, 6: 8}.items():
        ws.row_dimensions[fila].height = alto

    ws.merge_cells("B2:H3")
    titulo = ws["B2"]
    titulo.value = cfg.titulo
    titulo.font = Font(size=24, bold=True, color=BLANCO)
    titulo.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.merge_cells("B4:H5")
    empresa = ws["B4"]
    empresa.value = cfg.empresa or " "
    empresa.font = Font(size=13, color=AZUL_CLARO)
    empresa.alignment = Alignment(horizontal="left", vertical="center")

    df = res.df
    if "fecha" in df.columns and not df.empty:
        periodo = f"{df['fecha'].min():%d/%m/%Y} – {df['fecha'].max():%d/%m/%Y}"
    else:
        periodo = "—"

    datos = [
        ("Periodo", periodo),
        ("Líneas de datos", f"{res.filas_salida:,}".replace(",", ".")),
        ("Importe total", f"{df['importe'].sum():,.2f} {_simbolo(cfg)}".replace(",", "X").replace(".", ",").replace("X", ".")),
        ("Generado", date.today().strftime("%d/%m/%Y")),
        ("Autor", cfg.autor or "—"),
    ]
    for indice, (etiqueta, valor) in enumerate(datos):
        fila = 8 + indice * 2
        c_etiqueta = ws.cell(row=fila, column=2, value=etiqueta)
        c_etiqueta.font = Font(size=9, bold=True, color=GRIS_TEXTO)
        c_valor = ws.cell(row=fila + 1, column=2, value=valor)
        c_valor.font = Font(size=12, color="262626")

    ws.merge_cells("B18:H18")
    nota = ws["B18"]
    nota.value = "Generado automáticamente con informes-excel · github.com/aztraloth/informes-excel"
    nota.font = Font(size=8, italic=True, color=GRIS_TEXTO)

    for columna in ("A", "B", "C", "D", "E", "F", "G", "H"):
        ws.column_dimensions[columna].width = 14


def _kpis(ws, cfg: ReportConfig, res: CleanResult) -> None:
    df = res.df
    total = float(df["importe"].sum()) if not df.empty else 0.0
    lineas = len(df)
    ticket = total / lineas if lineas else 0.0
    moneda = _formato_moneda(cfg)

    kpis = [
        ("Importe total", total, moneda),
        ("Líneas", lineas, "#,##0"),
        ("Ticket medio", ticket, moneda),
    ]
    if "cliente" in df.columns:
        kpis.append(("Clientes únicos", int(df["cliente"].nunique()), "#,##0"))
    if "unidades" in df.columns:
        kpis.append(("Unidades", float(df["unidades"].sum()), "#,##0"))

    for indice, (etiqueta, valor, formato) in enumerate(kpis):
        columna = 1 + indice * 2
        celda_etiqueta = ws.cell(row=3, column=columna, value=etiqueta)
        celda_etiqueta.font = Font(size=9, bold=True, color=GRIS_TEXTO)
        celda_valor = ws.cell(row=4, column=columna, value=valor)
        celda_valor.font = Font(size=14, bold=True, color=AZUL)
        celda_valor.number_format = formato


def _bloque(ws, columna: int, titulo: str, etiqueta: str, datos: pd.DataFrame, fmt: str) -> int:
    """Escribe título, cabecera y filas. Devuelve el número de filas de datos."""
    ws.cell(row=1, column=columna, value=titulo).font = Font(size=11, bold=True, color=AZUL)
    ws.cell(row=2, column=columna, value=etiqueta).font = Font(size=9, bold=True, color=GRIS_TEXTO)
    ws.cell(row=2, column=columna + 1, value="Importe").font = Font(
        size=9, bold=True, color=GRIS_TEXTO
    )
    for desplazamiento, (_, fila) in enumerate(datos.iterrows()):
        ws.cell(row=3 + desplazamiento, column=columna, value=fila.iloc[0])
        valor = ws.cell(row=3 + desplazamiento, column=columna + 1, value=float(fila.iloc[1]))
        valor.number_format = fmt
    return len(datos)


def _agregados(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> dict[str, tuple]:
    """Hoja con los datos que alimentan los gráficos. Devuelve anclas y rangos."""
    ws = wb.create_sheet("Datos de gráficos")
    ws.sheet_view.showGridLines = False
    df = res.df
    moneda = _formato_moneda(cfg)
    salida: dict[str, tuple] = {}

    columnas = {get_column_letter(c): 26 for c in (1, 2, 4, 5, 7, 8, 10, 11)}
    _autoajustar(ws, columnas, minimo=14, maximo=30)

    if "cliente" in df.columns and not df.empty:
        top = (
            df.groupby("cliente", as_index=False)["importe"]
            .sum()
            .sort_values("importe", ascending=False)
            .head(cfg.top_clientes)
        )
        n = _bloque(ws, 1, f"Top {cfg.top_clientes} clientes", "Cliente", top, moneda)
        salida["clientes"] = (1, n)

    if "fecha" in df.columns and not df.empty:
        mensual = df.copy()
        mensual["mes"] = mensual["fecha"].dt.strftime("%m/%Y")
        serie = (
            mensual.groupby("mes", as_index=False)["importe"]
            .sum()
            .sort_values("mes")
        )
        n = _bloque(ws, 4, "Evolución mensual", "Mes", serie, moneda)
        salida["mensual"] = (4, n)

    if "categoria" in df.columns and not df.empty:
        por_categoria = (
            df.groupby("categoria", as_index=False)["importe"]
            .sum()
            .sort_values("importe", ascending=False)
        )
        n = _bloque(ws, 7, "Ventas por categoría", "Categoría", por_categoria, moneda)
        salida["categoria"] = (7, n)

    if "provincia" in df.columns and not df.empty:
        por_provincia = (
            df.groupby("provincia", as_index=False)["importe"]
            .sum()
            .sort_values("importe", ascending=False)
        )
        n = _bloque(ws, 10, "Ventas por provincia", "Provincia", por_provincia, moneda)
        salida["provincia"] = (10, n)

    return salida


def _grafico(ws_agregados, tipo: str, titulo: str, columna: int, filas: int):
    if tipo == "barras":
        grafico = BarChart()
        grafico.type = "bar"
    elif tipo == "lineas":
        grafico = LineChart()
    else:
        grafico = PieChart()

    grafico.title = titulo
    grafico.style = 10
    grafico.width = 18
    grafico.height = 9
    if tipo != "circulo":
        grafico.legend = None

    datos = Reference(ws_agregados, min_col=columna + 1, min_row=2, max_row=2 + filas)
    grafico.add_data(datos, titles_from_data=True)

    # Las categorías son texto: hay que declararlas como strRef, no numRef,
    # o Excel no pinta las etiquetas de los ejes.
    letra = get_column_letter(columna)
    referencia = f"'{ws_agregados.title}'!${letra}$3:${letra}${2 + filas}"
    for serie in grafico.ser:
        serie.cat = AxDataSource(strRef=StrRef(f=referencia))

    if tipo != "circulo":
        grafico.x_axis.delete = False
        grafico.y_axis.delete = False
        grafico.x_axis.majorTickMark = "out"
        grafico.y_axis.majorTickMark = "out"
        grafico.y_axis.numFmt = "#,##0"
        if tipo == "barras":
            grafico.x_axis.axPos = "l"
            grafico.y_axis.axPos = "b"
        else:
            grafico.x_axis.axPos = "b"
            grafico.y_axis.axPos = "l"

    return grafico


def _resumen(wb: Workbook, cfg: ReportConfig, res: CleanResult, agregados: dict) -> None:
    ws = wb.create_sheet("Resumen", 1)
    ws.sheet_view.showGridLines = False
    _cabecera(ws, "Resumen ejecutivo", ultima_col=17)

    for columna in range(1, 18):
        ws.column_dimensions[get_column_letter(columna)].width = 16

    _kpis(ws, cfg, res)

    ws_agregados = wb["Datos de gráficos"]
    posiciones = [(6, 1), (6, 10), (30, 1), (30, 10)]
    graficos = [
        ("barras", "Top clientes por importe", "clientes"),
        ("lineas", "Evolución mensual", "mensual"),
        ("circulo", "Reparto por categoría", "categoria"),
        ("barras", "Ventas por provincia", "provincia"),
    ]
    indice_posicion = 0
    for tipo, titulo, clave in graficos:
        if clave not in agregados:
            continue
        columna, filas = agregados[clave]
        grafico = _grafico(ws_agregados, tipo, titulo, columna, filas)
        fila, col = posiciones[indice_posicion]
        ws.add_chart(grafico, f"{get_column_letter(col)}{fila}")
        indice_posicion += 1


def _detalle(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> None:
    ws = wb.create_sheet("Detalle")
    df = res.df
    columnas = [col for col in df.columns if col in NOMBRES]
    moneda = _formato_moneda(cfg)

    ws.cell(row=1, column=1, value="Detalle de datos limpios").font = Font(
        size=13, bold=True, color=AZUL
    )
    ws.row_dimensions[1].height = 22

    for indice, columna in enumerate(columnas, start=1):
        celda = ws.cell(row=2, column=indice, value=NOMBRES[columna])
        celda.font = Font(bold=True, color=BLANCO)
        celda.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
        celda.alignment = Alignment(horizontal="center")

    for fila_idx, (_, fila) in enumerate(df.iterrows(), start=3):
        for col_idx, columna in enumerate(columnas, start=1):
            valor = fila[columna]
            celda = ws.cell(row=fila_idx, column=col_idx, value=valor)
            if columna == "fecha":
                celda.number_format = "DD/MM/YYYY"
            elif columna == "importe":
                celda.number_format = moneda
            elif columna == "unidades":
                celda.number_format = "#,##0"
            else:
                celda.alignment = Alignment(horizontal="left")

    ultima_fila = max(2, len(df) + 2)
    ultima_col = get_column_letter(len(columnas))
    _tabla_estilizada(ws, f"A2:{ultima_col}{ultima_fila}", "TablaDetalle")
    ws.freeze_panes = "A3"

    anchos = {"fecha": 12, "cliente": 32, "categoria": 20, "provincia": 16, "unidades": 11, "importe": 16}
    for indice, columna in enumerate(columnas, start=1):
        ws.column_dimensions[get_column_letter(indice)].width = anchos.get(columna, 16)

    if "importe" in columnas:
        col_importe = get_column_letter(columnas.index("importe") + 1)
        ws.conditional_formatting.add(
            f"{col_importe}3:{col_importe}{ultima_fila}",
            DataBarRule(start_type="min", end_type="max", color="5B9BD5"),
        )


def _calidad(wb: Workbook, cfg: ReportConfig, res: CleanResult) -> None:
    ws = wb.create_sheet("Calidad de datos")
    ws.sheet_view.showGridLines = False
    _cabecera(ws, "Calidad de los datos", ultima_col=5)

    resumen = [
        ("Filas en el fichero", res.filas_entrada),
        ("Filas válidas", res.filas_salida),
        ("Filas descartadas", res.descartadas),
        ("Incidencias", len(res.issues)),
    ]
    for indice, (etiqueta, valor) in enumerate(resumen):
        ws.cell(row=3 + indice, column=1, value=etiqueta).font = Font(size=9, bold=True, color=GRIS_TEXTO)
        celda = ws.cell(row=3 + indice, column=2, value=valor)
        celda.font = Font(size=12, bold=True, color=AZUL)
        celda.number_format = "#,##0"

    cabeceras = ["Columna", "Tipo", "Filas", "Detalle"]
    for indice, texto in enumerate(cabeceras, start=1):
        celda = ws.cell(row=10, column=indice, value=texto)
        celda.font = Font(bold=True, color=BLANCO)
        celda.fill = PatternFill("solid", fgColor=AZUL_MEDIO)

    if not res.issues:
        ws.cell(row=11, column=1, value="Sin incidencias detectadas.").font = Font(color="548235")
    else:
        for desplazamiento, issue in enumerate(res.issues):
            fila = 11 + desplazamiento
            ws.cell(row=fila, column=1, value=issue.columna)
            ws.cell(row=fila, column=2, value=issue.tipo)
            celda = ws.cell(row=fila, column=3, value=issue.filas)
            celda.number_format = "#,##0"
            ws.cell(row=fila, column=4, value=issue.detalle)
            color = ROJO if issue.tipo in ("formato", "descartada") else AMBAR
            ws.cell(row=fila, column=2).font = Font(color=color, bold=True)

    _autoajustar(
        ws,
        {"A": 14, "B": 14, "C": 10, "D": 48},
        minimo=10,
        maximo=60,
    )


def _ordenar_hojas(wb: Workbook) -> None:
    """Portada, resumen, detalle y calidad delante; los datos internos al final."""
    orden = ["Portada", "Resumen", "Detalle", "Calidad de datos", "Datos de gráficos"]
    wb._sheets = [wb[nombre] for nombre in orden if nombre in wb.sheetnames]


def _configurar_impresion(wb: Workbook) -> None:
    """Deja el libro listo para imprimir o exportar a PDF sin sorpresas."""
    for hoja in wb.worksheets:
        hoja.page_setup.orientation = "landscape"
        hoja.page_setup.paperSize = hoja.PAPERSIZE_A4
        hoja.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        hoja.page_setup.fitToWidth = 1
        hoja.page_setup.fitToHeight = 0
        hoja.print_options.horizontalCentered = True
        hoja.page_margins.left = 0.4
        hoja.page_margins.right = 0.4
        hoja.page_margins.top = 0.5
        hoja.page_margins.bottom = 0.5

    portada = wb["Portada"]
    portada.page_setup.orientation = "portrait"

    detalle = wb["Detalle"]
    detalle.print_title_rows = "2:2"


def construir_informe(res: CleanResult, cfg: ReportConfig) -> Workbook:
    """Crea el libro completo en memoria."""
    if res.df.empty:
        raise ValueError("No quedan filas válidas después de la limpieza.")

    wb = Workbook()
    wb.properties.title = cfg.titulo
    wb.properties.creator = cfg.autor or "informes-excel"
    wb.properties.description = "Informe generado automáticamente con informes-excel"

    _portada(wb, cfg, res)
    agregados = _agregados(wb, cfg, res)
    _resumen(wb, cfg, res, agregados)
    _detalle(wb, cfg, res)
    _calidad(wb, cfg, res)
    _ordenar_hojas(wb)
    _configurar_impresion(wb)

    wb.active = 0
    return wb


def guardar_informe(wb: Workbook, ruta: str | Path) -> Path:
    """Guarda el libro y devuelve la ruta absoluta."""
    ruta = Path(ruta).resolve()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta
