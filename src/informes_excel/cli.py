"""Interfaz de línea de comandos."""

from __future__ import annotations

from pathlib import Path
from typing import Annotated

import typer
from rich.console import Console
from rich.table import Table

from .cleaner import CleanResult, ColumnasError, limpiar
from .config import ConfigError, ReportConfig
from .loader import leer_tabla
from .report import construir_informe, guardar_informe
from .sample import escribir_csv_demo

app = typer.Typer(
    help="Genera informes Excel profesionales desde un CSV en un solo comando.",
    add_completion=False,
    no_args_is_help=True,
)
console = Console()


def _procesar(cfg: ReportConfig) -> CleanResult:
    df = leer_tabla(cfg.ruta_fuente(), cfg.encoding, cfg.separador)
    return limpiar(df, cfg.columnas, deduplicar=cfg.deduplicar)


def _resumen(res: CleanResult, ruta: Path | None = None) -> None:
    tabla = Table(title="Resultado", show_header=False, box=None)
    tabla.add_row("Filas leídas", f"{res.filas_entrada:,}".replace(",", "."))
    tabla.add_row("Filas válidas", f"{res.filas_salida:,}".replace(",", "."))
    tabla.add_row("Descartadas", f"{res.descartadas:,}".replace(",", "."))
    tabla.add_row("Incidencias", str(len(res.issues)))
    console.print(tabla)

    if res.issues:
        detalle = Table(title="Incidencias detectadas")
        detalle.add_column("Columna")
        detalle.add_column("Tipo")
        detalle.add_column("Filas", justify="right")
        detalle.add_column("Detalle")
        for issue in res.issues:
            detalle.add_row(issue.columna, issue.tipo, str(issue.filas), issue.detalle)
        console.print(detalle)

    if ruta is not None:
        console.print(f"[bold green]Informe guardado:[/] {ruta}")


def _ejecutar(cfg: ReportConfig, escribir: bool = True) -> None:
    res = _procesar(cfg)
    if res.df.empty:
        console.print("[bold red]No quedan filas válidas.[/] Revisa el fichero de datos.")
        raise typer.Exit(code=1)
    ruta = None
    if escribir:
        wb = construir_informe(res, cfg)
        ruta = guardar_informe(wb, cfg.ruta_salida())
    _resumen(res, ruta)


@app.command()
def demo(
    destino: Annotated[
        Path,
        typer.Option("--destino", "-d", help="Carpeta donde crear los ficheros de ejemplo."),
    ] = Path("demo"),
    filas: Annotated[int, typer.Option("--filas", "-n", help="Número de ventas ficticias.")] = 800,
) -> None:
    """Genera datos de ejemplo y un informe completo para ver cómo queda."""
    destino = destino.resolve()
    destino.mkdir(parents=True, exist_ok=True)
    csv = escribir_csv_demo(destino / "ventas_demo.csv", n=filas)
    console.print(f"[cyan]Datos de ejemplo:[/] {csv}")

    cfg = ReportConfig(
        titulo="Informe de ventas · DEMO",
        empresa="Distribuciones Ejemplo S.L.",
        autor="informes-excel",
        salida="informe_demo.xlsx",
        fuente=str(csv),
        columnas={
            "fecha": "fecha",
            "importe": "importe",
            "unidades": "unidades",
            "cliente": "cliente",
            "categoria": "categoria",
            "provincia": "provincia",
        },
        base_dir=destino,
    )
    _ejecutar(cfg)


@app.command()
def generar(
    config: Annotated[Path, typer.Argument(help="Ruta al fichero de configuración .toml.")],
) -> None:
    """Genera el informe definido en un fichero de configuración."""
    try:
        cfg = ReportConfig.desde_toml(config)
    except ConfigError as exc:
        console.print(f"[bold red]Configuración no válida:[/] {exc}")
        raise typer.Exit(code=1) from exc
    try:
        _ejecutar(cfg)
    except (ColumnasError, FileNotFoundError) as exc:
        console.print(f"[bold red]Error:[/] {exc}")
        raise typer.Exit(code=1) from exc


@app.command()
def validar(
    config: Annotated[Path, typer.Argument(help="Ruta al fichero de configuración .toml.")],
) -> None:
    """Comprueba los datos y muestra las incidencias sin generar el Excel."""
    try:
        cfg = ReportConfig.desde_toml(config)
        _ejecutar(cfg, escribir=False)
    except (ConfigError, ColumnasError, FileNotFoundError) as exc:
        console.print(f"[bold red]Error:[/] {exc}")
        raise typer.Exit(code=1) from exc


if __name__ == "__main__":
    app()
