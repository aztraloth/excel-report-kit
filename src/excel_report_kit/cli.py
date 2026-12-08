"""Command line interface."""

from __future__ import annotations

from pathlib import Path
from typing import Annotated

import typer
from rich.console import Console
from rich.table import Table

from .cleaner import CleanResult, ColumnError, clean
from .config import ConfigError, ReportConfig
from .loader import read_table
from .report import build_report, save_report
from .sample import write_demo_csv

app = typer.Typer(
    help="Turn a messy CSV into a professional Excel report with one command.",
    add_completion=False,
    no_args_is_help=True,
)
console = Console()


def _process(cfg: ReportConfig) -> CleanResult:
    df = read_table(cfg.source_path(), cfg.encoding, cfg.separator)
    return clean(df, cfg.columns, deduplicate=cfg.deduplicate)


def _print_result(res: CleanResult, path: Path | None = None) -> None:
    table = Table(title="Result", show_header=False, box=None)
    table.add_row("Rows read", f"{res.rows_in:,}")
    table.add_row("Valid rows", f"{res.rows_out:,}")
    table.add_row("Dropped", f"{res.dropped:,}")
    table.add_row("Issues", str(len(res.issues)))
    console.print(table)

    if res.issues:
        details = Table(title="Issues found")
        details.add_column("Column")
        details.add_column("Type")
        details.add_column("Rows", justify="right")
        details.add_column("Detail")
        for issue in res.issues:
            details.add_row(issue.column, issue.kind, str(issue.rows), issue.detail)
        console.print(details)

    if path is not None:
        console.print(f"[bold green]Report saved:[/] {path}")


def _run(cfg: ReportConfig, write: bool = True) -> None:
    res = _process(cfg)
    if res.df.empty:
        console.print("[bold red]No valid rows left.[/] Check the data file.")
        raise typer.Exit(code=1)
    path = None
    if write:
        wb = build_report(res, cfg)
        path = save_report(wb, cfg.output_path())
    _print_result(res, path)


@app.command()
def demo(
    destination: Annotated[
        Path,
        typer.Option("--destination", "-d", help="Folder where the sample files are created."),
    ] = Path("demo"),
    rows: Annotated[int, typer.Option("--rows", "-n", help="Number of fake sales.")] = 800,
) -> None:
    """Generate sample data and a full report so you can see the output."""
    destination = destination.resolve()
    destination.mkdir(parents=True, exist_ok=True)
    csv_path = write_demo_csv(destination / "sales_demo.csv", n=rows)
    console.print(f"[cyan]Sample data:[/] {csv_path}")

    cfg = ReportConfig(
        title="Sales report · DEMO",
        company="Example Distribution Ltd.",
        author="excel-report-kit",
        output="report_demo.xlsx",
        source=str(csv_path),
        columns={
            "date": "date",
            "amount": "amount",
            "units": "units",
            "client": "client",
            "category": "category",
            "region": "region",
        },
        base_dir=destination,
    )
    _run(cfg)


@app.command()
def generate(
    config: Annotated[Path, typer.Argument(help="Path to the .toml configuration file.")],
) -> None:
    """Build the report defined in a configuration file."""
    try:
        cfg = ReportConfig.from_toml(config)
    except ConfigError as exc:
        console.print(f"[bold red]Invalid configuration:[/] {exc}")
        raise typer.Exit(code=1) from exc
    try:
        _run(cfg)
    except (ColumnError, FileNotFoundError) as exc:
        console.print(f"[bold red]Error:[/] {exc}")
        raise typer.Exit(code=1) from exc


@app.command()
def validate(
    config: Annotated[Path, typer.Argument(help="Path to the .toml configuration file.")],
) -> None:
    """Check the data and show the issues without building the Excel file."""
    try:
        cfg = ReportConfig.from_toml(config)
        _run(cfg, write=False)
    except (ConfigError, ColumnError, FileNotFoundError) as exc:
        console.print(f"[bold red]Error:[/] {exc}")
        raise typer.Exit(code=1) from exc


if __name__ == "__main__":
    app()
