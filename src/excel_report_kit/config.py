"""Report configuration, read from a TOML file."""

from __future__ import annotations

import tomllib
from dataclasses import dataclass, field
from pathlib import Path

# Roles the engine understands. The role name is fixed; the source column
# is chosen by the user in the [columns] section.
ROLES = ("date", "amount", "units", "client", "category", "region")

REQUIRED_ROLE = "amount"


class ConfigError(ValueError):
    """The configuration is invalid or incomplete."""


@dataclass
class ReportConfig:
    """Everything needed to build a report."""

    title: str = "Report"
    company: str = ""
    author: str = ""
    currency: str = "EUR"
    output: str = "report.xlsx"
    source: str = ""
    encoding: str = "utf-8"
    separator: str = "auto"
    columns: dict[str, str] = field(default_factory=dict)
    deduplicate: bool = True
    top_clients: int = 10
    base_dir: Path = field(default_factory=Path.cwd)

    def validate(self) -> None:
        if not self.source:
            raise ConfigError("Missing 'data.source' in the configuration.")
        if not self.columns:
            raise ConfigError("Missing the [columns] section in the configuration.")
        unknown = sorted(set(self.columns) - set(ROLES))
        if unknown:
            raise ConfigError(
                f"Unknown roles in [columns]: {unknown}. Valid roles: {list(ROLES)}."
            )
        if REQUIRED_ROLE not in self.columns:
            raise ConfigError("The 'amount' column is required in [columns].")
        if self.top_clients < 1:
            raise ConfigError("'charts.top_clients' must be greater than 0.")

    def source_path(self) -> Path:
        """Return the data file path, resolved against the config file if needed."""
        path = Path(self.source)
        if path.is_absolute():
            return path
        return (self.base_dir / path).resolve()

    def output_path(self) -> Path:
        path = Path(self.output)
        if path.is_absolute():
            return path
        return (self.base_dir / path).resolve()

    @classmethod
    def from_toml(cls, path: str | Path) -> ReportConfig:
        path = Path(path)
        try:
            data = tomllib.loads(path.read_text(encoding="utf-8"))
        except FileNotFoundError as exc:
            raise ConfigError(f"Configuration file not found: {path}") from exc
        except tomllib.TOMLDecodeError as exc:
            raise ConfigError(f"Invalid TOML: {exc}") from exc

        report = data.get("report", {})
        source = data.get("data", {})
        cleaning = data.get("cleaning", {})
        charts = data.get("charts", {})
        columns = {
            str(role).strip().lower(): str(column).strip()
            for role, column in data.get("columns", {}).items()
        }

        cfg = cls(
            title=str(report.get("title", "Report")),
            company=str(report.get("company", "")),
            author=str(report.get("author", "")),
            currency=str(report.get("currency", "EUR")),
            output=str(report.get("output", "report.xlsx")),
            source=str(source.get("source", "")),
            encoding=str(source.get("encoding", "utf-8")),
            separator=str(source.get("separator", "auto")),
            columns=columns,
            deduplicate=bool(cleaning.get("deduplicate", True)),
            top_clients=int(charts.get("top_clients", 10)),
            base_dir=path.resolve().parent,
        )
        cfg.validate()
        return cfg
