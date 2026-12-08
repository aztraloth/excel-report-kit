"""Turn a messy CSV or Excel file into a professional Excel report.

Quick start::

    from excel_report_kit import ReportConfig, read_table, clean, build_report

    cfg = ReportConfig.from_toml("config.toml")
    df = read_table(cfg.source_path(), cfg.encoding, cfg.separator)
    result = clean(df, cfg.columns, deduplicate=cfg.deduplicate)
    wb = build_report(result, cfg)
"""

from .cleaner import CleanResult, Issue, clean, parse_date, parse_number
from .config import ConfigError, ReportConfig
from .loader import read_table
from .report import build_report, save_report

__version__ = "0.1.0"

__all__ = [
    "CleanResult",
    "ConfigError",
    "Issue",
    "ReportConfig",
    "__version__",
    "build_report",
    "clean",
    "parse_date",
    "parse_number",
    "read_table",
    "save_report",
]
