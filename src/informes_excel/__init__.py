"""Genera informes Excel profesionales a partir de un CSV o Excel.

Uso rápido::

    from informes_excel import ReportConfig, leer_tabla, limpiar, construir_informe

    cfg = ReportConfig.desde_toml("config.toml")
    df = leer_tabla(cfg.ruta_fuente(), cfg.encoding, cfg.separador)
    resultado = limpiar(df, cfg.columnas, deduplicar=cfg.deduplicar)
    wb = construir_informe(resultado, cfg)
"""

from .cleaner import CleanResult, Issue, limpiar, parse_fecha, parse_numero
from .config import ConfigError, ReportConfig
from .loader import leer_tabla
from .report import construir_informe, guardar_informe

__version__ = "0.1.0"

__all__ = [
    "CleanResult",
    "ConfigError",
    "Issue",
    "ReportConfig",
    "__version__",
    "construir_informe",
    "guardar_informe",
    "leer_tabla",
    "limpiar",
    "parse_fecha",
    "parse_numero",
]
