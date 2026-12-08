"""Configuración de un informe, leída desde un fichero TOML."""

from __future__ import annotations

import tomllib
from dataclasses import dataclass, field
from pathlib import Path

# Roles que el motor sabe interpretar. El nombre del rol es fijo;
# la columna de origen la decide el usuario en la sección [columnas].
ROLES = ("fecha", "importe", "unidades", "cliente", "categoria", "provincia")

ROL_OBLIGATORIO = "importe"


class ConfigError(ValueError):
    """La configuración no es válida o le falta información."""


@dataclass
class ReportConfig:
    """Todo lo necesario para construir un informe."""

    titulo: str = "Informe"
    empresa: str = ""
    autor: str = ""
    moneda: str = "EUR"
    salida: str = "informe.xlsx"
    fuente: str = ""
    encoding: str = "utf-8"
    separador: str = "auto"
    columnas: dict[str, str] = field(default_factory=dict)
    deduplicar: bool = True
    top_clientes: int = 10
    base_dir: Path = field(default_factory=Path.cwd)

    def validar(self) -> None:
        if not self.fuente:
            raise ConfigError("Falta 'datos.fuente' en la configuración.")
        if not self.columnas:
            raise ConfigError("Falta la sección [columnas] en la configuración.")
        desconocidos = sorted(set(self.columnas) - set(ROLES))
        if desconocidos:
            raise ConfigError(
                f"Roles desconocidos en [columnas]: {desconocidos}. "
                f"Los válidos son: {list(ROLES)}."
            )
        if ROL_OBLIGATORIO not in self.columnas:
            raise ConfigError("La columna 'importe' es obligatoria en [columnas].")
        if self.top_clientes < 1:
            raise ConfigError("'graficos.top_clientes' debe ser mayor que 0.")

    def ruta_fuente(self) -> Path:
        """Devuelve la ruta del fichero de datos, relativa al config si hace falta."""
        ruta = Path(self.fuente)
        if ruta.is_absolute():
            return ruta
        return (self.base_dir / ruta).resolve()

    def ruta_salida(self) -> Path:
        ruta = Path(self.salida)
        if ruta.is_absolute():
            return ruta
        return (self.base_dir / ruta).resolve()

    @classmethod
    def desde_toml(cls, ruta: str | Path) -> ReportConfig:
        ruta = Path(ruta)
        try:
            datos = tomllib.loads(ruta.read_text(encoding="utf-8"))
        except FileNotFoundError as exc:
            raise ConfigError(f"No existe el fichero de configuración: {ruta}") from exc
        except tomllib.TOMLDecodeError as exc:
            raise ConfigError(f"El TOML no es válido: {exc}") from exc

        informe = datos.get("informe", {})
        fuente = datos.get("datos", {})
        limpieza = datos.get("limpieza", {})
        graficos = datos.get("graficos", {})
        columnas = {
            str(rol).strip().lower(): str(col).strip()
            for rol, col in datos.get("columnas", {}).items()
        }

        cfg = cls(
            titulo=str(informe.get("titulo", "Informe")),
            empresa=str(informe.get("empresa", "")),
            autor=str(informe.get("autor", "")),
            moneda=str(informe.get("moneda", "EUR")),
            salida=str(informe.get("salida", "informe.xlsx")),
            fuente=str(fuente.get("fuente", "")),
            encoding=str(fuente.get("encoding", "utf-8")),
            separador=str(fuente.get("separador", "auto")),
            columnas=columnas,
            deduplicar=bool(limpieza.get("deduplicar", True)),
            top_clientes=int(graficos.get("top_clientes", 10)),
            base_dir=ruta.resolve().parent,
        )
        cfg.validar()
        return cfg
