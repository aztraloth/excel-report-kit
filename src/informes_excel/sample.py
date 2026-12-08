"""Generador de datos de demostración con el "desorden" típico de un CSV real."""

from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

CLIENTES = [
    "Ferretería El Tornillo",
    "Suministros Bravo",
    "Talleres Márquez",
    "Construcciones Delta",
    "Grupo Aldaba",
    "Instalaciones Ruiz",
    "Materiales Norte",
    "Electricidad Vega",
    "Reformas Casanova",
    "Almacenes Pinar",
    "Fontanería Solís",
    "Obras y Proyectos Leal",
    "Distribuciones Hera",
    "Carpintería Molina",
    "Pinturas Alameda",
    "Mantenimientos Ortiz",
    "Bricolaje Sur",
    "Cerámicas Duero",
    "Montajes Técnicos Sanz",
    "Logística Ribera",
    "Climatización Prisma",
    "Hermanos Cuesta",
    "Proveedora Levante",
    "Estructuras Andrade",
]

CATEGORIAS = {
    "Herramientas": (6.0, 48.0),
    "Material eléctrico": (3.5, 29.0),
    "Fontanería": (4.0, 35.0),
    "Pintura": (8.0, 42.0),
    "Cerámica": (12.0, 65.0),
    "Tornillería": (0.8, 6.5),
}

PROVINCIAS = [
    "Madrid", "Barcelona", "Valencia", "Sevilla", "Bilbao",
    "Zaragoza", "Málaga", "Murcia", "Valladolid", "A Coruña",
]


def generar_ventas(n: int = 800, semilla: int = 7, anio: int = 2025) -> pd.DataFrame:
    """Devuelve un DataFrame limpio con ventas ficticias pero realistas."""
    rng = random.Random(semilla)
    inicio = date(anio, 1, 1)
    filas = []
    for _ in range(n):
        categoria = rng.choice(list(CATEGORIAS))
        minimo, maximo = CATEGORIAS[categoria]
        unidades = rng.randint(1, 40)
        precio = round(rng.uniform(minimo, maximo), 2)
        filas.append(
            {
                "fecha": inicio + timedelta(days=rng.randrange(365)),
                "cliente": rng.choice(CLIENTES),
                "categoria": categoria,
                "provincia": rng.choice(PROVINCIAS),
                "unidades": unidades,
                "importe": round(unidades * precio, 2),
            }
        )
    return pd.DataFrame(filas)


def _euros(valor: float) -> str:
    texto = f"{valor:,.2f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".") + " €"


def escribir_csv_demo(ruta: str | Path, n: int = 800, semilla: int = 7) -> Path:
    """Escribe un CSV con formato español y algo de suciedad a propósito."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)

    df = generar_ventas(n=n, semilla=semilla)
    rng = random.Random(semilla + 1)
    filas = []
    for _, fila in df.iterrows():
        filas.append(
            {
                "fecha": fila["fecha"].strftime("%d/%m/%Y"),
                "cliente": fila["cliente"],
                "categoria": fila["categoria"],
                "provincia": fila["provincia"],
                "unidades": str(fila["unidades"]),
                "importe": _euros(float(fila["importe"])),
            }
        )

    # Suciedad realista: espacios de más, importes ilegibles, fechas vacías y duplicados.
    for _ in range(10):
        indice = rng.randrange(len(filas))
        filas[indice]["cliente"] = "  " + filas[indice]["cliente"].upper() + " "
    for _ in range(6):
        filas[rng.randrange(len(filas))]["importe"] = "N/A"
    for _ in range(4):
        filas[rng.randrange(len(filas))]["fecha"] = ""
    for _ in range(12):
        filas.append(dict(filas[rng.randrange(len(filas))]))

    rng.shuffle(filas)
    pd.DataFrame(filas).to_csv(ruta, sep=";", index=False, encoding="utf-8")
    return ruta
