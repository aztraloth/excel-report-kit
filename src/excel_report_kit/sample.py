"""Demo data generator, with the usual mess of a real-world CSV."""

from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

CLIENTS = [
    "El Tornillo Hardware",
    "Bravo Supplies",
    "Marquez Workshops",
    "Delta Construction",
    "Aldaba Group",
    "Ruiz Installations",
    "North Materials",
    "Vega Electric",
    "Casanova Renovations",
    "Pinar Warehouses",
    "Solis Plumbing",
    "Leal Works and Projects",
    "Hera Distribution",
    "Molina Carpentry",
    "Alameda Paints",
    "Ortiz Maintenance",
    "Sur DIY",
    "Duero Ceramics",
    "Sanz Technical Assembly",
    "Ribera Logistics",
    "Prisma Climate",
    "Cuesta Brothers",
    "Levante Suppliers",
    "Andrade Structures",
]

CATEGORIES = {
    "Tools": (6.0, 48.0),
    "Electrical": (3.5, 29.0),
    "Plumbing": (4.0, 35.0),
    "Paint": (8.0, 42.0),
    "Ceramics": (12.0, 65.0),
    "Fasteners": (0.8, 6.5),
}

REGIONS = [
    "Madrid",
    "Barcelona",
    "Valencia",
    "Seville",
    "Bilbao",
    "Zaragoza",
    "Malaga",
    "Murcia",
    "Valladolid",
    "A Coruna",
]


def generate_sales(n: int = 800, seed: int = 7, year: int = 2025) -> pd.DataFrame:
    """Return a clean DataFrame with realistic but fake sales."""
    rng = random.Random(seed)
    start = date(year, 1, 1)
    rows = []
    for _ in range(n):
        category = rng.choice(list(CATEGORIES))
        minimum, maximum = CATEGORIES[category]
        units = rng.randint(1, 40)
        price = round(rng.uniform(minimum, maximum), 2)
        rows.append(
            {
                "date": start + timedelta(days=rng.randrange(365)),
                "client": rng.choice(CLIENTS),
                "category": category,
                "region": rng.choice(REGIONS),
                "units": units,
                "amount": round(units * price, 2),
            }
        )
    return pd.DataFrame(rows)


def _euros(value: float) -> str:
    text = f"{value:,.2f}"
    return text.replace(",", "X").replace(".", ",").replace("X", ".") + " €"


def write_demo_csv(path: str | Path, n: int = 800, seed: int = 7) -> Path:
    """Write a CSV with European formatting and some deliberate dirt."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    df = generate_sales(n=n, seed=seed)
    rng = random.Random(seed + 1)
    rows = []
    for _, row in df.iterrows():
        rows.append(
            {
                "date": row["date"].strftime("%d/%m/%Y"),
                "client": row["client"],
                "category": row["category"],
                "region": row["region"],
                "units": str(row["units"]),
                "amount": _euros(float(row["amount"])),
            }
        )

    # Realistic dirt: extra spaces, unreadable amounts, empty dates and duplicates.
    for _ in range(10):
        index = rng.randrange(len(rows))
        rows[index]["client"] = "  " + rows[index]["client"].upper() + " "
    for _ in range(6):
        rows[rng.randrange(len(rows))]["amount"] = "N/A"
    for _ in range(4):
        rows[rng.randrange(len(rows))]["date"] = ""
    for _ in range(12):
        rows.append(dict(rows[rng.randrange(len(rows))]))

    rng.shuffle(rows)
    pd.DataFrame(rows).to_csv(path, sep=";", index=False, encoding="utf-8")
    return path
