"""Genera ventas inventadas de una tienda (con suciedad realista) en datos/ventas.xlsx."""
from pathlib import Path
import numpy as np
import pandas as pd

BASE = Path(__file__).parent
RUTA = BASE / "datos" / "ventas.xlsx"
RUTA.parent.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(42)
tiendas = ["Terrassa", "Sabadell", "Barcelona"]
precios = {
    "Camiseta": 15.0, "Sudadera": 35.0, "Gorra": 12.0,
    "Pantalón": 30.0, "Zapatillas": 60.0, "Mochila": 25.0,
}
fechas = pd.date_range("2026-01-01", "2026-06-30")
n = 1500

df = pd.DataFrame({
    "ticket": np.arange(10001, 10001 + n),
    "fecha": rng.choice(fechas, n),
    "tienda": rng.choice(tiendas, n),
    "producto": rng.choice(list(precios), n),
    "unidades": rng.integers(1, 6, n),
})
df["precio_unitario"] = df["producto"].map(precios)
df["importe"] = df["unidades"] * df["precio_unitario"]

# Suciedad realista: tiendas mal escritas e importes vacíos
idx = rng.choice(df.index, size=int(n * 0.02), replace=False)
df.loc[idx, "tienda"] = df.loc[idx, "tienda"].str.lower() + " "
idx = rng.choice(df.index, size=int(n * 0.01), replace=False)
df.loc[idx, "importe"] = np.nan

# Duplicados exactos
df = pd.concat([df, df.sample(n=int(n * 0.01), random_state=42)], ignore_index=True)

df.sort_values("fecha").to_excel(RUTA, index=False)
print(f"Filas escritas: {len(df)} en {RUTA}")
