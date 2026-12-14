from pathlib import Path
import re
import pandas as pd

DATA = Path(__file__).resolve().parent / "data"
ARENA_FILE = DATA / "Arena_noviembre_2026.xlsx"
LOGS_FILE = DATA / "logs_noviembre_2026.xlsx"

def normalizar_id(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    if value.lower() in {"", "nan", "none", "nat"}:
        return ""
    # Corrige IDs numéricos leídos de Excel como "3681311.0".
    return re.sub(r"\.0$", "", value)

arena = pd.read_excel(
    ARENA_FILE, sheet_name="Arena_noviembre_2026", dtype="string"
)
logs = pd.read_excel(
    LOGS_FILE, sheet_name="logs", dtype="string"
)

arena.columns = arena.columns.astype(str).str.strip()
logs.columns = logs.columns.astype(str).str.strip()

for frame, column in [(arena, "IdLead"), (logs, "IdWs")]:
    if column not in frame.columns:
        raise ValueError(f"No se encontró la columna {column!r}")

arena["key"] = arena["IdLead"].map(normalizar_id)
logs["key"] = logs["IdWs"].map(normalizar_id)

arena_keys = set(arena.loc[arena["key"] != "", "key"])
logs_keys = set(logs.loc[logs["key"] != "", "key"])
matched = arena_keys & logs_keys

print(f"Filas Arena: {len(arena):,}")
print(f"Filas LOGS: {len(logs):,}")
print(f"IdLead distintos no vacíos en Arena: {len(arena_keys):,}")
print(f"IdWs distintos no vacíos en LOGS: {len(logs_keys):,}")
print(f"IDs coincidentes: {len(matched):,}")
print(f"% IDs de LOGS encontrados en Arena: "
      f"{100 * len(matched) / max(1, len(logs_keys)):.1f}%")

print("\nArena: columnas disponibles para fechas y venta")
print([c for c in ["Date", "DateSale", "sale", "IdSale", "Campaign"]
       if c in arena.columns])

print("\nFilas Arena con venta y DateSale informada:")
if {"sale", "DateSale"}.issubset(arena.columns):
    sale = arena["sale"].str.strip().str.lower().eq("si")
    date_sale = pd.to_datetime(arena["DateSale"], errors="coerce")
    print(f"Ventas marcadas 'si': {int(sale.sum()):,}")
    print(f"De ellas, con DateSale interpretable: "
          f"{int((sale & date_sale.notna()).sum()):,}")
    print(f"Rango DateSale: {date_sale.min()} → {date_sale.max()}")

print("\nIDs de LOGS sin coincidencia en Arena (muestra):")
print(sorted(logs_keys - arena_keys)[:20])

