from pathlib import Path
import re
import pandas as pd

DATA = Path(__file__).resolve().parent / "data"
ARENA_FILE = DATA / "Arena_noviembre_2026.xlsx"
LOGS_FILE = DATA / "logs_noviembre_2026.xlsx"

def key_text(value):
    """Limpieza conservadora: conserva mayúsculas y estructura del ID."""
    if pd.isna(value):
        return ""
    value = str(value).strip().strip('"').strip("'")
    if value.lower() in {"", "nan", "none", "nat"}:
        return ""
    return re.sub(r"\.0$", "", value)

arena = pd.read_excel(
    ARENA_FILE, sheet_name="Arena_noviembre_2026", dtype="string"
)
logs = pd.read_excel(
    LOGS_FILE, sheet_name="logs", dtype="string"
)

arena.columns = arena.columns.astype(str).str.strip()
logs.columns = logs.columns.astype(str).str.strip()

for df, col in ((arena, "IdLead"), (logs, "IdWs")):
    if col not in df.columns:
        raise ValueError(f"No se encontró {col!r}. Columnas: {list(df.columns)}")

arena["key"] = arena["IdLead"].map(key_text)
logs["key"] = logs["IdWs"].map(key_text)

arena_keys = set(arena.loc[arena["key"] != "", "key"])
logs_keys = set(logs.loc[logs["key"] != "", "key"])
exact = arena_keys & logs_keys

# Diagnóstico solamente: mide si las diferencias de caja explican parte
# del no-cruce. No usar esta variante para unir hasta validar la semántica.
arena_fold = {x.casefold() for x in arena_keys}
logs_fold = {x.casefold() for x in logs_keys}
case_insensitive = arena_fold & logs_fold

print(f"Coincidencias exactas: {len(exact):,}")
print(f"Coincidencias ignorando mayúsculas/minúsculas "
      f"(solo diagnóstico): {len(case_insensitive):,}")
print(f"LOGS sin coincidencia exacta: {len(logs_keys - arena_keys):,}")
print("Ejemplos de claves LOGS sin coincidencia exacta:")
for value in sorted(logs_keys - arena_keys)[:15]:
    print(" ", repr(value))

print("\nDuplicados de clave:")
print(f"IdLead repetidos en filas de Arena: "
      f"{int(arena['key'].duplicated(keep=False).sum()):,}")
print(f"IdWs repetidos en filas de LOGS: "
      f"{int(logs['key'].duplicated(keep=False).sum()):,}")

if "ActivityId" in logs.columns:
    print("\nActividades distintas en LOGS:")
    print(logs["ActivityId"].value_counts(dropna=False).head(15).to_string())

if {"sale", "DateSale"}.issubset(arena.columns):
    is_sale = arena["sale"].str.strip().str.casefold().eq("si")
    date_sale = pd.to_datetime(arena["DateSale"], errors="coerce")
    print("\nFilas Arena marcadas como venta:")
    print(f"Con DateSale interpretable: {int((is_sale & date_sale.notna()).sum()):,}")
    print(f"Sin DateSale interpretable: {int((is_sale & date_sale.isna()).sum()):,}")

arena["key_fold"] = arena["key"].str.casefold()
logs["key_fold"] = logs["key"].str.casefold()

def mostrar_colisiones(df, nombre, columna_original):
    claves = (
        df.loc[df["key"] != "", ["key", "key_fold"]]
        .drop_duplicates()
    )
    colisiones = (
        claves.groupby("key_fold")["key"]
        .nunique()
        .loc[lambda s: s > 1]
    )

    print(f"\nColisiones al ignorar mayúsculas en {nombre}: "
          f"{len(colisiones):,}")

    if not colisiones.empty:
        ejemplos = claves[claves["key_fold"].isin(colisiones.index)]
        print(ejemplos.head(20).to_string(index=False))

mostrar_colisiones(arena, "Arena", "IdLead")
mostrar_colisiones(logs, "LOGS", "IdWs")

arena_fold_keys = set(arena.loc[arena["key"] != "", "key_fold"])
logs_fold_keys = set(logs.loc[logs["key"] != "", "key_fold"])

print(
    "\nCoincidencias tras casefold:",
    f"{len(arena_fold_keys & logs_fold_keys):,}"
)
print(
    "IdWs sin coincidencia tras casefold:",
    f"{len(logs_fold_keys - arena_fold_keys):,}"
)
