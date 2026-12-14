from pathlib import Path
import pandas as pd

DATA = Path(__file__).resolve().parent / "data"
ARENA_FILE = DATA / "Arena_noviembre_2026.xlsx"
LOGS_FILE = DATA / "logs_noviembre_2026.xlsx"

def normalizar_id(value):
    if pd.isna(value):
        return ""
    value = str(value).strip().strip('"').strip("'")
    if value.lower() in {"", "nan", "none", "nat"}:
        return ""
    return value.casefold()

arena = pd.read_excel(
    ARENA_FILE,
    sheet_name="Arena_noviembre_2026",
    dtype="string"
)
logs = pd.read_excel(
    LOGS_FILE,
    sheet_name="logs",
    dtype="string"
)

arena.columns = arena.columns.astype(str).str.strip()
logs.columns = logs.columns.astype(str).str.strip()

# Claves normalizadas solo para comparar; se conservan las columnas originales.
arena["id_key"] = arena["IdLead"].map(normalizar_id)
logs["id_key"] = logs["IdWs"].map(normalizar_id)

# Diagnóstico de repeticiones en LOGS:
# las filas repetidas por IdWs pueden ser actividades diferentes.
logs["activity_key"] = logs["ActivityId"].fillna("").str.strip()
logs["log_pair_key"] = logs["id_key"] + "|" + logs["activity_key"]

print("=== LOGS ===")
print(f"Filas totales: {len(logs):,}")
print(f"IdWs + ActivityId distintos: {logs['log_pair_key'].nunique():,}")
print(
    "Filas que repiten la combinación IdWs + ActivityId: "
    f"{int(logs['log_pair_key'].duplicated(keep=False).sum()):,}"
)

print("\nDuplicados más frecuentes de IdWs + ActivityId:")
print(
    logs["log_pair_key"]
    .value_counts()
    .loc[lambda s: s > 1]
    .head(15)
    .to_string()
)

print("\n=== ARENA: fechas de venta ===")
sale = arena["sale"].fillna("").str.strip().str.casefold().eq("si")
date_sale_raw = arena["DateSale"].astype("string").str.strip()

# Para valores como 2026-11-30 o 2026-11-30T20:55:38.000Z
date_sale = pd.to_datetime(
    date_sale_raw.str.slice(0, 10),
    format="%Y-%m-%d",
    errors="coerce"
)

# Resumen que diferencia vacíos reales de valores no interpretados.
is_sale = arena["sale"].fillna("").str.strip().str.casefold().eq("si")
raw_date_present = date_sale_raw.notna() & date_sale_raw.ne("")

print(f"Ventas marcadas 'si': {int(is_sale.sum()):,}")
print(f"Ventas con DateSale no vacío: "
      f"{int((is_sale & raw_date_present).sum()):,}")
print(f"Ventas con DateSale interpretable: "
      f"{int((is_sale & date_sale.notna()).sum()):,}")
print(f"Ventas sin DateSale: "
      f"{int((is_sale & ~raw_date_present).sum()):,}")
print(f"Ventas con DateSale no vacío pero inválido: "
      f"{int((is_sale & raw_date_present & date_sale.isna()).sum()):,}")

operation_end = pd.to_datetime(
    arena["TsOperationEnd"],
    errors="coerce",
    utc=True
)

print(f"Filas con sale = 'si': {int(sale.sum()):,}")
print(
    "Ventas sin DateSale interpretable: "
    f"{int((sale & date_sale.isna()).sum()):,}"
)
print(
    "De esas ventas, con TsOperationEnd interpretable: "
    f"{int((sale & date_sale.isna() & operation_end.notna()).sum()):,}"
)

print("\nEjemplos de ventas sin DateSale:")
columns = [
    c for c in
    ["IdLead", "Date", "DateSale", "TsOperationEnd", "IdSale", "Campaign"]
    if c in arena.columns
]
print(arena.loc[sale & date_sale.isna(), columns].head(10).to_string(index=False))

duplicados = logs.loc[
    logs.duplicated("log_pair_key", keep=False)
].sort_values(["log_pair_key", "UploadDate"])

columnas = [
    c for c in [
        "IdWs", "ActivityId", "UploadDate", "UploadStatus",
        "Log", "Tipo de Conversion", "Campaign", "gclid"
    ]
    if c in duplicados.columns
]

print(duplicados[columnas].head(100).to_string(index=False))

logs["log_pair_key"]

# Campos que esperamos que sean estables para una misma actividad.
# Excluimos fechas de carga, semana e índice técnico.
excluded = {
    "index", "UploadDate", "Semana", "semana",
    "Unnamed: 5", "Unnamed: 6"
}
stable_cols = [
    c for c in logs.columns
    if c not in excluded
    and c not in {"key", "id_key", "activity_key", "log_pair_key"}
]

# Por cada IdWs + ActivityId, contar cuántos valores distintos hay
# en cada campo estable.
distinct_by_group = (
    logs.groupby("log_pair_key", dropna=False)[stable_cols]
    .nunique(dropna=False)
)

groups_with_variation = distinct_by_group[
    distinct_by_group.gt(1).any(axis=1)
]

print("\n=== Duplicados con diferencias en campos estables ===")
print(f"Grupos repetidos con algún campo distinto: "
      f"{len(groups_with_variation):,}")

if not groups_with_variation.empty:
    keys = groups_with_variation.index[:10]
    print(
        logs.loc[
            logs["log_pair_key"].isin(keys),
            ["log_pair_key"] + stable_cols
        ]
        .drop_duplicates()
        .to_string(index=False)
    )

# Comparación de filas frente a actividades únicas, por tipo de conversión.
print("\n=== LOGS por tipo de conversión ===")
activity_summary = (
    logs.groupby("Tipo de Conversion", dropna=False)
    .agg(
        filas=("log_pair_key", "size"),
        actividades_unicas=("log_pair_key", "nunique"),
        ids_unicos=("id_key", "nunique")
    )
    .sort_values("filas", ascending=False)
)
print(activity_summary.to_string())

# Revisar repetición de IdLead entre las filas marcadas como venta
sale = arena["sale"].fillna("").str.strip().str.casefold().eq("si")
ventas = arena.loc[sale].copy()

ventas["id_key"] = ventas["IdLead"].map(normalizar_id)
raw_date = ventas["DateSale"].astype("string").str.strip()
ventas["fecha_venta"] = pd.to_datetime(
    raw_date.str.slice(0, 10),
    format="%Y-%m-%d",
    errors="coerce"
).dt.strftime("%Y-%m-%d")

ventas_con_id = ventas.loc[ventas["id_key"].ne("")]

por_id = (
    ventas_con_id.groupby("id_key")
    .agg(
        filas_venta=("id_key", "size"),
        fechas_venta=("fecha_venta", "nunique"),
        ids_sale=("IdSale", "nunique")
    )
)

repetidos = por_id.loc[por_id["filas_venta"] > 1]
conflictos = repetidos.loc[
    (repetidos["fechas_venta"] > 1) | (repetidos["ids_sale"] > 1)
]

print(f"Filas marcadas como venta: {len(ventas):,}")
print(f"IdLead distintos en ventas: {ventas_con_id['id_key'].nunique():,}")
print(f"IdLead con más de una fila de venta: {len(repetidos):,}")
print(f"IdLead con fechas o IdSale distintos: {len(conflictos):,}")
print(conflictos.head(20).to_string())

sale = arena["sale"].fillna("").str.strip().str.casefold().eq("si")
ventas = arena.loc[sale].copy()

ventas["lead_key"] = ventas["IdLead"].map(normalizar_id)
ventas["sale_key"] = ventas["IdSale"].map(normalizar_id)

raw_date = ventas["DateSale"].astype("string").str.strip()
ventas["fecha_venta"] = pd.to_datetime(
    raw_date.str.slice(0, 10),
    format="%Y-%m-%d",
    errors="coerce"
).dt.strftime("%Y-%m-%d")

ventas["sale_key"] = ventas["sale_key"].replace("", pd.NA)

print(f"Filas marcadas como venta: {len(ventas):,}")
print(f"Ventas sin IdSale: {int(ventas['sale_key'].isna().sum()):,}")
print(f"IdSale distintos no vacíos: {ventas['sale_key'].nunique():,}")

# ¿Un IdSale aparece en más de una fila?
por_sale = (
    ventas.dropna(subset=["sale_key"])
    .groupby("sale_key")
    .agg(
        filas=("sale_key", "size"),
        leads=("lead_key", "nunique"),
        fechas=("fecha_venta", "nunique")
    )
)

print(f"IdSale repetidos en varias filas: "
      f"{int((por_sale['filas'] > 1).sum()):,}")
print(f"IdSale asociados a varios IdLead: "
      f"{int((por_sale['leads'] > 1).sum()):,}")
print(f"IdSale con más de una fecha: "
      f"{int((por_sale['fechas'] > 1).sum()):,}")

# Resumen de cuántos IdSale tiene cada lead
por_lead = (
    ventas.loc[ventas["lead_key"].ne("")]
    .groupby("lead_key")
    .agg(
        filas=("lead_key", "size"),
        sales=("sale_key", "nunique"),
        fechas=("fecha_venta", "nunique")
    )
)

print(f"IdLead con más de un IdSale: "
      f"{int((por_lead['sales'] > 1).sum()):,}")
print(f"IdLead con más de una fecha de venta: "
      f"{int((por_lead['fechas'] > 1).sum()):,}")

sale = arena["sale"].fillna("").str.strip().str.casefold().eq("si")
ventas = arena.loc[sale].copy()

raw_date = ventas["DateSale"].astype("string").str.strip()
ventas["fecha_venta"] = pd.to_datetime(
    raw_date.str.slice(0, 10),
    format="%Y-%m-%d",
    errors="coerce"
)

id_sale = ventas["IdSale"].astype("string").str.strip()
sin_fecha = ventas["fecha_venta"].isna()
sin_id_sale = id_sale.isna() | id_sale.eq("") | id_sale.str.casefold().eq("nan")

print("Ventas sin DateSale:", int(sin_fecha.sum()))
print("Ventas sin IdSale:", int(sin_id_sale.sum()))
print("Filas sin ambas cosas:", int((sin_fecha & sin_id_sale).sum()))
print("Filas sin fecha pero con IdSale:", int((sin_fecha & ~sin_id_sale).sum()))
print("Filas con fecha pero sin IdSale:", int((~sin_fecha & sin_id_sale).sum()))
