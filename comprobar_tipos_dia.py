from pathlib import Path
import pandas as pd

DATA = Path(__file__).resolve().parent / "data"

arena = pd.read_excel(
    DATA / "Arena_noviembre_2026.xlsx",
    sheet_name="Arena_noviembre_2026",
    dtype="string"
)
logs = pd.read_excel(
    DATA / "logs_noviembre_2026.xlsx",
    sheet_name="logs",
    dtype="string"
)

arena.columns = arena.columns.astype(str).str.strip()
logs.columns = logs.columns.astype(str).str.strip()

def norm(value):
    if pd.isna(value):
        return ""
    value = str(value).strip().strip('"').strip("'")
    if value.casefold() in {"", "nan", "none", "nat", "<na>"}:
        return ""
    return value.removesuffix(".0").casefold()

# Identifica las columnas aunque varíe la capitalización del encabezado.
type_col = next(
    (c for c in logs.columns
     if c.strip().casefold() == "tipo de conversion"),
    None
)
if type_col is None:
    raise ValueError(f"No encuentro Tipo de Conversion. Columnas LOGS: {list(logs.columns)}")

sale = arena["sale"].fillna("").str.strip().str.casefold().eq("si")
raw_date = arena["DateSale"].astype("string").str.strip()
sale_date = pd.to_datetime(
    raw_date.str.slice(0, 10),
    format="%Y-%m-%d",
    errors="coerce"
).dt.strftime("%Y-%m-%d")

sales_day = arena.loc[sale & sale_date.eq("2026-11-02")].copy()
sales_day["lead_key"] = sales_day["IdLead"].map(norm)
sales_day["sale_key"] = sales_day["IdSale"].map(norm)

logs["lead_key"] = logs["IdWs"].map(norm)
logs["conversion_type"] = (
    logs[type_col].fillna("").astype("string").str.strip()
)

valid_sales = sales_day.loc[
    sales_day["sale_key"].ne("") & sales_day["lead_key"].ne("")
]
sale_leads = set(valid_sales["lead_key"])
logs_day_leads = set(logs.loc[logs["lead_key"].ne(""), "lead_key"])
matched_leads = sale_leads & logs_day_leads

typed_logs = logs.loc[
    logs["lead_key"].isin(sale_leads) &
    logs["conversion_type"].ne("")
]
typed_leads = set(typed_logs["lead_key"])

print("Ventas con DateSale 02/11:", len(sales_day))
print("IdSale distintos:", sales_day["sale_key"].nunique())
print("Leads distintos de esas ventas:", len(sale_leads))
print("Leads encontrados en LOGS:", len(matched_leads))
print("Leads encontrados en LOGS con tipo no vacío:", len(typed_leads))
print("Ventas cuyo lead no aparece en LOGS:",
      int((~valid_sales["lead_key"].isin(logs_day_leads)).sum()))
print("Ventas cuyo lead aparece en LOGS pero sin tipo:",
      int((valid_sales["lead_key"].isin(logs_day_leads)
           & ~valid_sales["lead_key"].isin(typed_leads)).sum()))

# Muestra local de casos para revisar. No publiques ni compartas los IDs.
missing = valid_sales.loc[
    ~valid_sales["lead_key"].isin(typed_leads),
    ["IdSale", "IdLead", "Campaign", "lead_key"]
].drop_duplicates()

print("\nEjemplos de ventas sin tipo asignado:")
print(missing.head(10).to_string(index=False))

print("\nValores reales de Tipo de Conversion en LOGS:")
print(logs[type_col].dropna().astype(str).str.strip().value_counts().head(15))
