from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"

# Columnas de fecha que nos interesa localizar.
DATE_COLUMNS = ["Date", "DateSale", "UploadDate", "Fecha"]
KEY_COLUMNS = ["IdLead", "IdWs", "IdSale", "ActivityId"]

def inspect_workbook(path: Path) -> None:
    print(f"\n=== {path.name} ===")

    try:
        book = pd.ExcelFile(path)
    except Exception as exc:
        print(f"No se pudo abrir: {exc}")
        return

    print("Hojas:", book.sheet_names)

    for sheet in book.sheet_names:
        # Las leemos como texto para evitar conversiones innecesarias
        # de identificadores. Si el Excel ya redondeó un ID numérico,
        # habrá que corregirlo desde el fichero de origen.
        df = pd.read_excel(path, sheet_name=sheet, dtype="string")
        df.columns = [str(c).strip() for c in df.columns]

        print(f"\nHoja: {sheet}")
        print(f"Filas: {len(df):,}")
        print("Columnas:", list(df.columns))

        for col in DATE_COLUMNS:
            if col in df.columns:
                parsed = pd.to_datetime(df[col], errors="coerce", dayfirst=False)
                valid = parsed.dropna()
                if not valid.empty:
                    print(
                        f"  {col}: {valid.min():%Y-%m-%d}"
                        f" → {valid.max():%Y-%m-%d}"
                        f" ({len(valid):,} valores interpretables)"
                    )

        for col in KEY_COLUMNS:
            if col in df.columns:
                values = df[col].dropna().str.strip()
                print(
                    f"  {col}: {len(values):,} no vacíos; "
                    f"{values.nunique():,} valores distintos"
                )

for file_path in sorted(DATA_DIR.glob("*.xls*")):
    inspect_workbook(file_path)

if not list(DATA_DIR.glob("*.xls*")):
    print(f"No se encontraron ficheros Excel en {DATA_DIR}")
