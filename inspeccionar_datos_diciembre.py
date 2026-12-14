from pathlib import Path
import pandas as pd

base = Path(__file__).resolve().parent

archivos = [
    base / "conversiones_diciembre_2026.xlsx",
    base / "data" / "Arena_diciembre_2026.xlsx",
    base / "data" / "logs_diciembre_2026.xlsx",
]

for archivo in archivos:
    print(f"\n=== {archivo.name} ===")

    if not archivo.exists():
        print("NO ENCONTRADO")
        continue

    libro = pd.ExcelFile(archivo)
    for hoja in libro.sheet_names:
        columnas = pd.read_excel(
            archivo,
            sheet_name=hoja,
            nrows=0
        ).columns.astype(str).str.strip().tolist()

        print(f"Hoja: {hoja}")
        print(f"Columnas: {columnas}")
