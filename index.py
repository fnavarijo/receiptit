import pdfplumber
import pandas as pd
from pathlib import Path

COLUMNS = [
    "#No",
    "B/S",
    "Cantidad",
    "Descripcion",
    "P. Unitario con IVA",
    "Descuentos",
    "Otros Descuentos",
    "Total",
    "Impuestos",
    "IVA",
]

records = []

for pdf_path in sorted(Path("./pdfs").glob("*.pdf")):
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if not table:
                continue
            for row in table[1:]:  # skip header row
                # Skip blank separator rows (all None or empty)
                if not any(cell for cell in row if cell and str(cell).strip()):
                    continue
                # Skip the TOTALES summary row
                if any(cell and "TOTALES" in str(cell).upper() for cell in row):
                    continue
                # Clean newlines inside cells
                cleaned = [
                    cell.replace("\n", " ").strip() if isinstance(cell, str) else cell
                    for cell in row
                ]
                cleaned.append(pdf_path.name)
                records.append(cleaned)

df = pd.DataFrame(records, columns=COLUMNS + ["Archivo"])
df = df.convert_dtypes()

df.to_excel("output.xlsx", index=False, engine="openpyxl")
print(f"Done — {len(df)} rows written from {len(list(Path('./pdfs').glob('*.pdf')))} PDFs.")
