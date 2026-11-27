import pandas as pd
import re
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = project_folder / "data" / "raw" / "Dataset for Data Analytics - Google Sheets.xlsx"

excel_file = pd.ExcelFile(file_path)

pattern = r"(ORD\d+)\s+(\d{4}-\d{2}-\d)(C\d+)"

for sheet in excel_file.sheet_names:

    df = pd.read_excel(file_path, sheet_name=sheet, header=None)

    start_row = 1 if sheet == "Table 1" else 0

    values = df.iloc[start_row:, 0].dropna()

    extracted = values.astype(str).str.extract(pattern)

    print(f"\n{sheet}")
    print("Total records:", len(values))
    print("Successfully extracted:", extracted.notna().all(axis=1).sum())
    print("Failed extraction:", extracted.isna().any(axis=1).sum())

    print("\nSample extracted records:")
    print(extracted.head(5))