import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

excel_file = pd.ExcelFile(file_path)

layout_groups = {}

for sheet in excel_file.sheet_names:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    start_row = 1 if sheet == "Table 1" else 0

    data = df.iloc[start_row:]

    columns = len(df.columns)
    records = len(data)

    key = (columns, records)

    layout_groups.setdefault(key, []).append(sheet)

print("\nSHEET LAYOUT GROUPS")
print("=" * 60)

for key, sheets in layout_groups.items():

    columns, records = key

    print(f"\nColumns: {columns}")
    print(f"Records per sheet pattern: {records}")
    print(f"Number of sheets: {len(sheets)}")
    print("Sheets:", ", ".join(sheets))

print("\nTOTAL SHEETS:", len(excel_file.sheet_names))