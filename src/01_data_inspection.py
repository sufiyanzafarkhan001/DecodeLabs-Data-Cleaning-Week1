import pandas as pd
from pathlib import Path

project_path = Path(__file__).resolve().parent.parent
raw_folder = project_path / "data" / "raw"

excel_files = list(raw_folder.glob("*.xlsx"))

if not excel_files:
    print("Excel file not found!")

else:
    file_path = excel_files[0]
    excel = pd.ExcelFile(file_path)

    print("File Name:", file_path.name)
    print("Total Sheets:", len(excel.sheet_names))
    print("\nSheet Names:", excel.sheet_names)

    for sheet in excel.sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet)

        print(f"\n--- Sheet: {sheet} ---")
        print("Rows:", df.shape[0])
        print("Columns:", df.shape[1])
        print("Column Names:", df.columns.tolist())