import pandas as pd
from pathlib import Path

project_path = Path(__file__).resolve().parent.parent
raw_folder = project_path / "data" / "raw"

file_path = list(raw_folder.glob("*.xlsx"))[0]

excel = pd.ExcelFile(file_path)

for sheet in excel.sheet_names:

    df = pd.read_excel(file_path, sheet_name=sheet, header=None)

    print(f"\n========== {sheet} ==========")
    print("Shape:", df.shape)
    print("Non-empty values per column:")
    print(df.count().tolist())

    print("\nFirst 2 rows:")
    print(df.head(2).to_string(index=False, header=False))