import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = project_folder / "data" / "raw" / "Dataset for Data Analytics - Google Sheets.xlsx"

mapping = {
    "Table 2": {"shipping": 4, "coupon": 6},
    "Table 19": {"shipping": 4, "status": 6, "coupon": 9, "referral": 10},
    "Table 33": {"shipping": 4, "coupon": 6}
}

for sheet, columns in mapping.items():

    df = pd.read_excel(file_path, sheet_name=sheet, header=None)

    print(f"\n{'=' * 50}")
    print(sheet)
    print(f"{'=' * 50}")

    for name, column_number in columns.items():

        print(f"\n{name.upper()} - Column {column_number}")

        print(df.iloc[:10, column_number].to_string(index=False))