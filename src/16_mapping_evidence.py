import pandas as pd
import os

file_path = r"C:\Users\Nadim Zafar Khan\Desktop\Decode labs_wek1_Data_Cleaning\data\raw\Dataset for Data Analytics - Google Sheets.xlsx"

excel = pd.ExcelFile(file_path)

print("=" * 100)
print("COLUMN MAPPING EVIDENCE - ALL SHEETS")
print("=" * 100)

for sheet in excel.sheet_names:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    print(f"\n{'=' * 80}")
    print(f"SHEET: {sheet} | Shape: {df.shape}")
    print("=" * 80)

    # Inspect first 3 actual data rows
    for row_index in range(1, min(4, len(df))):

        row = df.iloc[row_index]

        populated = []

        for col_index, value in enumerate(row):

            if pd.notna(value):

                populated.append(
                    f"Col {col_index}: {str(value).strip()}"
                )

        print(f"\nExcel Row {row_index + 1}:")

        for item in populated:
            print("  ", item)
            