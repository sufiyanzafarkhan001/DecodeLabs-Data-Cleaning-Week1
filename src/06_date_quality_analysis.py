import pandas as pd
import re
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = project_folder / "data" / "raw" / "Dataset for Data Analytics - Google Sheets.xlsx"

excel_file = pd.ExcelFile(file_path)

date_pattern = r"(\d{4})-(\d{2})-(\d)"

all_dates = []

for sheet in excel_file.sheet_names:

    df = pd.read_excel(file_path, sheet_name=sheet, header=None)

    start_row = 1 if sheet == "Table 1" else 0

    values = df.iloc[start_row:, 0].dropna().astype(str)

    dates = values.str.extract(date_pattern)

    dates.columns = ["Year", "Month", "Day_Prefix"]

    all_dates.append(dates)

combined_dates = pd.concat(all_dates, ignore_index=True)

print("\n--- DATE QUALITY REPORT ---")

print("Total records:", len(combined_dates))

print("\nYear Distribution:")
print(combined_dates["Year"].value_counts().sort_index())

print("\nMonth Distribution:")
print(combined_dates["Month"].value_counts().sort_index())

print("\nDay Prefix Distribution:")
print(combined_dates["Day_Prefix"].value_counts().sort_index())

print("\nMissing Date Components:")
print(combined_dates.isnull().sum())

print("\nSample Date Components:")
print(combined_dates.head(20))