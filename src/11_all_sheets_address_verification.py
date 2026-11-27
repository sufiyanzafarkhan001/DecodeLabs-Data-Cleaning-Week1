import pandas as pd
import re
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

excel_file = pd.ExcelFile(file_path)

address_pattern = r"\b\d{1,4}\s+Main\b"

results = []

for sheet in excel_file.sheet_names:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    start_row = 1 if sheet == "Table 1" else 0

    data = df.iloc[start_row:]

    address_count = 0
    total_records = 0
    failed_records = []

    for index, row in data.iterrows():

        row_values = row.dropna().astype(str)

        if len(row_values) == 0:
            continue

        total_records += 1

        row_text = " ".join(row_values)

        if re.search(address_pattern, row_text, re.IGNORECASE):
            address_count += 1
        else:
            failed_records.append(index)

    results.append({
        "Sheet": sheet,
        "Records": total_records,
        "Addresses_Found": address_count,
        "Failures": len(failed_records)
    })

result_df = pd.DataFrame(results)

print("\nADDRESS VERIFICATION - ALL SHEETS")
print("=" * 70)

print(result_df.to_string(index=False))

print("\nTOTAL SUMMARY")
print("=" * 70)

print("Total Records:", result_df["Records"].sum())
print("Total Addresses Found:", result_df["Addresses_Found"].sum())
print("Total Failures:", result_df["Failures"].sum())

print("\nSheets with failures:")
print(
    result_df[result_df["Failures"] > 0]
    .to_string(index=False)
)