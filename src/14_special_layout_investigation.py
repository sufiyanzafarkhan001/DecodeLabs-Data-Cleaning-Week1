import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

special_sheets = [
    "Table 1",
    "Table 10",
    "Table 19",
    "Table 20",
    "Table 23",
    "Table 31",
    "Table 32"
]

for sheet in special_sheets:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    print("\n" + "=" * 80)
    print(sheet, "| Shape:", df.shape)
    print("=" * 80)

    start_row = 1 if sheet == "Table 1" else 0

    data = df.iloc[start_row:]

    # Show columns that have missing values
    print("\nCOLUMN MISSING VALUE COUNTS:")

    missing = data.isna().sum()

    for col, count in missing.items():

        if count > 0:
            print(
                f"Column {col}: "
                f"{count} missing / {len(data)} records"
            )

    # Show unusual populated columns
    print("\nPOPULATED COLUMNS:")

    for col in data.columns:

        values = data.iloc[:, col].dropna()

        if len(values) > 0:

            print(
                f"Column {col}: "
                f"{len(values)} populated"
            )

    # Show all rows of special sheets for investigation
    print("\nRAW ROW DATA:")

    print(data.to_string(index=False, header=False))