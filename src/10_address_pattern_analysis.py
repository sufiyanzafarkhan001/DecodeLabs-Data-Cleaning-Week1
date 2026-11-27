import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

mapping = {
    "Table 2": 4,
    "Table 19": 4,
    "Table 33": 4
}

for sheet, col in mapping.items():

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    values = df.iloc[:, col].dropna().astype(str)

    print("\n" + "=" * 50)
    print(sheet)
    print("=" * 50)

    print("\nSample Addresses / Merged Values:")
    print(values.head(15).to_string(index=False))

    addresses = values.str.extract(
        r"(\d+\s+[A-Za-z]+)"
    )[0]

    print("\nExtracted Address Patterns:")
    print(addresses.value_counts().head(20))

    print("\nAddress Extraction Failures:")
    print(addresses.isna().sum())