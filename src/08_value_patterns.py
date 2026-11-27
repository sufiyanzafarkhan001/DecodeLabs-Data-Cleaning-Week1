import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

excel_file = pd.ExcelFile(file_path)

keywords = [
    "Debit Card",
    "Credit Card",
    "Cash",
    "Online",
    "Gift Card",
    "Pending",
    "Shipped",
    "Delivered",
    "Cancelled",
    "Returned",
    "TRK",
    "WINTER1",
    "SAVE10",
    "FREESHIP",
    "Facebook",
    "Instagram",
    "Google",
    "Email",
    "Referral"
]

mapping = {
    "Table 2": [4, 6],
    "Table 19": [4, 6, 9, 10],
    "Table 33": [4, 6]
}

for sheet, columns in mapping.items():

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    print("\n" + "=" * 60)
    print(sheet)
    print("=" * 60)

    for col in columns:

        values = df.iloc[:, col].dropna().astype(str)

        print(f"\nColumn {col}")
        print("-" * 40)

        for keyword in keywords:

            count = values.str.contains(
                keyword,
                case=False,
                regex=False
            ).sum()

            if count > 0:
                print(f"{keyword}: {count}")