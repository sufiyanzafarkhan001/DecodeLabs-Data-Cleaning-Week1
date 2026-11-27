import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

mapping = {
    "Table 2": {"payment": 4, "status": 4},
    "Table 19": {"payment": 4, "status": 6},
    "Table 33": {"payment": 4, "status": 4}
}

payment_patterns = [
    "Debit",
    "Credit",
    "Cash",
    "Online",
    "Gift Card"
]

status_patterns = [
    "Pending",
    "Shipped",
    "Delivered",
    "Cancelled",
    "Returned"
]

for sheet, columns in mapping.items():

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    print("\n" + "=" * 60)
    print(sheet)
    print("=" * 60)

    for field, col in columns.items():

        values = df.iloc[:, col].dropna().astype(str)

        patterns = (
            payment_patterns
            if field == "payment"
            else status_patterns
        )

        print(f"\n{field.upper()}")

        for pattern in patterns:

            count = values.str.contains(
                pattern,
                case=False,
                regex=False
            ).sum()

            print(f"{pattern}: {count}")

        print("Total non-empty values:", len(values))