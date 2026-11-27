import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

excel_file = pd.ExcelFile(file_path)

for sheet in excel_file.sheet_names:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    start_row = 1 if sheet == "Table 1" else 0
    data = df.iloc[start_row:]

    print("\n" + "=" * 65)
    print(sheet, "| Shape:", df.shape)
    print("=" * 65)

    for col in data.columns:

        values = data.iloc[:, col].dropna()

        if len(values) == 0:
            continue

        samples = values.astype(str).head(2).tolist()

        print(
            f"Column {col} | "
            f"Non-empty: {len(values)} | "
            f"Samples: {samples}"
        )