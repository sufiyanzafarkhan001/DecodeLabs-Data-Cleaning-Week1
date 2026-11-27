import pandas as pd
from pathlib import Path

project_path = Path(__file__).resolve().parent.parent
raw_folder = project_path / "data" / "raw"

file_path = list(raw_folder.glob("*.xlsx"))[0]

sheets_to_check = ["Table 1", "Table 2", "Table 19", "Table 33"]

for sheet in sheets_to_check:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    print(f"\n========== {sheet} ==========")

    for col in range(df.shape[1]):

        print(f"\nColumn {col}:")
        print(df.iloc[:5, col].tolist())