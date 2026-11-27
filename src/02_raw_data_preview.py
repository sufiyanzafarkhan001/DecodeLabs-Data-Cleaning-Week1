import pandas as pd
from pathlib import Path

project_path = Path(__file__).resolve().parent.parent
raw_folder = project_path / "data" / "raw"

excel_files = list(raw_folder.glob("*.xlsx"))
file_path = excel_files[0]

sheets_to_check = ["Table 1", "Table 2", "Table 3", "Table 19", "Table 33"]

for sheet in sheets_to_check:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None,
        nrows=5
    )

    print(f"\n========== {sheet} ==========")
    print(df.to_string(index=False, header=False))