
import pandas as pd
import re
from pathlib import Path
from collections import Counter

project_folder = Path(__file__).resolve().parents[1]

file_path = (
    project_folder / "data" / "raw" /
    "Dataset for Data Analytics - Google Sheets.xlsx"
)

# Patterns used to detect fields inside raw cells
patterns = {
    "OrderID": r"ORD\d+",
    "Date": r"\d{4}-\d{2}-\d",
    "CustomerID": r"C\d{5}",
    "Address": r"\d{1,4}\s+Main",
    "PaymentMethod": r"Debit Car|Credit Car|Cash|Online|Gift Card",
    "OrderStatus": r"Pending|Shipped|Delivered|Cancelled|Returned",
    "TrackingNumber": r"TRK\d+",
    "CouponCode": r"WINTER1|SAVE10|FREESHIP",
    "ReferralSource": r"Facebook|Instagram|Google|Email|Referral",
    "Quantity": r"(?<!\d)\d{1,2}(?!\d)",
    "Price": r"\d+\.\d{2}",
}

products = [
    "Laptop", "Phone", "Tablet", "Monitor",
    "Printer", "Chair", "Desk"
]

all_sheets = pd.ExcelFile(file_path).sheet_names

overall_missing = Counter()
overall_locations = {field: Counter() for field in patterns}
merged_cells = Counter()
suspicious_rows = []

total_records = 0

for sheet in all_sheets:

    df = pd.read_excel(
        file_path,
        sheet_name=sheet,
        header=None
    )

    start_row = 1 if sheet == "Table 1" else 0
    data = df.iloc[start_row:].reset_index(drop=True)

    total_records += len(data)

    field_counts = Counter()
    field_locations = {
        field: Counter() for field in patterns
    }

    merged_count = 0
    flagged = []

    for row_index, row in data.iterrows():

        row_text = " ".join(
            str(value)
            for value in row
            if pd.notna(value)
        )

        detected = set()
        row_field_locations = {}

        for col_index, value in enumerate(row):

            if pd.isna(value):
                continue

            cell = str(value).strip()

            cell_detected = []

            for field, pattern in patterns.items():

                if re.search(pattern, cell, re.IGNORECASE):
                    detected.add(field)
                    field_counts[field] += 1
                    field_locations[field][col_index] += 1
                    cell_detected.append(field)

                if field not in row_field_locations:
                    row_field_locations[field] = []

                if re.search(pattern, cell, re.IGNORECASE):
                    row_field_locations[field].append(col_index)

            # Identify cells containing multiple field types
            if len(cell_detected) >= 2:
                merged_count += 1

        # Product detection
        product_found = any(
            product.lower() in row_text.lower()
            for product in products
        )

        # Important fields missing from the row
        missing = [
            field for field in [
                "OrderID",
                "Date",
                "CustomerID",
                "Address",
                "PaymentMethod",
                "OrderStatus",
                "TrackingNumber",
                "CouponCode",
                "ReferralSource",
            ]
            if field not in detected
        ]

        if not product_found:
            missing.append("Product")

        # Flag records with missing core fields
        core_missing = [
            field for field in [
                "OrderID",
                "Date",
                "CustomerID",
                "Address",
                "PaymentMethod",
                "OrderStatus",
                "TrackingNumber",
            ]
            if field not in detected
        ]

        if core_missing or not product_found:

            flagged.append({
                "Row": row_index + start_row + 1,
                "Missing": ", ".join(missing),
                "Raw": row_text[:180]
            })

    print("\n" + "=" * 90)
    print(f"SHEET: {sheet} | Records: {len(data)}")
    print("=" * 90)

    print("\nFIELD DETECTION COUNTS:")

    for field in patterns:
        print(
            f"{field:<18}: "
            f"{field_counts[field]:>3}/{len(data)}"
        )

    print("\nFIELD COLUMN LOCATIONS:")

    for field, locations in field_locations.items():

        if locations:
            location_text = ", ".join(
                f"Col {col}: {count}"
                for col, count in sorted(locations.items())
            )

            print(f"{field:<18}: {location_text}")

    print(f"\nCells containing multiple field types: {merged_count}")

    print(f"Rows flagged for investigation: {len(flagged)}")

    if flagged:

        print("\nFLAGGED ROWS (maximum 5):")

        for item in flagged[:5]:
            print(f"Row {item['Row']}: {item['Missing']}")
            print(f"  RAW: {item['Raw']}")

    # Accumulate results
    for field in patterns:
        overall_missing[field] += len(data) - field_counts[field]

        overall_locations[field].update(
            field_locations[field]
        )

    merged_cells[sheet] = merged_count


# FINAL SUMMARY
print("\n\n" + "#" * 90)
print("FINAL DATASET STRUCTURAL AUDIT SUMMARY")
print("#" * 90)

print(f"Total sheets: {len(all_sheets)}")
print(f"Total records: {total_records}")

print("\nTOTAL FIELD DETECTION:")

for field in patterns:
    detected_count = total_records - overall_missing[field]

    print(
        f"{field:<18}: "
        f"{detected_count}/{total_records} detected"
    )

print("\nFIELD LOCATION SUMMARY:")

for field, locations in overall_locations.items():

    if locations:
        print(
            f"{field:<18}: "
            + ", ".join(
                f"Col {col} ({count})"
                for col, count in sorted(locations.items())
            )
        )

print("\nSHEETS WITH MOST MERGED CELLS:")

for sheet, count in merged_cells.most_common():
    print(f"{sheet:<12}: {count}")
