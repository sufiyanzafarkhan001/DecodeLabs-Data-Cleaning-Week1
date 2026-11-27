
import pandas as pd
import re
from pathlib import Path

# =========================================================
# 1. PROJECT PATHS
# =========================================================

BASE_DIR = Path(__file__).resolve().parent.parent

RAW_FILE = BASE_DIR / "data" / "raw" / "Dataset for Data Analytics - Google Sheets.xlsx"

OUTPUT_DIR = BASE_DIR / "data" / "cleaned"
REPORT_DIR = BASE_DIR / "reports"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
REPORT_DIR.mkdir(parents=True, exist_ok=True)


# =========================================================
# 2. STANDARD COLUMNS
# =========================================================

STANDARD_COLUMNS = [
    "OrderID", "Date", "CustomerID", "Product",
    "Quantity", "UnitPrice", "ShippingAddress",
    "PaymentMethod", "OrderStatus", "TrackingNumber",
    "ItemsInCart", "CouponCode", "ReferralSource",
    "TotalPrice"
]

EXTRA_COLUMNS = [
    "SourceSheet", "SourceExcelRow", "RawDate", "RawRow"
]


# =========================================================
# 3. SHEET-WISE COLUMN MAPPING
# =========================================================

MAPPING = {
    "Table 1": {
        "product": 3, "quantity": 6, "unit_price": 8,
        "items": 14, "total": 18
    },

    "Table 2": {
        "product": 1, "quantity": 2, "unit_price": 3,
        "items": 5, "total": 7
    },

    **{
        f"Table {n}": {
            "product": 1, "quantity": 2, "unit_price": 3,
            "items": 7, "total": 10
        }
        for n in [3, 10, 14, 16, 23, 30]
    },

    **{
        f"Table {n}": {
            "product": 1, "quantity": 2, "unit_price": 3,
            "items": 6, "total": 9
        }
        for n in [4, 11, 24, 27, 29, 32]
    },

    **{
        f"Table {n}": {
            "product": 1, "quantity": 2, "unit_price": 3,
            "items": 5, "total": 8
        }
        for n in [5, 6, 12, 21, 25, 26]
    },

    **{
        f"Table {n}": {
            "product": 1, "quantity": 2, "unit_price": 3,
            "items": 5, "total": 7
        }
        for n in [7, 9, 13, 18, 22, 28, 31, 33]
    },

    "Table 8": {
        "product": 1, "quantity": 2, "unit_price": 3,
        "items": 6, "total": 8
    },

    "Table 15": {
        "product": 1, "quantity": 2, "unit_price": 3,
        "items": 6, "total": 9
    },

    "Table 17": {
        "product": 1, "quantity": 2, "unit_price": 3,
        "items": 6, "total": 9
    },

    "Table 20": {
        "product": 1, "quantity": 2, "unit_price": 3,
        "items": 6, "total": 9
    },

    "Table 19": {
        "product": 1, "quantity": 2, "unit_price": 3,
        "items": 7, "total": 11
    }
}


# =========================================================
# 4. REGULAR EXPRESSIONS
# =========================================================

ORDER_PATTERN = r"(ORD\d+)\s+(\d{4}-\d{2}-\d)(C\d+)"

ADDRESS_PATTERN = r"\b\d+\s+Main\b"

TRACKING_PATTERN = r"\bTRK\d+\b"

STATUS_PATTERN = (
    r"\bPending\b|\bShipped\b|\bDelivered\b|"
    r"\bCancelled\b|\bReturned\b"
)

PAYMENT_PATTERN = (
    r"\bCash\b|\bOnline\b|\bGift Card\b|"
    r"\bDebit Car\b|\bCredit Car\b|"
    r"\bDebit Card\b|\bCredit Card\b"
)

COUPON_PATTERN = r"\bWINTER1\b|\bSAVE10\b|\bFREESHIP\b"

REFERRAL_PATTERN = (
    r"\bFacebook\b|\bInstagram\b|\bGoogle\b|"
    r"\bEmail\b|\bReferral\b"
)

NUMBER_PATTERN = r"-?\d+(?:\.\d+)?"


# =========================================================
# 5. HELPER FUNCTIONS
# =========================================================

def clean_value(value):

    if pd.isna(value):
        return None

    if isinstance(value, str):
        value = value.strip()

        if value == "":
            return None

    return value


def get_cell(row, position):

    if position >= len(row):
        return None

    return clean_value(row.iloc[position])


def get_row_text(row):

    values = []

    for value in row:
        value = clean_value(value)

        if value is not None:
            values.append(str(value))

    return " ".join(values)


def extract_order_info(text):

    match = re.search(ORDER_PATTERN, text)

    if not match:
        return None

    return {
        "OrderID": match.group(1),
        "Date": None,
        "RawDate": match.group(2),
        "CustomerID": match.group(3)
    }


def extract_address(text):

    match = re.search(ADDRESS_PATTERN, text, re.IGNORECASE)

    return match.group(0).title() if match else None


def extract_payment(text):

    match = re.search(PAYMENT_PATTERN, text, re.IGNORECASE)

    if not match:
        return None

    payment = match.group(0).title()

    payment = payment.replace("Debit Car", "Debit Card")
    payment = payment.replace("Credit Car", "Credit Card")

    return payment


def extract_status(text):

    match = re.search(STATUS_PATTERN, text, re.IGNORECASE)

    return match.group(0).title() if match else None


def extract_tracking(text):

    match = re.search(TRACKING_PATTERN, text)

    return match.group(0) if match else None


def extract_coupon(text):

    match = re.search(COUPON_PATTERN, text, re.IGNORECASE)

    return match.group(0).upper() if match else None


def extract_referral(text):

    match = re.search(REFERRAL_PATTERN, text, re.IGNORECASE)

    return match.group(0).title() if match else None


def extract_number(value):

    if value is None:
        return None

    if isinstance(value, (int, float)):
        return float(value)

    match = re.search(NUMBER_PATTERN, str(value))

    return float(match.group(0)) if match else None


def extract_last_number(value):

    if value is None:
        return None

    if isinstance(value, (int, float)):
        return float(value)

    matches = re.findall(NUMBER_PATTERN, str(value))

    return float(matches[-1]) if matches else None


# =========================================================
# 6. START PROCESSING
# =========================================================

print("=" * 60)
print("DATASET RECONSTRUCTION STARTED")
print("=" * 60)

if not RAW_FILE.exists():
    raise FileNotFoundError(f"Excel file not found:\n{RAW_FILE}")

excel_file = pd.ExcelFile(RAW_FILE)

records = []
audit_records = []
sheet_record_counts = {}


# =========================================================
# 7. PROCESS ALL SHEETS
# =========================================================

for sheet_name in excel_file.sheet_names:

    print(f"Processing: {sheet_name}")

    df = pd.read_excel(
        excel_file,
        sheet_name=sheet_name,
        header=None
    )

    mapping = MAPPING.get(sheet_name)

    if mapping is None:
        print(f"WARNING: Mapping unavailable for {sheet_name}")
        continue

    sheet_count = 0

    for index, row in df.iterrows():

        row_text = get_row_text(row)
        order_info = extract_order_info(row_text)

        # Ignore headers and non-data rows
        if order_info is None:
            continue

        record = {column: None for column in STANDARD_COLUMNS}
        record.update(order_info)

        # Product information
        record["Product"] = get_cell(row, mapping["product"])

        record["Quantity"] = extract_number(
            get_cell(row, mapping["quantity"])
        )

        record["UnitPrice"] = extract_number(
            get_cell(row, mapping["unit_price"])
        )

        # Text information
        record["ShippingAddress"] = extract_address(row_text)
        record["PaymentMethod"] = extract_payment(row_text)
        record["OrderStatus"] = extract_status(row_text)
        record["TrackingNumber"] = extract_tracking(row_text)
        record["CouponCode"] = extract_coupon(row_text)
        record["ReferralSource"] = extract_referral(row_text)

        # Items in cart
        record["ItemsInCart"] = extract_number(
            get_cell(row, mapping["items"])
        )

        # Total price
        record["TotalPrice"] = extract_last_number(
            get_cell(row, mapping["total"])
        )

        # Source tracking
        record["SourceSheet"] = sheet_name
        record["SourceExcelRow"] = index + 1
        record["RawDate"] = order_info["RawDate"]
        record["RawRow"] = row_text

        # Missing-field audit
        missing_fields = [
            column for column in STANDARD_COLUMNS
            if record[column] is None
        ]

        audit_records.append({
            "SourceSheet": sheet_name,
            "SourceExcelRow": index + 1,
            "OrderID": record["OrderID"],
            "MissingFields": ", ".join(missing_fields),
            "RawRow": row_text
        })

        records.append(record)
        sheet_count += 1

    sheet_record_counts[sheet_name] = sheet_count


# =========================================================
# 8. CREATE DATAFRAME
# =========================================================

reconstructed_df = pd.DataFrame(records)
audit_df = pd.DataFrame(audit_records)

reconstructed_df = reconstructed_df.reindex(
    columns=STANDARD_COLUMNS + EXTRA_COLUMNS
)


# =========================================================
# 9. DATA VALIDATION
# =========================================================

# OrderID checks
missing_ids = reconstructed_df[
    reconstructed_df["OrderID"].isna()
]

unique_order_ids = reconstructed_df["OrderID"].nunique()

records_per_order = reconstructed_df["OrderID"].value_counts()

# Missing critical fields
critical_columns = [
    "Product", "Quantity", "UnitPrice",
    "ItemsInCart", "TotalPrice"
]

incomplete_records = reconstructed_df[
    reconstructed_df[critical_columns].isnull().any(axis=1)
]

# Invalid values
invalid_quantity = reconstructed_df[
    reconstructed_df["Quantity"].isna()
    | (reconstructed_df["Quantity"] <= 0)
]

invalid_unit_price = reconstructed_df[
    reconstructed_df["UnitPrice"].isna()
    | (reconstructed_df["UnitPrice"] < 0)
]

invalid_total = reconstructed_df[
    reconstructed_df["TotalPrice"].isna()
    | (reconstructed_df["TotalPrice"] < 0)
]

# Price validation
reconstructed_df["CalculatedTotal"] = (
    reconstructed_df["Quantity"]
    * reconstructed_df["UnitPrice"]
)

reconstructed_df["PriceMismatch"] = (
    (
        reconstructed_df["CalculatedTotal"]
        - reconstructed_df["TotalPrice"]
    ).abs() > 0.02
)

price_mismatch_records = reconstructed_df[
    reconstructed_df["PriceMismatch"]
]


# =========================================================
# 10. EXPORT DATASETS AND REPORTS
# =========================================================

dataset_file = OUTPUT_DIR / "reconstructed_dataset.csv"
cleaned_file = OUTPUT_DIR / "cleaned_dataset.csv"

audit_file = REPORT_DIR / "reconstruction_audit.csv"
validation_file = REPORT_DIR / "reconstruction_validation.txt"

# Full reconstructed dataset with source information
reconstructed_df.to_csv(dataset_file, index=False)

# Final dataset with standard columns only
cleaned_df = reconstructed_df[STANDARD_COLUMNS].copy()
cleaned_df.to_csv(cleaned_file, index=False)

# Audit file
audit_df.to_csv(audit_file, index=False)


# =========================================================
# 11. GENERATE VALIDATION REPORT
# =========================================================

with open(validation_file, "w", encoding="utf-8") as file:

    file.write("DATASET RECONSTRUCTION & CLEANING REPORT\n")
    file.write("=" * 60 + "\n\n")

    file.write(f"Sheets processed: {len(excel_file.sheet_names)}\n")
    file.write(f"Total records: {len(reconstructed_df)}\n")
    file.write(f"Total columns in cleaned dataset: {len(STANDARD_COLUMNS)}\n")
    file.write(f"Unique OrderIDs: {unique_order_ids}\n")
    file.write(f"Missing OrderIDs: {len(missing_ids)}\n")
    file.write(f"Incomplete records: {len(incomplete_records)}\n")
    file.write(f"Invalid Quantity: {len(invalid_quantity)}\n")
    file.write(f"Invalid UnitPrice: {len(invalid_unit_price)}\n")
    file.write(f"Invalid TotalPrice: {len(invalid_total)}\n")
    file.write(f"Price mismatches: {len(price_mismatch_records)}\n\n")

    file.write("RECORDS PER ORDERID\n")
    file.write("-" * 40 + "\n")
    file.write(records_per_order.to_string())
    file.write("\n\n")

    file.write("RECORDS PER SHEET\n")
    file.write("-" * 40 + "\n")
    file.write(pd.Series(sheet_record_counts).to_string())
    file.write("\n\n")

    file.write("MISSING VALUES PER COLUMN\n")
    file.write("-" * 40 + "\n")
    file.write(cleaned_df.isnull().sum().to_string())
    file.write("\n\n")

    file.write("INCOMPLETE RECORDS\n")
    file.write("-" * 40 + "\n")

    if incomplete_records.empty:
        file.write("No incomplete records found.\n")
    else:
        file.write(
            incomplete_records[
                ["OrderID", "SourceSheet", "SourceExcelRow"]
            ].to_string(index=False)
        )

    file.write("\n\nPRICE MISMATCH RECORDS\n")
    file.write("-" * 40 + "\n")

    if price_mismatch_records.empty:
        file.write("No price mismatches found.\n")
    else:
        file.write(
            price_mismatch_records[
                [
                    "OrderID", "Quantity", "UnitPrice",
                    "TotalPrice", "CalculatedTotal"
                ]
            ].to_string(index=False)
        )

    file.write("\n\nDATA QUALITY NOTES\n")
    file.write("-" * 40 + "\n")
    file.write(
        "OrderID values repeat in the source dataset and are not unique keys.\n"
    )
    file.write(
        "Date values were not reconstructed because source dates are truncated.\n"
    )
    file.write(
        "Missing values were preserved and not guessed or artificially filled.\n"
    )
    file.write(
        "CouponCode missing values may indicate orders without coupons.\n"
    )


# =========================================================
# 12. FINAL SUMMARY
# =========================================================

print("\n" + "=" * 60)
print("RECONSTRUCTION & CLEANING COMPLETED")
print("=" * 60)

print(f"Sheets processed: {len(excel_file.sheet_names)}")
print(f"Total records: {len(reconstructed_df)}")
print(f"Unique OrderIDs: {unique_order_ids}")
print(f"Incomplete records: {len(incomplete_records)}")
print(f"Price mismatches: {len(price_mismatch_records)}")

print("\nMissing values in cleaned dataset:")
print(cleaned_df.isnull().sum().to_string())

print("\nCleaned dataset preview:")
print(cleaned_df.head().to_string(index=False))

print("\nGenerated files:")
print(cleaned_file)
print(dataset_file)
print(audit_file)
print(validation_file)

print("\nScript finished successfully!")
