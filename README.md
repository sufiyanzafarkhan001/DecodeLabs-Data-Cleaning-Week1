
# Data Cleaning Project – DecodeLabs

## Project Overview
This project focuses on cleaning, reconstructing, and validating a raw e-commerce dataset provided as part of the DecodeLabs Data Analytics Internship – Week 1.

The original dataset was stored across multiple Excel sheets with inconsistent structures, formatting issues, missing values, and data quality problems.

## Objectives
- Inspect and understand the raw dataset.
- Reconstruct data from multiple Excel sheets.
- Standardize column names and data formats.
- Identify and handle missing values.
- Clean payment method inconsistencies.
- Validate numerical values and prices.
- Generate a structured and analysis-ready dataset.

## Tools & Technologies
- Python
- Pandas
- Excel
- VS Code
- Git & GitHub

## Project Structure
```text
Decode labs_wek1_Data_Cleaning/
│
├── data/
│   ├── raw/
│   │   └── Dataset for Data Analytics - Google Sheets.xlsx
│   └── cleaned/
│       ├── cleaned_dataset.csv
│       └── reconstructed_dataset.csv
│
├── src/
│   └── Python data cleaning scripts
│
├── reports/
│   ├── reconstruction_audit.csv
│   └── reconstruction_validation.txt
│
└── README.md
```

## Data Cleaning Process
1. Inspected the raw Excel workbook and its sheets.
2. Analyzed sheet structures, column patterns, and data layouts.
3. Reconstructed records from 33 sheets.
4. Standardized column names and payment methods.
5. Extracted and normalized shipping addresses.
6. Identified missing and incomplete records.
7. Validated quantity, unit price, and total price.
8. Exported cleaned data and validation reports.

## Dataset Summary
- Total records: 1,200
- Sheets processed: 33
- Order IDs: 12
- Missing dates: 1,200
- Incomplete records: 2
- Price mismatches: 0

## Key Findings
- The dataset contains 1,200 records reconstructed from 33 Excel sheets.
- Order IDs repeat across multiple records and are not unique identifiers.
- Date values were truncated in the source data and could not be reliably recovered.
- Two records contain incomplete product and numerical information.
- Payment method values were standardized.
- No price mismatches were detected in the available data.
- Missing coupon codes may represent orders without coupons.

## Output Files
- `cleaned_dataset.csv` – Cleaned dataset containing 14 standardized columns.
- `reconstructed_dataset.csv` – Reconstructed dataset containing additional audit and validation columns.
- `reconstruction_audit.csv` – Record-level reconstruction audit.
- `reconstruction_validation.txt` – Data quality validation summary.

## Limitations
- Original date information was incomplete and could not be recovered.
- Two records contain missing product-related and numerical values.
- Missing coupon codes were retained because they may represent legitimate cases.

## Conclusion
The raw dataset was successfully reconstructed, cleaned, and validated using Python and Pandas. The resulting dataset is structured and suitable for further exploratory data analysis and visualization.

---

**Project completed as part of the DecodeLabs Data Analytics Internship – Week 1.**
