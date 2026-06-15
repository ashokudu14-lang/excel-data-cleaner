import pandas as pd
from openpyxl import load_workbook

# === SETTINGS ===
INPUT_FILE = r"C:\Users\lucky\OneDrive\Desktop\Excel Automation\sales_data_sample.xlsx"
OUTPUT_FILE = r"C:\Users\lucky\OneDrive\Desktop\Excel Automation\sales_data_cleaned.xlsx"

def clean_data(df):
    # Standardize text columns: trim spaces, fix capitalization
    df["Region"] = df["Region"].str.strip().str.title()
    df["Product"] = df["Product"].str.strip().str.title()
    df["Salesperson"] = df["Salesperson"].str.strip()

    # Standardize dates (handles both YYYY-MM-DD and DD/MM/YYYY)
    def parse_date(val):
        for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
            try:
                return pd.to_datetime(val, format=fmt)
            except (ValueError, TypeError):
                continue
        return pd.NaT

    df["Date"] = df["Date"].apply(parse_date)

    # Remove exact duplicate rows
    df = df.drop_duplicates()

    # Fix negative revenue (data entry errors -> make positive)
    df["Revenue"] = df["Revenue"].abs()

    # Fill missing Quantity/Revenue with 0 (or you could drop these rows instead)
    df["Quantity"] = df["Quantity"].fillna(0)
    df["Revenue"] = df["Revenue"].fillna(0)

    # Recalculate Revenue where it's 0 but Quantity and Unit Price exist
    mask = (df["Revenue"] == 0) & (df["Quantity"] > 0)
    df.loc[mask, "Revenue"] = df.loc[mask, "Quantity"] * df.loc[mask, "Unit Price"]

    return df.reset_index(drop=True)

def write_report(df, output_file):
    # Write cleaned data to "Cleaned Data" sheet
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Cleaned Data", index=False)

    # Now open it with openpyxl to add a Summary sheet with FORMULAS
    wb = load_workbook(output_file)
    data_sheet = wb["Cleaned Data"]
    summary = wb.create_sheet("Summary")

    n_rows = data_sheet.max_row  # includes header row

    # --- Revenue by Region ---
    summary["A1"] = "Revenue by Region"
    regions = sorted(df["Region"].unique())
    row = 2
    for region in regions:
        summary[f"A{row}"] = region
        # SUMIF: sum Revenue (col G) where Region (col B) matches
        summary[f"B{row}"] = (
            f'=SUMIF(\'Cleaned Data\'!B2:B{n_rows},A{row},'
            f'\'Cleaned Data\'!G2:G{n_rows})'
        )
        row += 1

    # --- Revenue by Product ---
    start = row + 2
    summary[f"A{start - 1}"] = "Revenue by Product"
    products = sorted(df["Product"].unique())
    row = start
    for product in products:
        summary[f"A{row}"] = product
        summary[f"B{row}"] = (
            f'=SUMIF(\'Cleaned Data\'!D2:D{n_rows},A{row},'
            f'\'Cleaned Data\'!G2:G{n_rows})'
        )
        row += 1

    # --- Revenue by Salesperson ---
    start2 = row + 2
    summary[f"A{start2 - 1}"] = "Revenue by Salesperson"
    salespeople = sorted(df["Salesperson"].unique())
    row = start2
    for person in salespeople:
        summary[f"A{row}"] = person
        summary[f"B{row}"] = (
            f'=SUMIF(\'Cleaned Data\'!C2:C{n_rows},A{row},'
            f'\'Cleaned Data\'!G2:G{n_rows})'
        )
        row += 1

    # --- Grand Total ---
    total_row = row + 2
    summary[f"A{total_row}"] = "Grand Total Revenue"
    summary[f"B{total_row}"] = f"=SUM('Cleaned Data'!G2:G{n_rows})"

    summary.column_dimensions["A"].width = 25
    summary.column_dimensions["B"].width = 15

    wb.save(output_file)

if __name__ == "__main__":
    df = pd.read_excel(INPUT_FILE)
    cleaned = clean_data(df)
    write_report(cleaned, OUTPUT_FILE)
    print(f"Done! Cleaned data + summary saved to {OUTPUT_FILE}")