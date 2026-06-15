# Excel Sales Data Cleaner & Report Generator

A Python script that cleans messy sales data (inconsistent text, mixed date formats, duplicates, missing/negative values) and generates a summary report with live Excel formulas.

## Features
- Standardizes inconsistent text (e.g., "north" / "NORTH " -> "North")
- Parses mixed date formats into one consistent format
- Removes duplicate rows
- Fixes negative/missing revenue values
- Generates a "Summary" sheet with revenue totals by Region, Product, and Salesperson — using live SUMIF formulas, so totals update automatically if data changes

## How to Use
1. Place your sales data Excel file in the same folder as the script (named `sales_data_sample.xlsx`, or update `INPUT_FILE` in the script).
2. Run:

3. Open `sales_data_cleaned.xlsx` to view the cleaned data and summary report.

## Output
- **Cleaned Data** sheet: standardized, deduplicated data
- **Summary** sheet: revenue breakdowns by Region, Product, and Salesperson with live formulas