"""
extract_vendors.py
Reads the vendor assessment workbook and writes inputs/vendors_raw.csv.
Prints a summary with vendor count and total spend.
"""

import csv
import pathlib
import openpyxl

BASE_DIR   = pathlib.Path(__file__).resolve().parent.parent
INPUT_FILE = BASE_DIR / "inputs" / "Vendor Analysis Assessment \u2013 AJShreim.xlsx"
OUTPUT_CSV = BASE_DIR / "inputs" / "vendors_raw.csv"

def main():
    print(f"Reading: {INPUT_FILE}")
    wb = openpyxl.load_workbook(INPUT_FILE, read_only=True, data_only=True)
    ws = wb["Vendor Analysis Assessment"]

    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]                          # ('Vendor Name', 'Department', 'Last 12 months Cost (USD)', ...)
    data   = [r for r in rows[1:] if r[0] is not None]

    # Write CSV with just the two key columns
    with open(OUTPUT_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["vendor_name", "last_12m_cost_usd"])
        for row in data:
            vendor_name = str(row[0]).strip()
            cost        = float(row[2]) if row[2] is not None else 0.0
            writer.writerow([vendor_name, f"{cost:.6f}"])

    # Summary
    total_spend  = sum(float(r[2]) for r in data if r[2] is not None)
    vendor_count = len(data)

    print(f"\n{'='*45}")
    print(f"  Vendors extracted : {vendor_count:>6,}")
    print(f"  Total spend (USD) : ${total_spend:>15,.2f}")
    print(f"{'='*45}")
    print(f"\nOutput written to: {OUTPUT_CSV}")

if __name__ == "__main__":
    main()
