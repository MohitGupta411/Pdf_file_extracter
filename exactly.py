import pdfplumber
import pandas as pd
from pathlib import Path
from collections import defaultdict

def normalize_table(df, max_cols):
    """Ensure all tables have the same number of columns by padding with blanks."""
    current_cols = len(df.columns)
    if current_cols < max_cols:
        for i in range(current_cols, max_cols):
            df[i] = ""
    return df

def extract_tables_to_excel(output_excel_path):
    # Use strict line-based detection to preserve table structure
    table_settings = table_settings = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 8,
    "join_tolerance": 8,
    "edge_min_length": 8,
    
}


    tables_dict = defaultdict(list)

    while True:
        file_path = input("Enter the full path to a PDF file (or press Enter to finish): ").strip()
        if not file_path:
            break

        year = input("Enter the calendar year (e.g., 2025): ").strip()
        month = input("Enter the calendar month (e.g., January): ").strip()

        pdf_file = Path(file_path)
        if not pdf_file.exists() or pdf_file.suffix.lower() != '.pdf':
            print("❌ Invalid PDF file. Try again.")
            continue

        print(f"📂 Processing: {pdf_file}")
        with pdfplumber.open(pdf_file) as pdf:
            table_index = 1
            max_cols = 0
            all_page_tables = []

            # First pass: determine the max column count
            for page_num, page in enumerate(pdf.pages, start=1):
                tables = page.extract_tables(table_settings=table_settings)
                for table in tables:
                    df = pd.DataFrame(table)
                    if not df.empty:
                        max_cols = max(max_cols, len(df.columns))
                        all_page_tables.append(df)

            if not all_page_tables:
                print("⚠ No tables found in this PDF.")
                continue

            # Second pass: normalize and append calendar info
            for df in all_page_tables:
                df = normalize_table(df, max_cols)
                df["Calendar Year"] = year
                df[""] = ""  # spacer column
                df["Calendar Month"] = month

                # Add 2 empty rows between blocks
                gap_df = pd.DataFrame([[""] * len(df.columns), [""] * len(df.columns)], columns=df.columns)

                block = pd.concat([df, gap_df], ignore_index=True)
                tables_dict[table_index].append(block)
                table_index += 1

    # Write to Excel
    if tables_dict:
        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            for idx, dfs in tables_dict.items():
                combined_df = pd.concat(dfs, ignore_index=True)
                sheet_name = f"Table{idx}"
                combined_df.to_excel(writer, sheet_name=sheet_name, index=False, header=True)
        print(f"\n✅ All tables saved to: {output_excel_path}")
    else:
        print("⚠ No tables were found in any PDFs.")

# ==== MAIN ====
if __name__ == "__main__":
    output_excel_path = Path.home() / "OneDrive" / "Desktop" / "output_tables.xlsx"
    extract_tables_to_excel(output_excel_path)
