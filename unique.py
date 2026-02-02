import pandas as pd
import os
import glob
import sys
import time

# --- CONFIGURATION ---
INPUT_DIR = "input"
OUTPUT_DIR = "output"

def process_file(file_path):
    """Processes a single file and saves it to the output directory."""
    try:
        filename = os.path.basename(file_path)
        print(f"\n--- Processing: {filename} ---")
        
        # Load file
        if filename.endswith('.xlsx') or filename.endswith('.xls'):
            # First, check if the first row is actually the header.
            # If not, try common offsets (header=1)
            df = pd.read_excel(file_path)
            if 'IP/Domain' not in [str(c).strip() for c in df.columns]:
                print(f"Standard header not found in {filename}, attempting to find header row...")
                df = pd.read_excel(file_path, header=1)
        elif filename.endswith('.csv'):
            df = pd.read_csv(file_path)
        else:
            return

        # Drop columns that are completely empty (like column 0 in your file)
        df = df.dropna(axis=1, how='all')
        
        # Normalize column names
        df.columns = df.columns.astype(str).str.strip()

        if "IP/Domain" not in df.columns:
            print(f" Critical Error: Could not find 'IP/Domain' column in {filename}.")
            return

        # Helper functions
        def uniq_join(series):
            # Clean, unique, and sorted join
            parts = series.dropna().astype(str).str.strip()
            unique_parts = sorted(set([p for p in parts if p]))
            return " | ".join(unique_parts)

        def first_valid(series):
            s = series.dropna()
            return s.iloc[0] if not s.empty else ""

        # Build Aggregation Map
        agg_map = {}
        
        # Mapping rules per user request
        join_cols = ["Associated IP/Domain", "Database Name", "Reason", "Remarks", "Checked on"]
        sum_cols = ["vendor_count"]
        # Everything else defaults to first_valid

        for col in df.columns:
            if col == "IP/Domain":
                continue
            if col in join_cols:
                agg_map[col] = uniq_join
            elif col in sum_cols:
                agg_map[col] = "sum"
            else:
                agg_map[col] = first_valid

        # Grouping
        result = df.groupby("IP/Domain", dropna=False).agg(agg_map).reset_index()

        # Save to output folder
        output_filename = os.path.splitext(filename)[0] + "_Unique.xlsx"
        output_path = os.path.join(OUTPUT_DIR, output_filename)
        
        result.to_excel(output_path, index=False)
        print(f" Success! Saved to: {output_path}")
        print(f"Stats: {len(df)} rows -> {len(result)} unique rows.")

    except Exception as e:
        import traceback
        print(f" Error processing {file_path}:")
        print(e)
        # traceback.print_exc() # Optional: for full debug

def main():
    # Ensure directories exist
    os.makedirs(INPUT_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print("==============================================")
    print("  IP/Domain Uniqueness Utility (Folder Mode)  ")
    print("==============================================")
    print(f"Watching folder: {os.path.abspath(INPUT_DIR)}")
    print(f"Output folder:   {os.path.abspath(OUTPUT_DIR)}")
    print("----------------------------------------------")

    # Find files in input folder
    extensions = ['*.xlsx', '*.xls', '*.csv']
    files_to_process = []
    for ext in extensions:
        files_to_process.extend(glob.glob(os.path.join(INPUT_DIR, ext)))

    if not files_to_process:
        print("No files found in the 'input' folder.")
        print("Please drop your Excel/CSV files into the 'input' directory and run this script again.")
        return

    print(f"Found {len(files_to_process)} file(s). Starting processing...")
    
    for f in files_to_process:
        process_file(f)

    print("\nProcessing complete.")

if __name__ == "__main__":
    main()
