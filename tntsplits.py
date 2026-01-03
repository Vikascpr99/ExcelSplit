import os
import pandas as pd
from multiprocessing import Pool

INPUT_DIR = "data/input"
OUTPUT_DIR = "data/output"
OUTPUT_DIR_SPP = "data/output/SPP"
OUTPUT_DIR_GND = "data/output/GND"
OUTPUT_DIR_3DS = "data/output/3DS"
OUTPUT_DIR_Server = "data/output/Server"

for d in [OUTPUT_DIR, OUTPUT_DIR_SPP, OUTPUT_DIR_GND, OUTPUT_DIR_3DS, OUTPUT_DIR_Server]:
    os.makedirs(d, exist_ok=True)

def format_zip(zip_code):
    try:
        digits = ''.join(filter(str.isdigit, str(zip_code)))
        return f"{int(digits):05d}"
    except:
        return ""

def process_file(file_path):
    xls = pd.ExcelFile(file_path, engine="openpyxl")
    base_name = os.path.splitext(os.path.basename(file_path))[0]

    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        df.columns = [str(col).strip() for col in df.columns]

        # --- GND ---
        if all(col in df.columns for col in ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]):
            out_df = pd.DataFrame({
                "Origin": df["Origin"].apply(format_zip),
                "From": df["Dest Zip"].apply(format_zip),
                "To": df["Dest Zip"].apply(format_zip),
                "Transit Days": pd.to_numeric(df["TNTDAYS"], errors="coerce").fillna(0).round().astype(int),
                "Saturday Delivery": df["SAT_GND"],
                "Sunday Delivery": ""
            }).drop_duplicates()
            out_df.to_excel(os.path.join(OUTPUT_DIR_GND, f"{base_name}_{sheet_name}_processed.xlsx"), index=False)

        # --- SPP ---
        if all(col in df.columns for col in ["Origin", "Dest Zip", "SurePost GND TNT", "SAT_GND"]):
            out_df = pd.DataFrame({
                "Origin": df["Origin"].apply(format_zip),
                "From": df["Dest Zip"].apply(format_zip),
                "To": df["Dest Zip"].apply(format_zip),
                "Transit Days": pd.to_numeric(df["SurePost GND TNT"], errors="coerce").fillna(0).round().astype(int),
                "Saturday Delivery": "",
                "Sunday Delivery": ""
            }).drop_duplicates()
            out_df.to_excel(os.path.join(OUTPUT_DIR_SPP, f"{base_name}_{sheet_name}_SPP_processed.xlsx"), index=False)

        # --- Server ---
        if all(col in df.columns for col in ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]):
            out_df = pd.DataFrame({
                "To": df["Dest Zip"].apply(format_zip),
                "Transit Days": pd.to_numeric(df["TNTDAYS"], errors="coerce").fillna(0).round().astype(int)
            }).drop_duplicates()
            out_df.to_csv(os.path.join(OUTPUT_DIR_Server, f"{base_name}_{sheet_name}_server.csv"), index=False, header=False)

        # --- 3DS (only for Macys CFC TNT files) ---
        if "macys cfc tnt" in base_name.lower() and all(col in df.columns for col in ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]):
            out_df = pd.DataFrame({
                "Origin": df["Origin"].apply(format_zip),
                "From": df["Dest Zip"].apply(format_zip),
                "To": df["Dest Zip"].apply(format_zip),
                "Transit Days": 3,
                "Saturday Delivery": df["SAT_GND"],
                "Sunday Delivery": ""
            }).drop_duplicates()
            out_df.to_excel(os.path.join(OUTPUT_DIR_3DS, f"{base_name}_{sheet_name}_3DS.xlsx"), index=False)

    print(f"Processed: {base_name}")

def main():
    files = [os.path.join(INPUT_DIR, f) for f in os.listdir(INPUT_DIR) if f.lower().endswith(".xlsx")]
    # Use multiprocessing to process files in parallel
    with Pool(processes=4) as pool:  # 4 workers (safe for 8GB RAM)
        pool.map(process_file, files)
    print("All files processed.")

if __name__ == "__main__":
    main()
