import os
import pandas as pd
from concurrent.futures import ProcessPoolExecutor

INPUT_DIR = "data/input"
OUTPUT_DIR = "data/output"
OUTPUT_DIR_SPP = "data/output/SPP"
OUTPUT_DIR_GND = "data/output/GND"
OUTPUT_DIR_3DS = "data/output/3DS"
OUTPUT_DIR_Server = "data/output/Server"

# Ensure directories exist
for d in [OUTPUT_DIR, OUTPUT_DIR_SPP, OUTPUT_DIR_GND, OUTPUT_DIR_3DS, OUTPUT_DIR_Server]:
    os.makedirs(d, exist_ok=True)

def format_zip(zip_code):
    """Format ZIP code to 5-digit string."""
    try:
        digits = ''.join(filter(str.isdigit, str(zip_code)))
        return f"{int(digits):05d}"
    except:
        return ""

def load_sheets(file_path):
    """Load all sheets once per file."""
    xls = pd.ExcelFile(file_path)
    return {name: xls.parse(name) for name in xls.sheet_names}

def process_excel(sheets, file_path):
    for sheet_name, df in sheets.items():
        df.columns = [str(col).strip() for col in df.columns]

        required = ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]
        if not all(col in df.columns for col in required):
            continue

        out_df = pd.DataFrame({
            "Origin": df["Origin"].apply(format_zip),
            "From": df["Dest Zip"].apply(format_zip),
            "To": df["Dest Zip"].apply(format_zip),
            "Transit Days": df["TNTDAYS"],
            "Saturday Delivery": df["SAT_GND"],
            "Sunday Delivery": ""
        }).drop_duplicates()

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_processed.xlsx"
        out_df.to_excel(os.path.join(OUTPUT_DIR_GND, output_name), index=False, engine="openpyxl")
        print(f"Created: {output_name}")

def process_excel_3DS(sheets, file_path):
    for sheet_name, df in sheets.items():
        df.columns = [str(col).strip() for col in df.columns]

        required = ["Origin", "Dest Zip", "TNTDAYS", "SAT_3DS"]
        if not all(col in df.columns for col in required):
            continue

        out_df = pd.DataFrame({
            "Origin": df["Origin"].apply(format_zip),
            "From": df["Dest Zip"].apply(format_zip),
            "To": df["Dest Zip"].apply(format_zip),
            "Transit Days": "3",
            "Saturday Delivery": df["SAT_3DS"],
            "Sunday Delivery": ""
        }).drop_duplicates()

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_3DS.xlsx"
        out_df.to_excel(os.path.join(OUTPUT_DIR_3DS, output_name), index=False, engine="openpyxl")
        print(f"Created: {output_name}")

def process_excel_spp(sheets, file_path):
    for sheet_name, df in sheets.items():
        df.columns = [str(col).strip() for col in df.columns]

        required = ["Origin", "Dest Zip", "SurePost GND TNT", "SAT_GND"]
        if not all(col in df.columns for col in required):
            continue

        out_df = pd.DataFrame({
            "Origin": df["Origin"].apply(format_zip),
            "From": df["Dest Zip"].apply(format_zip),
            "To": df["Dest Zip"].apply(format_zip),
            "Transit Days": df["SurePost GND TNT"],
            "Saturday Delivery": "",
            "Sunday Delivery": ""
        }).drop_duplicates()

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_SPP_processed.xlsx"
        out_df.to_excel(os.path.join(OUTPUT_DIR_SPP, output_name), index=False, engine="openpyxl")
        print(f"Created: {output_name}")

def process_excel_server(sheets, file_path):
    for sheet_name, df in sheets.items():
        df.columns = [str(col).strip() for col in df.columns]

        required = ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]
        if not all(col in df.columns for col in required):
            continue

        out_df = pd.DataFrame({
            "To": df["Dest Zip"].apply(format_zip),
            "Transit Days": pd.to_numeric(df["TNTDAYS"], errors="coerce").astype("Int64")
        }).drop_duplicates()


        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_server.csv" 
        output_path = os.path.join(OUTPUT_DIR_Server, output_name.replace(".xlsx", ".csv"))
        out_df.to_csv(output_path, index=False, header=False)
        print(f"Created: {output_name}")

def process_all(file_path):
    sheets = load_sheets(file_path)
    process_excel(sheets, file_path)
    process_excel_spp(sheets, file_path)
    process_excel_server(sheets, file_path)
    if "macys cfc tnt" in file_path.lower():
        process_excel_3DS(sheets, file_path)

def main():
    files = [os.path.join(INPUT_DIR, f) for f in os.listdir(INPUT_DIR) if f.lower().endswith(".xlsx")]
    with ProcessPoolExecutor() as executor:
        executor.map(process_all, files)
    print("All files processed.")

if __name__ == "__main__":
    main()
