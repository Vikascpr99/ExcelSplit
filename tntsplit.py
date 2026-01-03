import os
import pandas as pd

INPUT_DIR = "data/input"
OUTPUT_DIR = "data/output"
OUTPUT_DIR_SPP = "data/output/SPP"
OUTPUT_DIR_GND = "data/output/GND"
OUTPUT_DIR_3DS = "data/output/3DS"
OUTPUT_DIR_Server = "data/output/Server"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def format_zip(zip_code):
    """Format ZIP code to 5-digit string."""
    try:
        digits = ''.join(filter(str.isdigit, str(zip_code)))
        return f"{int(digits):05d}"
    except:
        return ""

def process_excel(file_path):
    xls = pd.ExcelFile(file_path)
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        df.columns = [str(col).strip() for col in df.columns]  # Clean column names

        # Skip header row if needed
        df = df.iloc[0:]

        # Check required columns
        required = ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]
        if not all(col in df.columns for col in required):
            print(f"Skipping {sheet_name} in {file_path} — missing required columns.")
            continue

        # Build output DataFrame
        out_df = pd.DataFrame()
        out_df["Origin"] = df["Origin"].apply(format_zip)
        out_df["From"] = df["Dest Zip"].apply(format_zip)
        out_df["To"] = df["Dest Zip"].apply(format_zip)
        out_df["Transit Days"] = df["TNTDAYS"]
        out_df["Saturday Delivery"] = df["SAT_GND"]
        out_df["Sunday Delivery"] = ""

        out_df.drop_duplicates(inplace=True)

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_processed.xlsx"
        output_path = os.path.join(OUTPUT_DIR_GND, output_name)
        out_df.to_excel(output_path, index=False)
        print(f"Created: {output_name}")

# TNT for 3DS files for Local
def process_excel_3DS(file_path):
    xls = pd.ExcelFile(file_path)
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        df.columns = [str(col).strip() for col in df.columns]  # Clean column names

        # Skip header row if needed
        df = df.iloc[0:]

        # Check required columns
        required = ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]
        if not all(col in df.columns for col in required):
            print(f"Skipping {sheet_name} in {file_path} — missing required columns.")
            continue

        # Build output DataFrame
        out_df = pd.DataFrame()
        out_df["Origin"] = df["Origin"].apply(format_zip)
        out_df["From"] = df["Dest Zip"].apply(format_zip)
        out_df["To"] = df["Dest Zip"].apply(format_zip)
        out_df["Transit Days"] = "3"
        out_df["Saturday Delivery"] = df["SAT_GND"]
        out_df["Sunday Delivery"] = ""

        out_df.drop_duplicates(inplace=True)

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_3DS.xlsx"
        output_path = os.path.join(OUTPUT_DIR_3DS, output_name)
        out_df.to_excel(output_path, index=False)
        print(f"Created: {output_name}")

# TNT for SPP files have slightly different column names
def process_excel_spp(file_path):
    xls = pd.ExcelFile(file_path)
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        df.columns = [str(col).strip() for col in df.columns]  # Clean column names

        # Skip header row if needed
        df = df.iloc[0:]

        # Check required columns
        required = ["Origin", "Dest Zip", "SurePost GND TNT", "SAT_GND"]
        if not all(col in df.columns for col in required):
            print(f"Skipping {sheet_name} in {file_path} — missing required columns.")
            continue

        # Build output DataFrame
        out_df = pd.DataFrame()
        out_df["Origin"] = df["Origin"].apply(format_zip)
        out_df["From"] = df["Dest Zip"].apply(format_zip)
        out_df["To"] = df["Dest Zip"].apply(format_zip)
        out_df["Transit Days"] = df["SurePost GND TNT"]
        out_df["Saturday Delivery"] = ""
        out_df["Sunday Delivery"] = ""

        out_df.drop_duplicates(inplace=True)

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_SPP_processed.xlsx"
        output_path = os.path.join(OUTPUT_DIR_SPP, output_name)
        out_df.to_excel(output_path, index=False)
        print(f"Created: {output_name}")

# TNT For server
def process_excel_server(file_path):
    xls = pd.ExcelFile(file_path)
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        df.columns = [str(col).strip() for col in df.columns]  # Clean column names

        # Skip header row if needed
        df = df.iloc[0:]

        # Check required columns
        required = ["Origin", "Dest Zip", "TNTDAYS", "SAT_GND"]
        if not all(col in df.columns for col in required):
            print(f"Skipping {sheet_name} in {file_path} — missing required columns.")
            continue

        # Build output DataFrame
        out_df = pd.DataFrame()
        out_df["To"] = df["Dest Zip"].apply(format_zip)
        out_df["Transit Days"] = pd.to_numeric(df["TNTDAYS"], errors="coerce").astype("Int64")

        out_df.drop_duplicates(inplace=True)
        

        output_name = f"{os.path.splitext(os.path.basename(file_path))[0]}_{sheet_name}_server.xlsx"
        output_path = os.path.join(OUTPUT_DIR, output_name)

        # out_df.to_excel(output_path, index=False)

        output_path = os.path.join(OUTPUT_DIR_Server, output_name.replace(".xlsx", ".csv"))
        out_df.to_csv(output_path, index=False, header=False)


        print(f"Created: {output_name}")


def main():
    for filename in os.listdir(INPUT_DIR):
        if filename.lower().endswith(".xlsx"):
            process_excel(os.path.join(INPUT_DIR, filename))
            process_excel_spp(os.path.join(INPUT_DIR, filename))
            process_excel_server(os.path.join(INPUT_DIR, filename))
        if filename.lower().endswith(".xlsx") and "macys cfc tnt" in filename.lower():
            process_excel_3DS(os.path.join(INPUT_DIR, filename))    
    print("All files processed.")

if __name__ == "__main__":
    main()
