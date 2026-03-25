import os
import pandas as pd

# Paths
reference_path = r"C:\pfizer\static-file\payer_portal_reference_mod.csv"
excel_folder = r"C:\pfizer\dynamic-file\medical-rebates"
output_path = r"C:\pfizer\result\final_output.csv"

# ---------- STEP 1: Read reference ----------
df_ref = pd.read_csv(reference_path)

# Clean column names
df_ref.columns = df_ref.columns.str.strip().str.lower()

# Filter required files
excel_files = df_ref[
    df_ref["script"].str.upper() == "MEDICAL_REBATES"
]["file_name"].tolist()

print("Files from reference:", excel_files)

# ---------- STEP 2: Process files ----------
df_list = []

for file_name in excel_files:

    full_path = os.path.join(excel_folder, file_name)

    if not os.path.isfile(full_path):
        print(f"File not found: {full_path}")
        continue

    print("Reading:", full_path)

    try:
        # Read Excel
        pdf = pd.read_excel(
            full_path,
            sheet_name='Detail',
            header=7,
            skipfooter=1,
            engine="openpyxl"
        )

        # Clean column names
        pdf.columns = pdf.columns.str.strip()

        # Select required columns (CORRECT ones)
        pdf = pdf[[
            "Carrier ID",
            "Carrier Name",
            "NDC11 #",
            "NDC 11 Description",
            "Product Description",
            "Derived Drug Quantity",   # ✅ correct column
            "Filled Date",
            "WAC Price Amount"
        ]]

        # Rename columns
        pdf.rename(columns={
            'Carrier ID': 'Carrier_ID',
            'Carrier Name': 'Carrier_Name',
            'NDC11 #': 'NDC11',
            'NDC 11 Description': 'NDC_11_Description',
            'Product Description': 'Product_Description',
            'Derived Drug Quantity': 'Derived_Drug_Quantity',
            'Filled Date': 'Filled_Date',
            'WAC Price Amount': 'WAC_Price_Amount'
        }, inplace=True)

        # Transform date
        pdf["Fill_Date"] = pd.to_datetime(
            pdf["Filled_Date"], errors='coerce'
        ).dt.strftime('%Y-%m-%d')

        pdf.drop(columns=["Filled_Date"], inplace=True)

        # Add metadata columns
        source = file_name.split('-')[-1].split('.')[0]

        pdf["Source"] = source
        pdf["Brand"] = source
        pdf["Formulary_id"] = ""
        pdf["Formulary_name"] = ""
        pdf["RX"] = ""
        pdf["Channel"] = "Medical"
        pdf["Payer_name"] = "ESI Medical"

        df_list.append(pdf)

    except Exception as e:
        print(f"Error processing {file_name}: {e}")

# ---------- STEP 3: Combine ----------
if not df_list:
    raise ValueError("No dataframes created — check input files")

final_df = pd.concat(df_list, ignore_index=True)

# ---------- STEP 4: Final rename ----------
final_df.rename(columns={
    "Product_Description": "Product",
    "Carrier_ID": "Plan_Id",
    "Carrier_Name": "Plan_Name",
    "NDC11": "NDC_Number",
    "NDC_11_Description": "NDC_Name",
    "Derived_Drug_Quantity": "Units",
    "WAC_Price_Amount": "WAC"
}, inplace=True)

# ---------- STEP 5: Save ----------
final_df.to_csv(output_path, index=False)

print("Saved to:", output_path)
print(final_df.head(15))