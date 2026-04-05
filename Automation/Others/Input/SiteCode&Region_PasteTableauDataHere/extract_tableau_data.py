import pandas as pd

# Input and output file paths
input_file = "MasterTableauExport.xlsx"
output_file = "TableauDashboardData.csv"

# Columns we want to extract
target_columns = ["Computer Name", "Ctrl Stts Cd", "Site Code", "Lst Hrt Bt Dt"]

def extract_from_all_sheets(input_file, output_file, target_columns):
    try:
        # Load all sheets
        xls = pd.ExcelFile(input_file)
        extracted_data = pd.DataFrame()

        for sheet_name in xls.sheet_names:
            print(f"Processing sheet: {sheet_name}")
            df = pd.read_excel(xls, sheet_name=sheet_name)

            # Find which of the target columns exist in this sheet
            available_cols = [col for col in target_columns if col in df.columns]

            if available_cols:
                print(f"Found columns in {sheet_name}: {available_cols}")
                # Extract only available columns
                extracted_data = pd.concat([extracted_data, df[available_cols]], ignore_index=True)
            else:
                print(f"No target columns found in {sheet_name}")

        # Save combined data to CSV for Tableau
        if not extracted_data.empty:
            extracted_data.to_csv(output_file, index=False)
            print(f"Data successfully extracted and saved to {output_file}")
        else:
            print("No matching columns found in any sheet.")

    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    extract_from_all_sheets(input_file, output_file, target_columns)
