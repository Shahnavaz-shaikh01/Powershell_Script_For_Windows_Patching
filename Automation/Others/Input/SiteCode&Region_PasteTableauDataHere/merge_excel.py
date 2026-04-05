import os
import pandas as pd

# Base folder path
folder = r"C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\SiteCode&Region_PasteTableauDataHere"

# Output file path
output = os.path.join(folder, "Compliance Data.xlsx")

# Create Excel writer
writer = pd.ExcelWriter(output, engine='openpyxl')

# Loop through all Excel files in the folder
for file in os.listdir(folder):
    if file.endswith(".xlsx") and file != "Compliance Data.xlsx":
        file_path = os.path.join(folder, file)
        # Read the first sheet of each file
        df = pd.read_excel(file_path)
        # Use filename (without extension) as sheet name
        sheet_name = os.path.splitext(file)[0]
        df.to_excel(writer, sheet_name=sheet_name, index=False)

# Save the combined workbook
writer.close()

print("Compliance Data.xlsx created successfully!")
