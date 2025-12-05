import pandas as pd
import os
from tkinter import Tk, filedialog

# Hide the main tkinter window
Tk().withdraw()

# Ask user to select the folder containing Excel files
print("Please select the folder containing your Excel files...")
folder_path = filedialog.askdirectory(title="Select Folder with Excel Files")

if not folder_path:
    print("No folder selected. Exiting...")
    exit()

print(f"Selected folder: {folder_path}")

# Get all Excel files in the folder
excel_files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls'))]

if len(excel_files) == 0:
    print("No Excel files found in the selected folder!")
    exit()

print(f"\nFound {len(excel_files)} Excel file(s):")
for file in excel_files:
    print(f"  - {file}")

# Read all Excel files and store in a list
dataframes = []
for file in excel_files:
    file_path = os.path.join(folder_path, file)
    print(f"\nReading: {file}")
    df = pd.read_excel(file_path)
    print(f"  Rows: {len(df)}, Columns: {len(df.columns)}")
    dataframes.append(df)

# Merge all dataframes (union of all columns, missing values filled with NaN)
print("\nMerging all files...")
merged_df = pd.concat(dataframes, ignore_index=True)

# Create output file path with previous month name
from datetime import datetime, timedelta
previous_month = (datetime.now().replace(day=1) - timedelta(days=1)).strftime('%B')
output_file = os.path.join(folder_path, f"{previous_month}_payroll_analysis.xlsx")

# Save merged data to new Excel file
print(f"\nSaving merged data to: {output_file}")
merged_df.to_excel(output_file, index=False)

print(f"\n✓ Success! Merged file created with:")
print(f"  Total rows: {len(merged_df)}")
print(f"  Total columns: {len(merged_df.columns)}")
print(f"  File saved as: {os.path.basename(output_file)}")
print(f"\nColumn names in merged file:")
for col in merged_df.columns:
    print(f"  - {col}")