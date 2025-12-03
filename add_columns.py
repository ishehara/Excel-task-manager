import pandas as pd
import os
from tkinter import Tk, filedialog

# Hide the main tkinter window
Tk().withdraw()

# Ask user to select the Excel file to add OT category column
print("Please select the Excel file to add OT category column...")
file_path = filedialog.askopenfilename(
    title="Select Excel File",
    filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
)

if not file_path:
    print("No file selected. Exiting...")
    exit()

print(f"Selected file: {file_path}")

# Read the Excel file
print("\nReading Excel file...")
df = pd.read_excel(file_path)
print(f"  Rows: {len(df)}, Columns: {len(df.columns)}")

# Add OT category column based on Total For Overtime
def categorize_ot(amount):
    if pd.isna(amount) or amount == 0:
        return "0 OT"
    elif amount <= 5000:
        return "0-5000"
    elif amount <= 10000:
        return "5000-10000"
    elif amount <= 15000:
        return "10000-15000"
    elif amount <= 20000:
        return "15000-20000"
    elif amount <= 25000:
        return "20000-25000"
    else:
        return "Above 25000"

# Add Indirect Incentive category column
def categorize_incentive(amount):
    if pd.isna(amount) or amount == 0:
        return "0 incentive"
    elif amount <= 1000:
        return "0-1000"
    elif amount <= 2000:
        return "1000-2000"
    elif amount <= 3000:
        return "2000-3000"
    elif amount <= 4000:
        return "3000-4000"
    else:
        return "Above 4000"

# Add Direct Incentive category column
def categorize_direct_incentive(amount):
    if pd.isna(amount) or amount == 0:
        return "0 incentive"
    elif amount <= 1000:
        return "0-1000"
    elif amount <= 2000:
        return "1000-2000"
    elif amount <= 3000:
        return "2000-3000"
    elif amount <= 4000:
        return "3000-4000"
    elif amount <= 5000:
        return "4000-5000"
    elif amount <= 6000:
        return "5000-6000"
    elif amount <= 7000:
        return "6000-7000"
    elif amount <= 8000:
        return "7000-8000"
    else:
        return "Above 8000"

# Check if 'Total For Overtime' column exists
if 'Total For Overtime' in df.columns:
    print("\nAdding OT category column...")
    df['OT category'] = df['Total For Overtime'].apply(categorize_ot)

# Check if 'Indirect Incentive' column exists
if 'Indirect Incentive' in df.columns:
    print("Adding Indirect Incentive category column...")
    df['Indirect Incentive category'] = df['Indirect Incentive'].apply(categorize_incentive)

# Check if 'Direct Incentive' column exists
if 'Direct Incentive' in df.columns:
    print("Adding Direct Incentive category column...")
    df['Direct Incentive category'] = df['Direct Incentive'].apply(categorize_direct_incentive)

# Add OT % column
if 'Total For Overtime' in df.columns and 'Basic + BRA' in df.columns:
    print("Adding OT % column...")
    df['OT %'] = df.apply(lambda row: 
        f"{int(round((row['Total For Overtime'] / row['Basic + BRA']) * 100))}%" 
        if pd.notna(row['Total For Overtime']) and pd.notna(row['Basic + BRA']) and row['Basic + BRA'] != 0 
        else "0%", axis=1)
elif 'Total For Overtime' not in df.columns:
    print("Warning: Cannot add OT % - 'Total For Overtime' column not found.")
elif 'Basic + BRA' not in df.columns:
    print("Warning: Cannot add OT % - 'Basic + BRA' column not found.")

# Create output file path
folder_path = os.path.dirname(file_path)
filename = os.path.basename(file_path)
name, ext = os.path.splitext(filename)
output_file = os.path.join(folder_path, f"{name}_with_categories{ext}")

# Save the updated file
print(f"\nSaving updated file to: {output_file}")
df.to_excel(output_file, index=False)

print(f"\n✓ Success! Category columns added:")
print(f"  Total rows: {len(df)}")
print(f"  Total columns: {len(df.columns)}")
print(f"  File saved as: {os.path.basename(output_file)}")

if 'Total For Overtime' not in df.columns:
    print("\nWarning: 'Total For Overtime' column not found in the data.")
if 'Indirect Incentive' not in df.columns:
    print("Warning: 'Indirect Incentive' column not found in the data.")
if 'Direct Incentive' not in df.columns:
    print("Warning: 'Direct Incentive' column not found in the data.")
if 'Total For Overtime' not in df.columns or 'Indirect Incentive' not in df.columns or 'Direct Incentive' not in df.columns:
    print("\nAvailable columns:", list(df.columns))
