import pandas as pd
import os
from pathlib import Path
from datetime import datetime, timedelta
from tkinter import Tk, filedialog

def merge_excel_files(folder_path, output_file=None):
    """
    Merge all Excel files in a folder into a single Excel file.
    All files should have the same headers.
    
    Args:
        folder_path (str): Path to the folder containing Excel files
        output_file (str): Name of the output merged file
    """
    # Generate output filename with previous month
    if output_file is None:
        # Get previous month
        today = datetime.now()
        first_day_current_month = today.replace(day=1)
        last_day_previous_month = first_day_current_month - timedelta(days=1)
        previous_month = last_day_previous_month.strftime('%B').lower()
        output_file = f'{previous_month}_all_attendance_merged.xlsx'
    
    # Get all Excel files in the folder
    excel_files = []
    for file in os.listdir(folder_path):
        if file.endswith(('.xlsx', '.xls')):
            excel_files.append(os.path.join(folder_path, file))
    
    if not excel_files:
        print("No Excel files found in the folder.")
        return
    
    print(f"Found {len(excel_files)} Excel file(s) to merge:")
    for file in excel_files:
        print(f"  - {os.path.basename(file)}")
    
    # Read and concatenate all Excel files
    dataframes = []
    for file in excel_files:
        try:
            df = pd.read_excel(file)
            # Remove empty columns (columns where all values are NaN)
            df = df.dropna(axis=1, how='all')
            
            # Filter rows where "Grade Name" is only "Team Member" or "Staff"
            if 'Grade Name' in df.columns:
                original_rows = len(df)
                df = df[df['Grade Name'].isin(['Team Member', 'Staff'])]
                filtered_rows = original_rows - len(df)
                if filtered_rows > 0:
                    print(f"  Filtered out {filtered_rows} row(s) with invalid Grade Name")
            
            dataframes.append(df)
            print(f"Read {len(df)} rows from {os.path.basename(file)}")
        except Exception as e:
            print(f"Error reading {os.path.basename(file)}: {e}")
    
    if not dataframes:
        print("No data to merge.")
        return
    
    # Concatenate all dataframes
    merged_df = pd.concat(dataframes, ignore_index=True)
    
    # Save to output file
    output_path = os.path.join(folder_path, output_file)
    merged_df.to_excel(output_path, index=False)
    
    print(f"\nMerging complete!")
    print(f"Total rows in merged file: {len(merged_df)}")
    print(f"Output saved to: {output_path}")

if __name__ == "__main__":
    # Create a Tkinter root window (hidden)
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    
    # Open folder browser dialog
    print("Please select the folder containing Excel files...")
    folder_path = filedialog.askdirectory(title="Select Folder with Excel Files")
    
    if folder_path:
        merge_excel_files(folder_path)
    else:
        print("No folder selected. Operation cancelled.")
