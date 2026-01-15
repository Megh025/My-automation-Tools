import os
import pandas as pd


def merge_excel_files(folder_path, output_file):
    # List all the Excel files in the folder
    all_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]

    # Initialize an empty list to store data from each Excel file
    all_data = []

    # Iterate through the Excel files and read each one into a DataFrame
    for file in all_files:
        file_path = os.path.join(folder_path, file)

        # Read the Excel file and preserve "N/A" as literal string
        df = pd.read_excel(file_path, engine='openpyxl', keep_default_na=False)

        all_data.append(df)

    # Concatenate all DataFrames into one
    merged_df = pd.concat(all_data, ignore_index=True)

    # Save the merged DataFrame to a new Excel file
    merged_df.to_excel(output_file, index=False, engine='openpyxl')


    print(f"Merged file saved as {output_file}")


# Example usage
folder_path = r"E:\Marge_File_Container"  # Use raw string (r) to avoid issues with backslashes
output_file = r"E:\excel_marge\merge.xlsx"
merge_excel_files(folder_path, output_file)
