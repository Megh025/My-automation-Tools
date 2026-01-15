import pandas as pd
import json
import tkinter as tk
from tkinter import filedialog
import os

def json_to_excel():
    try:
        # open file picker for JSON
        root = tk.Tk()
        root.withdraw()  # hide main tkinter window
        input_file = filedialog.askopenfilename(
            title="Select JSON file",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        if not input_file:
            print("❌ No file selected")
            return

        # set Excel output file next to JSON file
        output_file = os.path.splitext(input_file)[0] + ".xlsx"

        # Load JSON file
        with open(input_file, "r", encoding="utf-8") as f:
            data = json.load(f)

        # Convert JSON to DataFrame
        df = pd.json_normalize(data)

        # Save to Excel
        df.to_excel(output_file, index=False, engine="openpyxl")
        print(f"✅ Successfully converted {input_file} → {output_file}")

    except Exception as e:
        print(f"❌ Error: {e}")

if __name__ == "__main__":
    json_to_excel()
