import pandas as pd

FILE_PATH = r"C:\Basu\analysis\project1_fixed.xlsx"

# Show all sheet names
xl = pd.ExcelFile(FILE_PATH)
print("Sheets found:", xl.sheet_names)

# Read each sheet and show first few rows
for sheet in xl.sheet_names:
    print(f"\n--- Sheet: {sheet} ---")
    df = pd.read_excel(FILE_PATH, sheet_name=sheet, nrows=3)
    print("Columns:", df.columns.tolist())
    print(df.head(2))