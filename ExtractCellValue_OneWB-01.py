from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# Path to the target workbook — update this to point at the file you want to inspect
FILE_PATH = r"D:\Dev\ExtractCellVal\Daily Lab Reports January 2026.xlsx"

# Load Excel file
wb = load_workbook(FILE_PATH, data_only=True)

ws = wb.active  # or specify sheet: wb['Sheet1']


# Loop through rows 1 to 10 and columns 1 to 30 (A to AD)
for row in range(1, 11):
    for col in range(1, 30 + 1):  # AD = column 30
        cell_address = f"{get_column_letter(col)}{row}"
        cell_value = ws.cell(row=row, column=col).value
        
        print(f"{cell_address}:{cell_value}")
