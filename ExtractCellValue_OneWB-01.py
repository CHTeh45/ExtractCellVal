from openpyxl import load_workbook

from openpyxl.utils import get_column_letter



# Load Excel file

file_path = r"D:\Dev\ExtractCellVal\1-Daily Lab Reports January 2026.xlsx"

wb = load_workbook(file_path, data_only=True)

ws = wb.active  # or specify sheet: wb['Sheet1']


# Loop through rows 1 to 10 and columns 1 to 30 (A to AD)
for row in range(1, 11):
    for col in range(1, 30 + 1):  # AD = column 30
        cell_address = f"{get_column_letter(col)}{row}"
        cell_value = ws.cell(row=row, column=col).value
        
        print(f"{cell_address}:{cell_value}")
