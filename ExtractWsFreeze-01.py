
from openpyxl import load_workbook
from openpyxl.utils import coordinate_to_tuple

def check_ws_properties(file_path):
    wb = load_workbook(file_path, data_only=True)

    results = []

    for ws in wb.worksheets:
        sheet_name = ws.title

        # ✅ 1. Check visibility status
        sheet_state = ws.sheet_state  # 'visible', 'hidden', 'veryHidden'
        is_hidden = sheet_state != "visible"

        # ✅ 2. Check freeze panes
        freeze_cell = ws.freeze_panes

        if freeze_cell is None:
            freeze_set = False
            frozen_rows = 0
            frozen_columns = 0
            freeze_coord = None
        else:
            freeze_set = True

            # Handle both string ("B2") and Cell object
            if isinstance(freeze_cell, str):
                row, col = coordinate_to_tuple(freeze_cell)
                freeze_coord = freeze_cell
            else:
                row = freeze_cell.row
                col = freeze_cell.column
                freeze_coord = freeze_cell.coordinate

            frozen_rows = row - 1
            frozen_columns = col - 1

        results.append({
            "sheet": sheet_name,
            "sheet_state": sheet_state,     # visible / hidden / veryHidden
            "is_hidden": is_hidden,
            "freeze_set": freeze_set,
            "freeze_cell": freeze_coord,
            "frozen_rows": frozen_rows,
            "frozen_columns": frozen_columns
        })

    return results

 


# Example usage
file_path = r"D:\Dev\ExtractCellVal\1-Daily Lab Reports January 2026.xlsx"
results = check_ws_properties(file_path)

for r in results:
    print(r)
