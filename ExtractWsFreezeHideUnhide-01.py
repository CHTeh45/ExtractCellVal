from openpyxl import load_workbook
from openpyxl.utils import coordinate_to_tuple

def check_ws_properties(file_path, output_file):
    wb = load_workbook(file_path, data_only=True)

    with open(output_file, 'w', encoding='utf-8') as f:

        # Write header row
        f.write("Sheet;StateFreeze_Set;Freeze_Cell;Frozen_Rows;Frozen_Columns\n")

        for ws in wb.worksheets:
            sheet_name = ws.title

            # 1. Sheet visibility
            sheet_state = ws.sheet_state

            # 2. Freeze pane check
            freeze_cell = ws.freeze_panes

            if freeze_cell is None:
                freeze_set = False
                freeze_coord = ""
                frozen_rows = 0
                frozen_columns = 0
            else:
                freeze_set = True

                # Handle both string and Cell object
                if isinstance(freeze_cell, str):
                    row, col = coordinate_to_tuple(freeze_cell)
                    freeze_coord = freeze_cell
                else:
                    row = freeze_cell.row
                    col = freeze_cell.column
                    freeze_coord = freeze_cell.coordinate

                frozen_rows = row - 1
                frozen_columns = col - 1

            # Write as row (CSV-style)
            f.write(f"{sheet_name};{sheet_state};{freeze_set};{freeze_coord};{frozen_rows};{frozen_columns}\n")


# Example usage
if __name__ == "__main__":
    file_path = r"D:\Dev\ExtractCellVal\1-Daily Lab Reports January 2026.xlsx"
    output_file = r"D:\Dev\ExtractCellVal\Results.txt"

    check_ws_properties(file_path, output_file)

    print(f"Results written to {output_file}")