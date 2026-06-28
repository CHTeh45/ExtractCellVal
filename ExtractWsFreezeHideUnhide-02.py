
from openpyxl import load_workbook

def check_ws_properties(file_path, output_file):
    wb = load_workbook(file_path, data_only=True)

    with open(output_file, 'w', encoding='utf-8') as f:

        # ✅ Header row with semicolon separator
        f.write("Sheet;State;Freeze_Set;Freeze_Cell;Frozen_Rows;Frozen_Columns\n")

        for ws in wb.worksheets:
            sheet_name = ws.title
            sheet_state = ws.sheet_state

            pane = ws.sheet_view.pane

            if pane is None:
                freeze_set = False
                freeze_coord = ""
                frozen_rows = 0
                frozen_columns = 0
            else:
                freeze_set = True

                # ✅ Correct freeze values
                frozen_rows = int(pane.ySplit) if pane.ySplit else 0
                frozen_columns = int(pane.xSplit) if pane.xSplit else 0

                # Optional (reference only - may reflect scroll position)
                freeze_coord = ws.freeze_panes if ws.freeze_panes else ""

            # ✅ Write row using ";" separator
            f.write(
                f"{sheet_name};{sheet_state};{freeze_set};{freeze_coord};{frozen_rows};{frozen_columns}\n")

# Example usage
if __name__ == "__main__":
    file_path = r"D:\Dev\ExtractCellVal\1-Daily Lab Reports January 2026.xlsx"
    output_file = r"D:\Dev\ExtractCellVal\Results.txt"

    check_ws_properties(file_path, output_file)

    print(f"Results written to {output_file}")