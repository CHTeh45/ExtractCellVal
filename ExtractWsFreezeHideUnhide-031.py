from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pathlib import Path


def get_contiguous_bounds(ws, frozen_rows):
    """
    Mimic Ctrl+A from A1: find the last column of the contiguous data block
    anchored at A1.

    - If frozen_rows > 0: scope the column scan to rows 1..frozen_rows (the frozen header band).
    - If frozen_rows == 0 (no freeze pane): first detect the contiguous row depth from row 1
      (stop at the first fully empty row), then use that depth for the column scan.

    Returns the last column letter of the contiguous block, or "" if A1 is empty.
    """
    # --- Determine row scan depth ---
    if frozen_rows > 0:
        scan_rows = frozen_rows
    else:
        # Walk downward from row 1 until a fully empty row is found
        scan_rows = 0
        for r in range(1, (ws.max_row or 1) + 1):
            row_has_data = any(
                ws.cell(row=r, column=c).value is not None
                for c in range(1, (ws.max_column or 1) + 1)
            )
            if not row_has_data:
                break
            scan_rows = r

        if scan_rows == 0:
            return ""   # Sheet is empty

    # --- Determine last contiguous column within that row depth ---
    col_index = 1
    while True:
        column_has_data = any(
            ws.cell(row=r, column=col_index).value is not None
            for r in range(1, scan_rows + 1)
        )
        if not column_has_data:
            break
        col_index += 1

    last_col = col_index - 1
    return get_column_letter(last_col) if last_col >= 1 else ""


def check_ws_properties(file_path, output_file):
    wb = load_workbook(file_path, data_only=True)

    with open(output_file, 'w', encoding='utf-8') as f:

        # ✅ Header row with semicolon separator
        f.write("Sheet;State;Freeze_Set;Freeze_Cell;Frozen_Rows;Frozen_Columns;Last_Column\n")

        for ws in wb.worksheets:
            sheet_name = ws.title
            sheet_state = ws.sheet_state

            # ✅ Only process visible (unhidden) worksheets
            if sheet_state != "visible":
                continue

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

            # ✅ Always compute last_column regardless of freeze pane presence
            last_column = get_contiguous_bounds(ws, frozen_rows)

            # ✅ Write row using ";" separator
            f.write(
                f"{sheet_name};{sheet_state};{freeze_set};{freeze_coord};{frozen_rows};{frozen_columns};{last_column}\n")


def process_file_list(file_list_path, output_dir):
    """Read a list of Excel file paths from a text file and process each one,
    writing each result to a separate .txt file named after the input Excel file."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    with open(file_list_path, 'r', encoding='utf-8') as f:
        file_paths = [line.strip() for line in f if line.strip()]

    for file_path in file_paths:
        input_path = Path(file_path)
        output_file = output_dir / (input_path.stem + ".txt")

        print(f"Processing: {file_path}")
        try:
            check_ws_properties(file_path, output_file)
            print(f"  Output: {output_file}")
        except FileNotFoundError:
            print(f"  ERROR: File not found — skipping.")
        except Exception as e:
            print(f"  ERROR: {e} — skipping.")


# Example usage
if __name__ == "__main__":
    file_list_path = r"D:\Dev\ExtractCellVal\DLR_FileList.txt"
    output_dir     = r"D:\Dev\ExtractCellVal\Results"

    process_file_list(file_list_path, output_dir)

    print("All files processed.")