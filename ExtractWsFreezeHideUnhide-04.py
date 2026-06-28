from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pathlib import Path


def check_ws_properties(file_path, output_file):
    wb = load_workbook(file_path, data_only=True)

    with open(output_file, 'w', encoding='utf-8') as f:

        # ✅ Header row with semicolon separator
        f.write("Sheet;State;Freeze_Set;Freeze_Cell;Frozen_Rows;Frozen_Columns;Last_Column\n")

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

            # ✅ Use max_column and convert to letter (e.g. 7 → "G")
            last_column = get_column_letter(ws.max_column) if ws.max_column else ""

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