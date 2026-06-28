from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment
from pathlib import Path

VARIABLES = ["State", "Freeze_Set", "Freeze_Cell", "Frozen_Rows", "Frozen_Columns", "Last_Column"]


def get_contiguous_bounds(ws, frozen_rows):
    if frozen_rows > 0:
        scan_rows = frozen_rows
    else:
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
            return ""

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


def extract_ws_data(file_path):
    """Extract visible worksheet properties from an Excel file.
    Returns a dict: { sheet_name: { variable: value, ... }, ... }
    """
    wb = load_workbook(file_path, data_only=True)
    results = {}

    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue

        sheet_name = ws.title
        pane = ws.sheet_view.pane

        if pane is None:
            freeze_set   = False
            freeze_coord = ""
            frozen_rows  = 0
            frozen_cols  = 0
        else:
            freeze_set   = True
            frozen_rows  = int(pane.ySplit) if pane.ySplit else 0
            frozen_cols  = int(pane.xSplit) if pane.xSplit else 0
            freeze_coord = ws.freeze_panes if ws.freeze_panes else ""

        last_column = get_contiguous_bounds(ws, frozen_rows)

        results[sheet_name] = {
            "State":          ws.sheet_state,
            "Freeze_Set":     freeze_set,
            "Freeze_Cell":    freeze_coord,
            "Frozen_Rows":    frozen_rows,
            "Frozen_Columns": frozen_cols,
            "Last_Column":    last_column,
        }

    return results


def safe_sheet_title(name, existing, max_len=31):
    """Truncate and deduplicate Excel sheet tab names (max 31 chars)."""
    invalid = r'\/?*[]:'
    for ch in invalid:
        name = name.replace(ch, "_")
    name = name[:max_len]
    original = name
    counter = 1
    while name in existing:
        suffix = f"_{counter}"
        name = original[:max_len - len(suffix)] + suffix
        counter += 1
    return name


def build_results_xlsx(all_data, output_path):
    """
    Build a 2-D results workbook.

    One worksheet per input worksheet name (e.g. "1. Condy before stab. Tr-1").
    Layout of each sheet:
      Row 1        : header — "Variable" in col A, then one input filename per column
      Row 2 onwards: one row per variable (State, Freeze_Set, …)
    """
    wb_out = Workbook()
    wb_out.remove(wb_out.active)   # remove default blank sheet

    # ── Styles ──────────────────────────────────────────────────────────────
    hdr_font  = Font(name="Arial", bold=True, color="FFFFFF")
    hdr_fill  = PatternFill("solid", start_color="1F4E79")   # dark blue
    var_font  = Font(name="Arial", bold=True)
    val_font  = Font(name="Arial")
    center    = Alignment(horizontal="center", vertical="center")
    left      = Alignment(horizontal="left",   vertical="center")

    file_names = list(all_data.keys())   # ordered list of input filenames

    # ── Collect all unique worksheet names (order of first appearance) ──────
    all_sheets = {}
    for sheet_dict in all_data.values():
        for sname in sheet_dict:
            if sname not in all_sheets:
                all_sheets[sname] = None

    created_tabs = []

    for sheet_name in all_sheets:
        tab_title = safe_sheet_title(sheet_name, created_tabs)
        created_tabs.append(tab_title)

        ws_out = wb_out.create_sheet(title=tab_title)

        # ── Row 1: header ────────────────────────────────────────────────────
        hdr_cell           = ws_out.cell(row=1, column=1, value="Variable")
        hdr_cell.font      = hdr_font
        hdr_cell.fill      = hdr_fill
        hdr_cell.alignment = left

        for col_idx, fname in enumerate(file_names, start=2):
            cell           = ws_out.cell(row=1, column=col_idx, value=fname)
            cell.font      = hdr_font
            cell.fill      = hdr_fill
            cell.alignment = center

        # ── Rows 2+: one per variable ─────────────────────────────────────────
        for v_idx, var in enumerate(VARIABLES, start=2):
            var_cell           = ws_out.cell(row=v_idx, column=1, value=var)
            var_cell.font      = var_font
            var_cell.alignment = left

            for col_idx, fname in enumerate(file_names, start=2):
                sheet_data = all_data[fname].get(sheet_name, {})
                value      = sheet_data.get(var, "N/A")
                cell       = ws_out.cell(row=v_idx, column=col_idx,
                                         value=str(value) if value != "" else "")
                cell.font      = val_font
                cell.alignment = center

        # ── Column widths ─────────────────────────────────────────────────────
        ws_out.column_dimensions["A"].width = 18   # variable names
        for col_idx in range(2, 2 + len(file_names)):
            ws_out.column_dimensions[get_column_letter(col_idx)].width = 42

        # ── Freeze header row ─────────────────────────────────────────────────
        ws_out.freeze_panes = "A2"

    wb_out.save(output_path)


def process_file_list(file_list_path, output_dir):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    with open(file_list_path, 'r', encoding='utf-8') as f:
        file_paths = [line.strip() for line in f if line.strip()]

    all_data = {}
    for file_path in file_paths:
        input_path = Path(file_path)
        print(f"Processing: {file_path}")
        try:
            all_data[input_path.name] = extract_ws_data(file_path)
            print(f"  Done.")
        except FileNotFoundError:
            print(f"  ERROR: File not found — skipping.")
        except Exception as e:
            print(f"  ERROR: {e} — skipping.")

    output_path = output_dir / "Results.xlsx"
    build_results_xlsx(all_data, output_path)
    print(f"\nResults written to {output_path}")


if __name__ == "__main__":
    file_list_path = r"D:\Dev\ExtractCellVal\DLR_FileList.txt"
    output_dir     = r"D:\Dev\ExtractCellVal\Results"

    process_file_list(file_list_path, output_dir)