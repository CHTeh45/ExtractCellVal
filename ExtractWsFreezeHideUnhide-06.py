from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Font, PatternFill, Alignment
from pathlib import Path

VARIABLES = ["State", "Freeze_Set", "Freeze_Cell", "Frozen_Rows", "Frozen_Columns", "Last_Column"]


# ── Helpers ──────────────────────────────────────────────────────────────────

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


def cell_address_list(last_col_letter, frozen_rows):
    """
    Generate cell addresses from A1 to {last_col_letter}{frozen_rows},
    row by row: A1, B1, …, {last_col}1, A2, B2, …, {last_col}{frozen_rows}.
    Returns empty list if last_col_letter or frozen_rows are missing/zero.
    """
    if not last_col_letter or not frozen_rows or frozen_rows == 0:
        return []
    last_col_idx = column_index_from_string(last_col_letter)
    addresses = []
    for row in range(1, frozen_rows + 1):
        for col in range(1, last_col_idx + 1):
            addresses.append(f"{get_column_letter(col)}{row}")
    return addresses


# ── Extraction ───────────────────────────────────────────────────────────────

def extract_ws_data(file_path):
    """
    Extract visible worksheet properties from an Excel file.
    Returns a dict: { sheet_name: { variable: value, ... }, ... }
    Also stores the source workbook object for cell-value reading.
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

        # ── Read cell values from A1 to {last_column}{frozen_rows} ──────────
        cell_values = {}
        for addr in cell_address_list(last_column, frozen_rows):
            cell_values[addr] = ws[addr].value

        results[sheet_name] = {
            "props": {
                "State":          ws.sheet_state,
                "Freeze_Set":     freeze_set,
                "Freeze_Cell":    freeze_coord,
                "Frozen_Rows":    frozen_rows,
                "Frozen_Columns": frozen_cols,
                "Last_Column":    last_column,
            },
            "cells": cell_values,   # { "A1": value, "B1": value, … }
        }

    return results


# ── Output builder ───────────────────────────────────────────────────────────

def build_results_xlsx(all_data, output_path):
    wb_out = Workbook()
    wb_out.remove(wb_out.active)   # remove default blank sheet

    # ── Styles ───────────────────────────────────────────────────────────────
    hdr_font = Font(name="Arial", bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", start_color="1F4E79")   # dark blue
    var_font = Font(name="Arial", bold=True)
    val_font = Font(name="Arial")
    center   = Alignment(horizontal="center", vertical="center")
    left     = Alignment(horizontal="left",   vertical="center")

    file_names = list(all_data.keys())

    # ── Collect all unique worksheet names (order of first appearance) ───────
    all_sheets = {}
    for sheet_dict in all_data.values():
        for sname in sheet_dict:
            if sname not in all_sheets:
                all_sheets[sname] = None

    created_tabs = []

    for sheet_name in all_sheets:

        # ════════════════════════════════════════════════════════════════════
        # TAB 1 of 2: Properties sheet  (same as version 05)
        # ════════════════════════════════════════════════════════════════════
        tab_title = safe_sheet_title(sheet_name, created_tabs)
        created_tabs.append(tab_title)
        ws_prop = wb_out.create_sheet(title=tab_title)

        # Header row
        hdr = ws_prop.cell(row=1, column=1, value="Variable")
        hdr.font = hdr_font; hdr.fill = hdr_fill; hdr.alignment = left

        for col_idx, fname in enumerate(file_names, start=2):
            c = ws_prop.cell(row=1, column=col_idx, value=fname)
            c.font = hdr_font; c.fill = hdr_fill; c.alignment = center

        # Variable rows
        for v_idx, var in enumerate(VARIABLES, start=2):
            vc = ws_prop.cell(row=v_idx, column=1, value=var)
            vc.font = var_font; vc.alignment = left

            for col_idx, fname in enumerate(file_names, start=2):
                sheet_data = all_data[fname].get(sheet_name, {})
                value = sheet_data.get("props", {}).get(var, "N/A")
                c = ws_prop.cell(row=v_idx, column=col_idx,
                                 value=str(value) if value != "" else "")
                c.font = val_font; c.alignment = center

        ws_prop.column_dimensions["A"].width = 18
        for col_idx in range(2, 2 + len(file_names)):
            ws_prop.column_dimensions[get_column_letter(col_idx)].width = 42
        ws_prop.freeze_panes = "A2"

        # ════════════════════════════════════════════════════════════════════
        # TAB 2 of 2: Cell-values sheet  (new in version 06)
        # Layout:
        #   Col A        : cell address (A1, B1, … {last_col}{frozen_rows})
        #   Col B onward : one column per input file, value from that cell
        # ════════════════════════════════════════════════════════════════════
        cell_tab_title = safe_sheet_title(tab_title + "_cells", created_tabs)
        created_tabs.append(cell_tab_title)
        ws_cell = wb_out.create_sheet(title=cell_tab_title)

        # Header row
        hdr2 = ws_cell.cell(row=1, column=1, value="Cell")
        hdr2.font = hdr_font; hdr2.fill = hdr_fill; hdr2.alignment = left

        for col_idx, fname in enumerate(file_names, start=2):
            c = ws_cell.cell(row=1, column=col_idx, value=fname)
            c.font = hdr_font; c.fill = hdr_fill; c.alignment = center

        # Collect the union of all cell addresses for this worksheet name
        # (use the address list from the first file that has data for it,
        #  then fall back to others — all files should share the same layout)
        addresses = []
        for fname in file_names:
            sheet_data = all_data[fname].get(sheet_name, {})
            addresses = list(sheet_data.get("cells", {}).keys())
            if addresses:
                break   # use first file's address list as canonical order

        # Data rows: one row per cell address
        for row_idx, addr in enumerate(addresses, start=2):
            # Cell address label
            ac = ws_cell.cell(row=row_idx, column=1, value=addr)
            ac.font = var_font; ac.alignment = left

            # Value from each input file
            for col_idx, fname in enumerate(file_names, start=2):
                sheet_data = all_data[fname].get(sheet_name, {})
                value = sheet_data.get("cells", {}).get(addr, "N/A")
                c = ws_cell.cell(row=row_idx, column=col_idx,
                                 value=value if value is not None else "")
                c.font = val_font; c.alignment = left

        ws_cell.column_dimensions["A"].width = 8    # cell address (e.g. "G3")
        for col_idx in range(2, 2 + len(file_names)):
            ws_cell.column_dimensions[get_column_letter(col_idx)].width = 42
        ws_cell.freeze_panes = "A2"

    wb_out.save(output_path)


# ── Main ─────────────────────────────────────────────────────────────────────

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

    output_path = output_dir / "Results_Data.xlsx"
    build_results_xlsx(all_data, output_path)
    print(f"\nResults written to {output_path}")


if __name__ == "__main__":
    file_list_path = r"D:\Dev\ExtractCellVal\DLR_FileList.txt"
    output_dir     = r"D:\Dev\ExtractCellVal\Results"

    process_file_list(file_list_path, output_dir)