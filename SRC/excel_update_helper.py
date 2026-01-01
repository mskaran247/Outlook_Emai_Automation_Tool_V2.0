# excel_update_helper.py (standalone)
import sys
import json
import os
import re
import traceback
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils.cell import column_index_from_string

def parse_cell(cell_addr):
    m = re.match(r'^([A-Z]+)([1-9][0-9]*)$', cell_addr.upper())
    if not m:
        raise ValueError(f"Invalid cell address: {cell_addr}")
    col_letters, row_str = m.groups()
    return int(row_str), column_index_from_string(col_letters)

def update_cell(excel_path, cell, value, color="black"):
    folder = os.path.dirname(excel_path) or "."
    if not os.path.exists(folder):
        raise FileNotFoundError(f"Excel folder not found: {folder}")

    if not os.path.exists(excel_path):
        wb = Workbook()
        ws = wb.active
        wb.save(excel_path)

    wb = load_workbook(excel_path)
    ws = wb.active

    row, col = parse_cell(cell)
    c = ws.cell(row=row, column=col)
    c.value = value
    if color.lower() == "black":
        c.font = Font(color="008000")
    elif color.lower() == "red":
        c.font = Font(color="FF0000")
    else:
        c.font = Font(color="000000")

    wb.save(excel_path)
    return True

def main():
    if len(sys.argv) < 3 or sys.argv[1] != "--json":
        print("Usage: excel_update_helper.py --json <json_payload>", file=sys.stderr)
        sys.exit(1)

    try:
        payload = json.loads(sys.argv[2])
    except Exception as e:
        print(f"Invalid JSON payload: {e}", file=sys.stderr)
        sys.exit(1)

    excel_path = payload.get("excel_path")
    cell = payload.get("cell", "C2")
    value = payload.get("value", "Success")
    color = payload.get("color", "green")

    if not excel_path:
        print("excel_path is required.", file=sys.stderr)
        sys.exit(1)

    try:
        ok = update_cell(excel_path, cell, value, color)
        if not ok:
            print("Excel update failed.", file=sys.stderr)
            sys.exit(2)
        print(f"Updated {excel_path} at {cell} => '{value}' ({color})")
        sys.exit(0)
    except Exception as e:
        print(f"Exception during excel update: {e}\n{traceback.format_exc()}", file=sys.stderr)
        sys.exit(3)

if __name__ == "__main__":
    main()
