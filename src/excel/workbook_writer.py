import copy
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet


def copy_workbook(source_path: str | Path, dest_path: str | Path) -> openpyxl.Workbook:
    src = Path(source_path)
    dst = Path(dest_path)
    wb = openpyxl.load_workbook(src)
    wb.save(dst)
    return wb


def write_cell_value(ws: Worksheet, row: int, col: int, value, preserve_style: bool = True):
    old_cell = ws.cell(row=row, column=col)
    new_cell = ws.cell(row=row, column=col)
    if preserve_style:
        new_cell.font = copy.copy(old_cell.font)
        new_cell.border = copy.copy(old_cell.border)
        new_cell.fill = copy.copy(old_cell.fill)
        new_cell.number_format = old_cell.number_format
        new_cell.protection = copy.copy(old_cell.protection)
        new_cell.alignment = copy.copy(old_cell.alignment)
    new_cell.value = value


def update_sheet_data(
    ws: Worksheet,
    header_row: int,
    target_columns: list[tuple[str, int]],
    data_rows: list[list],
):
    for row_idx, row_data in enumerate(data_rows, start=header_row + 1):
        for col_name, col_idx in target_columns:
            if col_idx is not None and col_idx <= len(row_data):
                val = row_data[col_idx - 1]
                write_cell_value(ws, row_idx, col_idx, val)
