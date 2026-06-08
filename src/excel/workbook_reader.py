from pathlib import Path
from typing import Optional

import openpyxl


def _row_has_idobj(ws, row_idx: int) -> bool:
    for col_idx in range(1, (ws.max_column or 1) + 1):
        val = ws.cell(row=row_idx, column=col_idx).value
        if val is not None and "idobj" in str(val).strip().lower():
            return True
    return False


def _non_empty_count(ws, row_idx: int) -> int:
    count = 0
    for col_idx in range(1, (ws.max_column or 1) + 1):
        if ws.cell(row=row_idx, column=col_idx).value is not None:
            count += 1
    return count


def find_header_row(ws, expected_keywords: list[str], max_scan: int = 30) -> Optional[int]:
    normalized_kw = [kw.strip().lower() for kw in expected_keywords]
    threshold = max(2, len(normalized_kw) // 2)

    best_row = None
    best_matches = 0

    for row_idx in range(1, min(ws.max_row or 1, max_scan) + 1):
        if _row_has_idobj(ws, row_idx):
            continue

        matches = 0
        for col_idx in range(1, (ws.max_column or 1) + 1):
            cell_val = ws.cell(row=row_idx, column=col_idx).value
            if cell_val is not None:
                cell_str = str(cell_val).strip().lower()
                if any(kw == cell_str for kw in normalized_kw):
                    matches += 1

        if matches > best_matches:
            best_matches = matches
            best_row = row_idx

    if best_row is not None and best_matches >= threshold:
        return best_row

    for row_idx in range(1, min(ws.max_row or 1, max_scan) + 1):
        if _row_has_idobj(ws, row_idx):
            continue

        non_empty = _non_empty_count(ws, row_idx)
        if non_empty < 5:
            continue

        matches = 0
        for col_idx in range(1, (ws.max_column or 1) + 1):
            cell_val = ws.cell(row=row_idx, column=col_idx).value
            if cell_val is not None:
                cell_str = str(cell_val).strip().lower()
                if any(kw in cell_str for kw in normalized_kw):
                    matches += 1

        if matches > best_matches:
            best_matches = matches
            best_row = row_idx

    if best_row is not None and best_matches >= threshold:
        return best_row

    return None


def build_column_map(ws, header_row: int) -> dict[str, int]:
    col_map = {}
    for col_idx in range(1, (ws.max_column or 1) + 1):
        cell_val = ws.cell(row=header_row, column=col_idx).value
        if cell_val is not None:
            key = str(cell_val).strip()
            col_map[key] = col_idx
    return col_map


def get_data_rows(ws, header_row: int):
    data_start = header_row + 1
    for row_idx in range(data_start, (ws.max_row or 0) + 1):
        yield row_idx


def validate_workbook(filepath: str | Path) -> tuple[bool, str]:
    path = Path(filepath)
    if not path.exists():
        return False, "Arquivo não encontrado."
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return False, "Formato de arquivo inválido. Use .xlsx ou .xlsm."
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        wb.close()
        return True, ""
    except Exception as e:
        return False, f"Arquivo XLSX inválido: {e}"
