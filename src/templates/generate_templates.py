from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

PROJECT_DIR = Path(__file__).resolve().parent.parent.parent
TEMPLATES_DIR = Path(__file__).resolve().parent

IEC104_REF = PROJECT_DIR / "TDT RTU GPR iec104 08jun26.xlsx"
DNP3_REF = PROJECT_DIR / "TDT RTU ARV dnp3 08jun26.xlsx"

IEC104_TEMPLATE = TEMPLATES_DIR / "iec104_template.xlsx"
DNP3_TEMPLATE = TEMPLATES_DIR / "dnp3_template.xlsx"

MAIN_SHEETS_IEC104 = [
    "IEC104_RTUs",
    "IEC104_DiscreteSignals",
    "IEC104_AnalogSignals",
    "IEC104_DiscreteAnalog",
]

MAIN_SHEETS_DNP3 = [
    "DNP3_RTUs",
    "DNP3_DiscreteSignals",
    "DNP3_AnalogSignals",
    "DNP3_DiscreteAnalog",
]

HEADER_KEYWORDS_IEC104 = {
    "IEC104_RTUs": ["Remote Unit", "Remote Unit Alias", "Container Name"],
    "IEC104_DiscreteSignals": ["Signal Name", "Signal AOR Group", "Measurement Type"],
    "IEC104_AnalogSignals": ["Signal Name", "Signal AOR Group", "Display Unit"],
    "IEC104_DiscreteAnalog": ["Signal Name", "Signal AOR Group", "Normal Value"],
}

HEADER_KEYWORDS_DNP3 = {
    "DNP3_RTUs": ["Remote Unit (Terminal Server) Name", "Remote Unit Alias", "Container Name"],
    "DNP3_DiscreteSignals": ["Signal Name", "Signal AOR Group", "Measurement Type"],
    "DNP3_AnalogSignals": ["Signal Name", "Signal AOR Group", "Display Unit"],
    "DNP3_DiscreteAnalog": ["Signal Name", "Signal AOR Group", "Normal Value"],
}


def _find_header_row(ws, keywords):
    normalized_kw = [kw.strip().lower() for kw in keywords]
    threshold = max(2, len(normalized_kw) // 2)
    best_row = None
    best_matches = 0

    for row_idx in range(1, min(ws.max_row or 1, 30) + 1):
        has_idobj = False
        for c in range(1, (ws.max_column or 1) + 1):
            v = ws.cell(row=row_idx, column=c).value
            if v is not None and "idobj" in str(v).strip().lower():
                has_idobj = True
                break
        if has_idobj:
            continue

        matches = 0
        for c in range(1, (ws.max_column or 1) + 1):
            cell_val = ws.cell(row=row_idx, column=c).value
            if cell_val is not None:
                cell_str = str(cell_val).strip().lower()
                if any(kw == cell_str for kw in normalized_kw):
                    matches += 1

        if matches > best_matches:
            best_matches = matches
            best_row = row_idx

    if best_row is not None and best_matches >= threshold:
        return best_row
    return None


def _clear_data_rows(ws, header_row: int):
    for row_idx in range(header_row + 1, (ws.max_row or 0) + 1):
        for col_idx in range(1, (ws.max_column or 1) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.value = None


def _analyze_and_clear(ws, header_keywords):
    header_row = _find_header_row(ws, header_keywords)
    if header_row is not None:
        _clear_data_rows(ws, header_row)
    return header_row


def generate_templates():
    print("Gerando template IEC104...")
    wb_iec = openpyxl.load_workbook(IEC104_REF)
    for sheet_name in MAIN_SHEETS_IEC104:
        if sheet_name in wb_iec.sheetnames:
            ws = wb_iec[sheet_name]
            kw = HEADER_KEYWORDS_IEC104.get(sheet_name, [])
            hr = _analyze_and_clear(ws, kw)
            if hr:
                print(f"  {sheet_name}: dados limpos (header row {hr})")
            else:
                print(f"  {sheet_name}: header NAO encontrado")
    wb_iec.save(IEC104_TEMPLATE)
    wb_iec.close()
    print(f"  -> Salvo: {IEC104_TEMPLATE.name}")

    print("Gerando template DNP3...")
    wb_dnp = openpyxl.load_workbook(DNP3_REF)
    for sheet_name in MAIN_SHEETS_DNP3:
        if sheet_name in wb_dnp.sheetnames:
            ws = wb_dnp[sheet_name]
            kw = HEADER_KEYWORDS_DNP3.get(sheet_name, [])
            hr = _analyze_and_clear(ws, kw)
            if hr:
                print(f"  {sheet_name}: dados limpos (header row {hr})")
            else:
                print(f"  {sheet_name}: header NAO encontrado")
    wb_dnp.save(DNP3_TEMPLATE)
    wb_dnp.close()
    print(f"  -> Salvo: {DNP3_TEMPLATE.name}")

    print("\nTemplates gerados com sucesso!")


if __name__ == "__main__":
    generate_templates()
