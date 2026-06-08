import shutil
from pathlib import Path
from openpyxl import load_workbook

TEMPLATES_DIR = Path(__file__).resolve().parent

SHEETS_TO_SHRINK = {
    # (sheet_name, keep_rows_after_header)
    'dnp3_template.xlsx': [
        ('DNP3_DiscreteSignals', 1),   # header row 4 + 1 data ref row
        ('DNP3_AnalogSignals', 1),
        ('DNP3_DiscreteAnalog', 1),
    ],
    'iec104_template.xlsx': [
        ('IEC104_DiscreteSignals', 1),
        ('IEC104_AnalogSignals', 1),
        ('IEC104_DiscreteAnalog', 1),
    ],
}


def shrink_template(template_name: str, sheet_configs: list[tuple[str, int]]):
    src = TEMPLATES_DIR / template_name
    backup = TEMPLATES_DIR / f"{template_name}.bak"

    if not src.exists():
        print(f"  [SKIP] {template_name} not found")
        return

    shutil.copy2(src, backup)
    print(f"  [BACKUP] Created {backup.name}")

    wb = load_workbook(src)

    for sheet_name, keep_data_rows in sheet_configs:
        if sheet_name not in wb.sheetnames:
            print(f"  [SKIP] Sheet '{sheet_name}' not in workbook")
            continue

        ws = wb[sheet_name]
        header_row = 4  # Row 4 is the column header in both templates
        max_data_row = ws.max_row

        # Row 5 is the first data row (reference). Keep it + any below up to keep_data_rows
        # Delete rows from (header_row + 1 + keep_data_rows + 1) through max_data_row
        first_to_delete = header_row + 1 + keep_data_rows
        if first_to_delete > max_data_row:
            print(f"  [OK] '{sheet_name}' already small ({max_data_row} rows)")
            continue

        rows_to_delete = max_data_row - first_to_delete + 1
        ws.delete_rows(first_to_delete, rows_to_delete)

        print(f"  [OK] '{sheet_name}': {max_data_row} -> {ws.max_row} rows ({rows_to_delete} removed)")

    wb.save(src)
    wb.close()
    print(f"  [SAVED] {template_name}")


def main():
    print("Shrinking templates...")
    for template_name, configs in SHEETS_TO_SHRINK.items():
        print(f"\n--- {template_name} ---")
        shrink_template(template_name, configs)

    print("\nDone! Templates shrunk successfully.")


if __name__ == "__main__":
    main()
