import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Alignment
from openpyxl.utils import get_column_letter
from copy import copy

TEMPLATE = r"C:\Users\vinic\Documents\programing\Conversor_protocolo_TDT\src\templates\iec104_template.xlsx"

wb = openpyxl.load_workbook(TEMPLATE)

print("=" * 80)
print("1. ALL SHEET NAMES AND DIMENSIONS")
print("=" * 80)
for name in wb.sheetnames:
    ws = wb[name]
    print(f"\nSheet: '{name}'")
    print(f"  Dimensions: {ws.dimensions}")
    print(f"  Min row: {ws.min_row}, Max row: {ws.max_row}")
    print(f"  Min col: {ws.min_column}, Max col: {ws.max_column}")

def fmt_cell(ws, row, col, label):
    """Print full formatting info for a cell."""
    c = ws.cell(row=row, column=col)
    print(f"\n  [{label}] Cell ({row},{get_column_letter(col)}) value={c.value!r}")
    if c.font:
        f = c.font
        print(f"    Font: bold={f.bold}, italic={f.italic}, color={f.color}, name={f.name}, size={f.size}, underline={f.underline}, strike={f.strike}")
    if c.fill:
        fl = c.fill
        print(f"    Fill: type={fl.fill_type}, fgColor={fl.fgColor}, bgColor={fl.bgColor}, start_color={fl.start_color}, end_color={fl.end_color}")
    if c.border:
        b = c.border
        print(f"    Border: left={b.left.style if b.left else None}, right={b.right.style if b.right else None}, top={b.top.style if b.top else None}, bottom={b.bottom.style if b.bottom else None}, diag={b.diagonal.style if b.diagonal else None}")
    if c.alignment:
        a = c.alignment
        print(f"    Alignment: h={a.horizontal}, v={a.vertical}, wrap={a.wrap_text}, indent={a.indent}, shrink={a.shrink_to_fit}, rotate={a.text_rotation}")
    if c.number_format and c.number_format != 'General':
        print(f"    NumberFormat: {c.number_format}")

def compare_cell(ws, row, col, ref_cell, label):
    """Compare formatting with a reference cell."""
    c = ws.cell(row=row, column=col)
    diffs = []
    if c.font and ref_cell.font:
        if c.font.bold != ref_cell.font.bold: diffs.append(f"font.bold ({c.font.bold} vs {ref_cell.font.bold})")
        if c.font.name != ref_cell.font.name: diffs.append(f"font.name ({c.font.name} vs {ref_cell.font.name})")
        if c.font.size != ref_cell.font.size: diffs.append(f"font.size ({c.font.size} vs {ref_cell.font.size})")
    if c.fill and ref_cell.fill:
        fg1 = str(c.fill.fgColor.rgb) if c.fill.fgColor else None
        fg2 = str(ref_cell.fill.fgColor.rgb) if ref_cell.fill.fgColor else None
        if fg1 != fg2: diffs.append(f"fill.fgColor ({fg1} vs {fg2})")
    if c.border and ref_cell.border:
        for side in ['left','right','top','bottom']:
            s1 = getattr(c.border, side).style if getattr(c.border, side) else None
            s2 = getattr(ref_cell.border, side).style if getattr(ref_cell.border, side) else None
            if s1 != s2: diffs.append(f"border.{side} ({s1} vs {s2})")
    if c.alignment and ref_cell.alignment:
        if c.alignment.horizontal != ref_cell.alignment.horizontal: diffs.append(f"align.h ({c.alignment.horizontal} vs {ref_cell.alignment.horizontal})")
        if c.alignment.vertical != ref_cell.alignment.vertical: diffs.append(f"align.v ({c.alignment.vertical} vs {ref_cell.alignment.vertical})")
    if diffs:
        print(f"  [{label}] Cell ({row},{get_column_letter(col)}) DIFFERS: {'; '.join(diffs)}")
        return False
    else:
        print(f"  [{label}] Cell ({row},{get_column_letter(col)}) same")
        return True

def count_non_empty_rows(ws):
    """Count rows that have at least one non-empty cell."""
    non_empty = 0
    all_rows = set()
    for row in ws.iter_rows(min_row=ws.min_row, max_row=ws.max_row):
        if any(c.value is not None for c in row):
            non_empty += 1
            all_rows.add(row[0].row)
    return non_empty, sorted(all_rows)

def check_merged_cells(ws):
    """Print merged cell ranges."""
    if ws.merged_cells.ranges:
        print(f"  Merged cells: {[str(m) for m in ws.merged_cells.ranges]}")
    else:
        print(f"  Merged cells: none")

def check_conditional_formatting(ws):
    """Print conditional formatting rules."""
    if ws.conditional_formatting:
        print(f"  Conditional formatting rules:")
        for cf in ws.conditional_formatting:
            print(f"    Range: {cf}")
            for rule in cf.rules:
                print(f"      Rule: type={rule.type}, priority={rule.priority}")
                print(f"        formula={rule.formula}")
                if hasattr(rule, 'dxf') and rule.dxf:
                    print(f"        dxf.font={rule.dxf.font}, dxf.fill={rule.dxf.fill}")
    else:
        print(f"  Conditional formatting: none")

def check_data_validations(ws):
    """Print data validation rules."""
    if ws.data_validations and ws.data_validations.dataValidation:
        print(f"  Data validations:")
        for dv in ws.data_validations.dataValidation:
            print(f"    Range: {dv.sqref}, type={dv.type}, formula1={dv.formula1}, formula2={dv.formula2}")
            print(f"      allow_blank={dv.allow_blank}, showDropDown={dv.showDropDown}")
    else:
        print(f"  Data validations: none")

# ================================================================
# IEC104_DiscreteSignals
# ================================================================
print("\n" + "=" * 80)
print("2. IEC104_DiscreteSignals ANALYSIS")
print("=" * 80)
ws = wb['IEC104_DiscreteSignals']
print(f"Dimensions: {ws.dimensions}")
print(f"min_row={ws.min_row}, max_row={ws.max_row}, min_col={ws.min_column}, max_col={ws.max_column}")
non_empty, row_nums = count_non_empty_rows(ws)
print(f"Non-empty rows: {non_empty} out of {ws.max_row}")
print(f"Row numbers with content: {row_nums}")

check_merged_cells(ws)

print("\n--- Row 5 FULL formatting (reference):")
for col in range(ws.min_column, ws.max_column + 1):
    fmt_cell(ws, 5, col, f"Row5-Col{get_column_letter(col)}")

print("\n--- Checking if Rows 6, 7, 554 have SAME formatting as Row 5:")
ref_row = 5
for test_row in [6, 7, 554]:
    all_same = True
    for col in range(ws.min_column, ws.max_column + 1):
        if not compare_cell(ws, test_row, col, ws.cell(row=ref_row, column=col), f"R{test_row} vs R{ref_row}"):
            all_same = False
    print(f"  => Row {test_row} overall {'SAME' if all_same else 'DIFFERENT'} vs Row {ref_row}")

print("\n--- Checking rows BELOW 554 (871, 872) for any formatting:")
for test_row in [871, 872]:
    has_any_format = False
    for col in range(ws.min_column, ws.max_column + 1):
        c = ws.cell(row=test_row, column=col)
        # Check for any unusual formatting compared to default
        if c.font and (c.font.bold or c.font.color or (c.font.name and c.font.name != 'Calibri') or (c.font.size and c.font.size != 11)):
            has_any_format = True
        if c.fill and c.fill.fgColor and c.fill.fgColor.rgb and c.fill.fgColor.rgb not in ('00000000', '0'):
            has_any_format = True
        if c.border and (c.border.left.style or c.border.right.style or c.border.top.style or c.border.bottom.style):
            has_any_format = True
    if has_any_format:
        print(f"  Row {test_row}: HAS formatting (non-default)")
    else:
        print(f"  Row {test_row}: no formatting (default)")

# Check if any hidden rows exist
print(f"\nHidden rows: Checking all rows...")
hidden_rows = []
for r in range(1, ws.max_row + 1):
    if ws.row_dimensions[r].hidden:
        hidden_rows.append(r)
print(f"  Hidden rows: {hidden_rows}" if hidden_rows else "  Hidden rows: none")

# Check row heights
print(f"\nRow heights for key rows:")
for r in [5, 6, 7, 554, 871, 872]:
    h = ws.row_dimensions[r].height
    print(f"  Row {r}: height={h}")

# ================================================================
# IEC104_AnalogSignals
# ================================================================
print("\n" + "=" * 80)
print("3. IEC104_AnalogSignals ANALYSIS")
print("=" * 80)
ws = wb['IEC104_AnalogSignals']
print(f"Dimensions: {ws.dimensions}")
print(f"min_row={ws.min_row}, max_row={ws.max_row}, min_col={ws.min_column}, max_col={ws.max_column}")
non_empty, row_nums = count_non_empty_rows(ws)
print(f"Non-empty rows: {non_empty} out of {ws.max_row}")
print(f"Row numbers with content: {row_nums}")

check_merged_cells(ws)

print("\n--- Row 5 FULL formatting (reference):")
for col in range(ws.min_column, ws.max_column + 1):
    fmt_cell(ws, 5, col, f"Row5-Col{get_column_letter(col)}")

print("\n--- Checking if Rows 6, 7, 554 have SAME formatting as Row 5:")
for test_row in [6, 7, 554]:
    all_same = True
    for col in range(ws.min_column, ws.max_column + 1):
        if not compare_cell(ws, test_row, col, ws.cell(row=ref_row, column=col), f"R{test_row} vs R{ref_row}"):
            all_same = False
    print(f"  => Row {test_row} overall {'SAME' if all_same else 'DIFFERENT'} vs Row {ref_row}")

print("\n--- Checking rows BELOW 554 (871, 872) for any formatting:")
for test_row in [871, 872]:
    has_any_format = False
    for col in range(ws.min_column, ws.max_column + 1):
        c = ws.cell(row=test_row, column=col)
        if c.font and (c.font.bold or c.font.color or (c.font.name and c.font.name != 'Calibri') or (c.font.size and c.font.size != 11)):
            has_any_format = True
        if c.fill and c.fill.fgColor and c.fill.fgColor.rgb and c.fill.fgColor.rgb not in ('00000000', '0'):
            has_any_format = True
        if c.border and (c.border.left.style or c.border.right.style or c.border.top.style or c.border.bottom.style):
            has_any_format = True
    print(f"  Row {test_row}: {'HAS formatting' if has_any_format else 'no formatting (default)'}")

print(f"\nHidden rows:")
hidden_rows = []
for r in range(1, ws.max_row + 1):
    if ws.row_dimensions[r].hidden:
        hidden_rows.append(r)
print(f"  Hidden rows: {hidden_rows}" if hidden_rows else "  Hidden rows: none")

# ================================================================
# DMSMatchingTemplateInfo
# ================================================================
print("\n" + "=" * 80)
print("4. DMSMatchingTemplateInfo ANALYSIS")
print("=" * 80)
ws = wb['DMSMatchingTemplateInfo']
print(f"Dimensions: {ws.dimensions}")
print(f"min_row={ws.min_row}, max_row={ws.max_row}, min_col={ws.min_column}, max_col={ws.max_column}")
non_empty, row_nums = count_non_empty_rows(ws)
print(f"Non-empty rows: {non_empty} out of {ws.max_row}")
print(f"Row numbers with content: {row_nums}")

check_data_validations(ws)

print("\nAll column headers and sample values:")
for col in range(ws.min_column, ws.max_column + 1):
    col_letter = get_column_letter(col)
    print(f"\n--- Column {col_letter}:")
    for row in row_nums:
        c = ws.cell(row=row, column=col)
        if c.value is not None:
            print(f"  Row {row}: {c.value!r}")

check_merged_cells(ws)

# ================================================================
# CONDITIONAL FORMATTING ON ALL SHEETS
# ================================================================
print("\n" + "=" * 80)
print("5. CONDITIONAL FORMATTING ON ALL SHEETS")
print("=" * 80)
for name in wb.sheetnames:
    print(f"\n--- Sheet: '{name}' ---")
    check_conditional_formatting(wb[name])

# ================================================================
# DATA VALIDATIONS ON ALL SHEETS
# ================================================================
print("\n" + "=" * 80)
print("6. DATA VALIDATIONS ON ALL SHEETS")
print("=" * 80)
for name in wb.sheetnames:
    print(f"\n--- Sheet: '{name}' ---")
    check_data_validations(wb[name])

wb.close()
print("\n" + "=" * 80)
print("ANALYSIS COMPLETE")
print("=" * 80)
