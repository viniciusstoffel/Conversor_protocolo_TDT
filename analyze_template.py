import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries
from copy import copy

PATH = r"C:\Users\vinic\Documents\programing\Conversor_protocolo_TDT\src\templates\dnp3_template.xlsx"
wb = openpyxl.load_workbook(PATH, data_only=True)

print("=" * 80)
print("1. ALL SHEETS AND DIMENSIONS")
print("=" * 80)
for s in wb.sheetnames:
    ws = wb[s]
    print(f"\nSheet: '{s}'")
    print(f"  Dimensions: {ws.dimensions}")
    # extract boundaries from dimensions string
    min_col, min_row, max_col, max_row = range_boundaries(ws.dimensions)
    print(f"  min_row={min_row}, max_row={max_row}, min_col={min_col}, max_col={max_col}")
    mcs = list(ws.merged_cells.ranges)
    if mcs:
        print(f"  Merged cells count: {len(mcs)}")
        for mc in mcs:
            print(f"    {mc}")

print("\n" + "=" * 80)
print("2. DNP3_DiscreteSignals DETAILED ANALYSIS")
print("=" * 80)
ws = wb["DNP3_DiscreteSignals"]

# 2a
non_empty_rows = 0
empty_rows_count = 0
empty_rows_list = []
for row in range(ws.min_row, ws.max_row + 1):
    is_empty = all(ws.cell(row=row, column=c).value is None for c in range(ws.min_column, ws.max_column + 1))
    if is_empty:
        empty_rows_count += 1
        if len(empty_rows_list) < 20:
            empty_rows_list.append(row)
    else:
        non_empty_rows += 1

print(f"\n2a. Row info:")
print(f"  max_row = {ws.max_row}")
print(f"  Non-empty rows: {non_empty_rows}")
print(f"  Empty rows: {empty_rows_count} (first 20: {empty_rows_list})")

# 2b
print(f"\n2b. Row 5 FULL formatting:")
data_val_cols = [2, 5, 15, 16, 17, 18, 25, 28, 29, 30, 31, 33, 34, 35, 36, 37, 40, 41, 42, 43]
all_cols = set(data_val_cols) | set(range(1, ws.max_column + 1))

for c in sorted(all_cols):
    cell = ws.cell(row=5, column=c)
    letter = get_column_letter(c)
    val = cell.value
    f = cell.font
    fi = cell.fill
    b = cell.border
    a = cell.alignment
    print(f"  Col {letter} (col {c}): value={repr(val)}")
    print(f"    Font: bold={f.bold}, italic={f.italic}, color={f.color}, name={f.name}, size={f.size}")
    print(f"    Fill: pattern_type={fi.patternType}, fgColor={fi.fgColor.rgb if fi.fgColor else None}, bgColor={fi.bgColor.rgb if fi.bgColor else None}")
    print(f"    Border: left={b.left.style}, right={b.right.style}, top={b.top.style}, bottom={b.bottom.style}")
    print(f"    Alignment: h={a.horizontal}, v={a.vertical}, wrap={a.wrap_text}")
    print()

# 2c
print(f"\n2c. Compare formatting of rows 6, 7, 554 with row 5:")
for test_row in [6, 7, 554]:
    print(f"\n  Differences vs row 5 for row {test_row}:")
    diff_count = 0
    for c in range(1, ws.max_column + 1):
        letter = get_column_letter(c)
        cell = ws.cell(row=test_row, column=c)
        ref = ws.cell(row=5, column=c)
        issues = []
        if cell.font != ref.font:
            issues.append(f"font(bold={cell.font.bold},name={cell.font.name},size={cell.font.size},color={cell.font.color})")
        if cell.fill.patternType != ref.fill.patternType or cell.fill.fgColor.rgb != ref.fill.fgColor.rgb:
            issues.append(f"fill(p={cell.fill.patternType},fg={cell.fill.fgColor.rgb if cell.fill.fgColor else None})")
        if cell.border.left.style != ref.border.left.style or cell.border.right.style != ref.border.right.style:
            issues.append(f"border(L={cell.border.left.style},R={cell.border.right.style})")
        if cell.alignment.horizontal != ref.alignment.horizontal or cell.alignment.wrap_text != ref.alignment.wrap_text:
            issues.append(f"align(h={cell.alignment.horizontal},wrap={cell.alignment.wrap_text})")
        if issues:
            diff_count += 1
            print(f"    Col {letter}: {'; '.join(issues)}")
    if diff_count == 0:
        print(f"    -> IDENTICAL to row 5")
    else:
        print(f"    -> {diff_count} columns differ")

# 2d
if ws.max_row >= 555:
    print(f"\n2d. Row 555:")
    row_has_data = any(ws.cell(row=555, column=c).value is not None for c in range(1, ws.max_column + 1))
    print(f"  Has data: {row_has_data}")
    diff_count = 0
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=555, column=c)
        ref = ws.cell(row=5, column=c)
        if cell.font != ref.font or cell.fill.patternType != ref.fill.patternType or cell.border.left.style != ref.border.left.style:
            diff_count += 1
            break
    if diff_count == 0:
        print(f"  Formatting identical to row 5")
    else:
        print(f"  Formatting DIFFERS from row 5")

print("\n" + "=" * 80)
print("3. DMSMatchingTemplateInfo DETAILS")
print("=" * 80)
ws2 = wb["DMSMatchingTemplateInfo"]
print(f"  Dimensions: {ws2.dimensions}")
minc2, minr2, maxc2, maxr2 = range_boundaries(ws2.dimensions)
print(f"  max_row={maxr2}, max_col={maxc2}")
for c in range(1, ws2.max_column + 1):
    letter = get_column_letter(c)
    vals = [ws2.cell(row=r, column=c).value for r in range(1, ws2.max_row + 1)]
    max_row_with_data = max((r for r, v in enumerate(vals, 1) if v is not None), default=0)
    print(f"\n  Column {letter}: max_row_with_data={max_row_with_data}")
    for r in range(1, max_row_with_data + 1):
        v = ws2.cell(row=r, column=c).value
        if v is not None:
            print(f"    Row {r}: {repr(v)}")
print(f"\n  Data Validations:")
if ws2.data_validations:
    for dv in ws2.data_validations.dataValidation:
        print(f"    Range: {dv.sqref}, Type: {dv.type}, Formula1: {dv.formula1}, Formula2: {dv.formula2}")

print("\n" + "=" * 80)
print("4. DNP3_AnalogSignals DETAILED ANALYSIS")
print("=" * 80)
ws3 = wb["DNP3_AnalogSignals"]
print(f"\n4a. Row 5 formatting:")
for c in range(1, ws3.max_column + 1):
    letter = get_column_letter(c)
    cell = ws3.cell(row=5, column=c)
    val = cell.value
    f = cell.font
    fi = cell.fill
    b = cell.border
    a = cell.alignment
    print(f"  Col {letter}: value={repr(val)}")
    print(f"    Font: bold={f.bold}, name={f.name}, size={f.size}, color={f.color}")
    print(f"    Fill: pattern={fi.patternType}, fgColor={fi.fgColor.rgb if fi.fgColor else None}")
    print(f"    Border: L={b.left.style}, R={b.right.style}, T={b.top.style}, B={b.bottom.style}")
    print(f"    Align: h={a.horizontal}, v={a.vertical}, wrap={a.wrap_text}")
    print()
print(f"\n4b. Blank row formatting comparison:")
for test_row in [6, 7]:
    if test_row > ws3.max_row:
        print(f"  Row {test_row} doesn't exist")
        continue
    diff_count = 0
    for c in range(1, ws3.max_column + 1):
        cell = ws3.cell(row=test_row, column=c)
        ref = ws3.cell(row=5, column=c)
        issues = []
        if cell.font != ref.font:
            issues.append("font")
        if cell.fill.patternType != ref.fill.patternType or cell.fill.fgColor.rgb != ref.fill.fgColor.rgb:
            issues.append("fill")
        if cell.border.left.style != ref.border.left.style or cell.border.right.style != ref.border.right.style:
            issues.append("border")
        if cell.alignment.horizontal != ref.alignment.horizontal or cell.alignment.wrap_text != ref.alignment.wrap_text:
            issues.append("align")
        if issues:
            diff_count += 1
    if diff_count == 0:
        print(f"  Row {test_row}: IDENTICAL to row 5")
    else:
        print(f"  Row {test_row}: {diff_count} columns differ from row 5")
print(f"\n4c. Data Validations:")
if ws3.data_validations:
    for dv in ws3.data_validations.dataValidation:
        print(f"  Range: {dv.sqref}, Type: {dv.type}, Formula1: {dv.formula1}")

print("\n" + "=" * 80)
print("5. CONDITIONAL FORMATTING (ALL SHEETS)")
print("=" * 80)
for s in wb.sheetnames:
    ws = wb[s]
    if ws.conditional_formatting:
        print(f"\n  Sheet '{s}':")
        for cf in ws.conditional_formatting:
            print(f"    Range: {cf}, Rules:")
            for rule in cf.rules:
                print(f"      Type: {rule.type}, Priority: {rule.priority}, Formula: {getattr(rule, 'formula', None)}")
    else:
        print(f"\n  Sheet '{s}': None")

print("\n" + "=" * 80)
print("6. DEFINED NAMES AND TABLES")
print("=" * 80)
print(f"\nDefined names: {list(wb.defined_names.keys())}")
for dn in wb.defined_names:
    print(f"  Name: {dn.name}, Attr: {dn.attrText}, Scope: {dn.localSheetId}")

print(f"\nTables per sheet:")
for s in wb.sheetnames:
    ws = wb[s]
    print(f"  Sheet '{s}': {list(ws.tables.keys()) if ws.tables else 'None'}")

print("\n" + "=" * 80)
print("BONUS: All Data Validations on DNP3_DiscreteSignals")
print("=" * 80)
if ws.data_validations:
    for dv in ws.data_validations.dataValidation:
        print(f"  Range: {dv.sqref}, Type: {dv.type}, Formula1: {dv.formula1}, Formula2: {dv.formula2}, AllowBlank: {dv.allow_blank}")

print("\nDONE")
