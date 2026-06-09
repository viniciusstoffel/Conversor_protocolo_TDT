import json
import logging
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

from src.excel.workbook_reader import (
    build_column_map,
    find_header_row,
    get_data_rows,
)

CLEAR_MARKER = "__CLEAR__"
MAPPINGS_DIR = Path(__file__).resolve().parent.parent / "mappings"
TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "templates"
LOGS_DIR = Path(__file__).resolve().parent.parent.parent / "logs"
VALUE_TRANSLATIONS_PATH = MAPPINGS_DIR / "value_translations.json"

TEMPLATE_FILES = {
    "iec104_to_dnp3": TEMPLATES_DIR / "dnp3_template.xlsx",
    "dnp3_to_iec104": TEMPLATES_DIR / "iec104_template.xlsx",
}


def _load_mapping(conversion_type: str) -> dict:
    path = MAPPINGS_DIR / f"{conversion_type}.json"
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _load_value_translations(conversion_type: str) -> dict:
    if not VALUE_TRANSLATIONS_PATH.exists():
        return {}
    with open(VALUE_TRANSLATIONS_PATH, encoding="utf-8") as f:
        all_translations = json.load(f)
    return all_translations.get(conversion_type, {})


def _extend_data_validations(ws, header_row: int, max_data_row: int):
    for dv in ws.data_validations.dataValidation:
        try:
            ranges_str = str(dv.sqref)
            parts = ranges_str.split()
            new_parts = []
            for part in parts:
                part = part.strip()
                if not part:
                    continue
                try:
                    min_col, min_row, max_col, max_row = range_boundaries(part)
                    if min_row >= header_row:
                        new_range = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_data_row}"
                        new_parts.append(new_range)
                    else:
                        new_parts.append(part)
                except Exception:
                    new_parts.append(part)
            dv.sqref = " ".join(new_parts)
        except Exception:
            pass


def _get_logger(conversion_type: str) -> tuple[logging.Logger, Path]:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y_%m_%d_%H_%M")
    log_file = LOGS_DIR / f"conversion_{timestamp}.log"
    logger = logging.getLogger(f"converter_{timestamp}")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(message)s"))
    logger.addHandler(fh)
    return logger, log_file


def _copy_cell_style(src_cell, dst_cell):
    try:
        if src_cell.has_style:
            dst_cell.font = src_cell.font.copy()
            dst_cell.border = src_cell.border.copy()
            dst_cell.fill = src_cell.fill.copy()
            dst_cell.number_format = src_cell.number_format
            dst_cell.alignment = src_cell.alignment.copy()
    except Exception:
        pass


def _apply_row_formatting(ws, ref_row: int, start_row: int, end_row: int, max_col: int):
    for row in range(start_row, end_row + 1):
        for col in range(1, max_col + 1):
            try:
                src = ws.cell(row=ref_row, column=col)
                dst = ws.cell(row=row, column=col)
                _copy_cell_style(src, dst)
            except Exception:
                pass


def _resize_tables_xlwings(dest_path: str | Path, sheets_info: list[tuple[str, int, int]], logger: logging.Logger):
    import xlwings as xw

    app = xw.App(visible=False)
    try:
        book = app.books.open(str(dest_path))
        for sheet_name, header_row, max_data_row in sheets_info:
            if sheet_name not in [s.name for s in book.sheets]:
                continue
            sheet = book.sheets[sheet_name]
            for table in sheet.api.ListObjects:
                r = table.Range
                expected_rows = max_data_row - r.Row + 1
                columns = r.Columns.Count
                expected_cols = r.Column + columns - 1
                if expected_rows != r.Rows.Count:
                    new_rng = sheet.range((r.Row, r.Column), (max_data_row, expected_cols))
                    table.Resize(new_rng.api)
                    logger.info(f"  [TABLE] '{sheet_name}': resized to {new_rng.address}")
        book.save()
        book.close()
    except Exception as e:
        logger.warning(f"  Table resize: {e}")
    finally:
        try:
            app.quit()
        except Exception:
            pass


def convert(
    source_path: str | Path,
    dest_path: str | Path,
    conversion_type: str,
    progress_callback: Optional[Callable] = None,
) -> tuple[bool, str, Optional[Path]]:
    logger, log_file = _get_logger(conversion_type)
    mapping = _load_mapping(conversion_type)
    value_translations = _load_value_translations(conversion_type)
    source_proto = mapping["_metadata"]["source_protocol"]
    target_proto = mapping["_metadata"]["target_protocol"]
    template_path = TEMPLATE_FILES.get(conversion_type)

    logger.info(f"Conversão iniciada: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    logger.info(f"Origem: {source_proto}")
    logger.info(f"Destino: {target_proto}")
    logger.info(f"Arquivo: {Path(source_path).resolve()}")
    logger.info("")

    if not template_path or not template_path.exists():
        msg = f"Template nao encontrado: {template_path}"
        logger.error(msg)
        return False, msg, None

    try:
        shutil.copy2(template_path, dest_path)
        wb_dest = load_workbook(dest_path)
        wb_src = load_workbook(source_path, data_only=True)
    except FileNotFoundError:
        return False, "Arquivo de origem nao encontrado.", None
    except PermissionError:
        return False, "Arquivo bloqueado por outro programa. Feche e tente novamente.", None
    except Exception as e:
        return False, f"Erro ao abrir arquivo: {e}", None

    cleared_fields: list[tuple[int, str]] = []
    translated_fields: list[tuple[int, str, Any, Any]] = []
    sheets_ok: list[str] = []
    sheets_warn: list[str] = []
    sheets_in_template: list[str] = []
    sheets_to_format: list[tuple[str, int, int]] = []  # for xlwings pass
    rtu_rename_map: dict[str, str] = {}

    for source_sheet_name, sheet_mapping in mapping.items():
        if source_sheet_name.startswith("_"):
            continue

        target_sheet_name = sheet_mapping["target_sheet"]
        header_keywords = sheet_mapping.get("header_keywords", [])
        col_mapping: dict = sheet_mapping.get("columns", {})

        if source_sheet_name not in wb_src.sheetnames:
            logger.warning(f"[AVISO] Sheet origem '{source_sheet_name}' nao encontrada. Pulando.")
            sheets_warn.append(f"  [ERRO] {source_sheet_name} (nao encontrada na origem)")
            if progress_callback:
                progress_callback(f"Sheet {source_sheet_name} nao encontrada na origem. Pulando.")
            continue

        if target_sheet_name not in wb_dest.sheetnames:
            logger.warning(f"[AVISO] Sheet destino '{target_sheet_name}' nao encontrada no template.")
            sheets_warn.append(f"  [ERRO] {target_sheet_name} (nao encontrada no template)")
            continue

        ws_src = wb_src[source_sheet_name]
        ws_dst = wb_dest[target_sheet_name]

        src_header_row = find_header_row(ws_src, header_keywords)
        if src_header_row is None:
            logger.warning(f"[AVISO] Cabecalho nao encontrado em '{source_sheet_name}'. Pulando.")
            sheets_warn.append(f"  [ERRO] {source_sheet_name} -> {target_sheet_name} (cabecalho nao encontrado na origem)")
            continue

        tgt_header_row = find_header_row(ws_dst, header_keywords)
        if tgt_header_row is None:
            logger.warning(f"[AVISO] Cabecalho nao encontrado no template '{target_sheet_name}'. Pulando.")
            sheets_warn.append(f"  [ERRO] {target_sheet_name} (cabecalho nao encontrado no template)")
            continue

        src_col_map = build_column_map(ws_src, src_header_row)
        tgt_col_map = build_column_map(ws_dst, tgt_header_row)

        data_rows = list(get_data_rows(ws_src, src_header_row))
        row_count = len(data_rows)
        max_data_row = tgt_header_row + row_count

        for row_offset, src_row_idx in enumerate(data_rows):
            dst_row = tgt_header_row + 1 + row_offset

            for src_col_name, target_action in col_mapping.items():
                if target_action is None:
                    continue

                src_col_idx = src_col_map.get(src_col_name)
                src_val = None
                if src_col_idx is not None:
                    src_val = ws_src.cell(row=src_row_idx, column=src_col_idx).value

                if isinstance(target_action, dict):
                    tgt_name = target_action.get("target")
                    translation_key = target_action.get("translation")
                    compose_template = target_action.get("compose")
                    force_val = target_action.get("force_value")
                    default_val = target_action.get("default")
                    tgt_col_idx = tgt_col_map.get(tgt_name) if tgt_name else None

                    if force_val is not None:
                        if tgt_col_idx is not None:
                            ws_dst.cell(row=dst_row, column=tgt_col_idx).value = force_val if src_val not in (None, '') else None
                        continue

                    if compose_template and tgt_col_idx is not None:
                        composed = compose_template
                        for field_match in re.finditer(r'\{([^}]+)\}', compose_template):
                            field_name = field_match.group(1)
                            field_col = src_col_map.get(field_name)
                            if field_col:
                                field_val = ws_src.cell(row=src_row_idx, column=field_col).value
                                placeholder = f'{{{field_name}}}'
                                composed = composed.replace(placeholder, str(field_val or ''))
                        ws_dst.cell(row=dst_row, column=tgt_col_idx).value = composed
                        continue

                    if translation_key and tgt_col_idx is not None:
                        translation_table = value_translations.get(translation_key, {})
                        dst_cell = ws_dst.cell(row=dst_row, column=tgt_col_idx)
                        if src_val is not None:
                            translated_val = translation_table.get(src_val)
                            if translated_val is not None:
                                dst_cell.value = translated_val
                                translated_fields.append((dst_row, src_col_name, src_val, translated_val))
                            else:
                                dst_cell.value = default_val if default_val is not None else None
                                if src_val is not None:
                                    cleared_fields.append((dst_row, f"{src_col_name} (sem traducao para '{src_val}')"))
                        elif default_val is not None:
                            dst_cell.value = default_val
                        else:
                            dst_cell.value = None
                            cleared_fields.append((dst_row, src_col_name))
                        continue

                    if tgt_col_idx is not None:
                        ws_dst.cell(row=dst_row, column=tgt_col_idx).value = None
                        cleared_fields.append((dst_row, src_col_name))
                    continue

                if target_action == CLEAR_MARKER:
                    tgt_clear_idx = tgt_col_map.get(src_col_name)
                    if tgt_clear_idx is not None:
                        ws_dst.cell(row=dst_row, column=tgt_clear_idx).value = None
                    cleared_fields.append((dst_row, src_col_name))
                    continue

                tgt_col_idx = tgt_col_map.get(target_action)
                if tgt_col_idx is not None:
                    dst_cell = ws_dst.cell(row=dst_row, column=tgt_col_idx)
                    dst_cell.value = src_val

        if source_sheet_name in ("IEC104_RTUs", "DNP3_RTUs"):
            rtu_col = src_col_map.get("Remote Unit") or src_col_map.get("Remote Unit (Terminal Server) Name")
            if rtu_col and data_rows:
                rtu_val = ws_src.cell(row=data_rows[0], column=rtu_col).value
                if rtu_val:
                    m = re.match(r'^(.+)_(\d+)$', str(rtu_val))
                    if m:
                        old_name = str(rtu_val)
                        new_name = f"{m.group(1)}_{int(m.group(2)) + 1}"
                        rtu_rename_map[old_name] = new_name
                        logger.info(f"Unidade remota renomeada: '{old_name}' -> '{new_name}'")

        _extend_data_validations(ws_dst, tgt_header_row, max_data_row)

        items_to_migrate = []
        for cf_rule in list(ws_dst.conditional_formatting._cf_rules):
            try:
                range_str = str(cf_rule.sqref)
                min_col, min_row, max_col, max_row = range_boundaries(range_str)
                if min_row >= tgt_header_row and max_row < max_data_row:
                    new_range = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_data_row}"
                    items_to_migrate.append((cf_rule, new_range))
            except Exception:
                pass

        for old_cf, new_range in items_to_migrate:
            rules = ws_dst.conditional_formatting._cf_rules.pop(old_cf, [])
            for rule in rules:
                ws_dst.conditional_formatting.add(new_range, rule)

        _apply_row_formatting(ws_dst, tgt_header_row + 1, tgt_header_row + 1, max_data_row, ws_dst.max_column)

        sheets_to_format.append((target_sheet_name, tgt_header_row, max_data_row))

        sheets_ok.append(f"  [OK] {source_sheet_name} -> {target_sheet_name} ({row_count} registro(s))")
        if progress_callback:
            progress_callback(f"Convertido: {source_sheet_name} -> {target_sheet_name} ({row_count} linhas)")

    if rtu_rename_map:
        logger.info("Renomeando unidade remota em todas as sheets...")
        for sheet_name in wb_dest.sheetnames:
            ws = wb_dest[sheet_name]
            for row in range(1, (ws.max_row or 0) + 1):
                for col in range(1, (ws.max_column or 0) + 1):
                    cell = ws.cell(row=row, column=col)
                    if cell.value and isinstance(cell.value, str):
                        for old_name, new_name in rtu_rename_map.items():
                            if old_name in cell.value:
                                cell.value = cell.value.replace(old_name, new_name)

    target_sheets = {
        v["target_sheet"]
        for v in mapping.values()
        if isinstance(v, dict) and "target_sheet" in v
    }

    for sheet_name in wb_dest.sheetnames:
        if sheet_name in target_sheets:
            continue

        ws = wb_dest[sheet_name]
        hr = find_header_row(ws, ["Name", "Delete", "Alias", "Custom ID", "Limit", "Value"])
        if hr and hr < (ws.max_row or 0):
            for r in range(hr + 1, (ws.max_row or 0) + 1):
                for c in range(1, (ws.max_column or 0) + 1):
                    ws.cell(row=r, column=c).value = None
            logger.info(f"  [LIMPADO] {sheet_name}: dados limpos a partir da linha {hr + 1}")
            sheets_in_template.append(f"  [LIMPADO] {sheet_name}")
        else:
            sheets_in_template.append(f"  [TEMPLATE] {sheet_name}")

    try:
        wb_dest.save(dest_path)
        wb_dest.close()
        wb_src.close()
    except PermissionError:
        return False, "Arquivo destino bloqueado. Feche e tente novamente.", None
    except Exception as e:
        return False, f"Erro ao salvar arquivo: {e}", None

    if sheets_to_format:
        logger.info("Redimensionando tabelas com xlwings...")
        _resize_tables_xlwings(dest_path, sheets_to_format, logger)
        logger.info("Tabelas atualizadas.")

    logger.info("Sheets processadas (origem -> destino):")
    for s in sheets_ok:
        logger.info(s)
    for s in sheets_warn:
        logger.info(s)
    logger.info("")

    logger.info("Sheets do template preservadas:")
    for s in sheets_in_template:
        logger.info(s)
    logger.info("")

    if translated_fields:
        logger.info("Valores traduzidos:")
        for row_idx, field_name, src_val, dst_val in translated_fields:
            logger.info(f"  Linha {row_idx}: \"{field_name}\" = '{src_val}' -> '{dst_val}'")
        logger.info("")

    if cleared_fields:
        logger.info("Campos zerados:")
        for row_idx, field_name in cleared_fields:
            logger.info(f"  Linha {row_idx}: \"{field_name}\" removido.")
        logger.info("")

    logger.info(f"Conversao concluida: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    if progress_callback:
        progress_callback("Conversao concluida com sucesso!")

    return True, "Conversao concluida com sucesso!", log_file
