# structure_validator.py
import os
import json
from openpyxl import load_workbook

def load_structure_config(config_path):
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)

def find_marker_row(ws, markers):
    """
    Ищет строку, первые len(markers) ячеек которой строго равны markers.
    Возвращает индекс строки (1-based) или None.
    """
    for r in range(1, ws.max_row + 1):
        row_vals = [str(ws.cell(row=r, column=c).value).strip() for c in range(1, len(markers) + 1)]
        if row_vals == markers:
            return r
    return None

def normalize_code(code):
    """Приводит код МКБ к единому формату: удаляет пробелы, переносы строк, приводит к верхнему регистру."""
    if code is None:
        return ""
    return "".join(str(code).strip().split()).upper()

def normalize_name(name):
    """Приводит название локализации к единому формату для поиска ключевых слов."""
    if name is None:
        return ""
    return " ".join(str(name).strip().split()).lower()

def validate_file(filepath, config, log_callback=None):
    errors = []
    fname = os.path.basename(filepath)
    try:
        wb = load_workbook(filepath, data_only=True)
    except Exception as e:
        errors.append(f"Не удалось открыть файл {fname}: {e}")
        return errors

    sheets_config = config.get("sheets", {})
    for sheet_name in ["2100", "2200"]:
        if sheet_name not in wb.sheetnames:
            errors.append(f"Отсутствует обязательный лист '{sheet_name}' в {fname}")
            continue

        ws = wb[sheet_name]
        sheet_conf = sheets_config.get(sheet_name, {})
        markers = sheet_conf.get("column_markers_row", ["1","2","3"])

        # 1. Найти строку с маркерами колонок
        marker_row_idx = find_marker_row(ws, markers)
        if marker_row_idx is None:
            errors.append(f"Не найдена строка с маркерами колонок {markers} на листе {sheet_name} в {fname}")
            continue

        # 2. Проверить, что строка 01 следует сразу после маркеров
        row_after_markers = marker_row_idx + 1
        if row_after_markers > ws.max_row:
            errors.append(f"Нет данных после маркеров на листе {sheet_name} в {fname}")
            continue
        b_val = str(ws.cell(row=row_after_markers, column=2).value).strip()
        a_val = str(ws.cell(row=row_after_markers, column=1).value).strip()
        if b_val != "01" or "Злокачественные новообразования" not in a_val:
            errors.append(f"Строка 01 (ЗНО всего) не найдена сразу после маркеров на листе {sheet_name} в {fname}")
        else:
            # Проверка числовых значений в строке 01
            for col_idx in sheet_conf.get("check_numeric_in_row_01", [4,5,7,8,9]):
                if col_idx <= ws.max_column:
                    val = ws.cell(row=row_after_markers, column=col_idx).value
                    if val is not None:
                        try:
                            float(val)
                        except (ValueError, TypeError):
                            errors.append(f"Нечисловое значение в {fname}, лист {sheet_name}, строка 01, колонка {col_idx}: '{val}'")

        # 3. Проверить обязательные строки и соответствие кодов МКБ и названий
        mandatory_rows = sheet_conf.get("mandatory_rows", {})
        numbered_rows = mandatory_rows.get("numbered", [])
        special_rows = mandatory_rows.get("special", [])
        allow_missing_zero = sheet_conf.get("allow_missing_zero_rows", [])
        row_code_map = sheet_conf.get("row_code_map", {})

        found_numbers = {}
        for r in range(marker_row_idx+1, ws.max_row+1):
            b_val = str(ws.cell(row=r, column=2).value).strip()
            if b_val.isdigit():
                found_numbers[b_val] = r
            a_val = str(ws.cell(row=r, column=1).value).strip()
            if "Прочие" in a_val:
                found_numbers["Прочие"] = r

        for num in numbered_rows:
            if num not in found_numbers:
                if num in allow_missing_zero:
                    continue
                errors.append(f"Отсутствует обязательная строка с номером {num} на листе {sheet_name} в {fname}")
        for spec in special_rows:
            if spec not in found_numbers:
                errors.append(f"Отсутствует обязательная строка '{spec}' на листе {sheet_name} в {fname}")

        # Проверка кодов МКБ и названий
        for num, expected in row_code_map.items():
            if num in found_numbers:
                row_idx = found_numbers[num]
                actual_code = ws.cell(row=row_idx, column=3).value
                if normalize_code(actual_code) != normalize_code(expected.get("code", "")):
                    errors.append(f"Несоответствие кода МКБ в строке {num} на листе {sheet_name} в {fname}: ожидается '{expected.get('code','')}', фактически '{actual_code}'")

                # Проверка названия по ключевым словам
                name_keywords = expected.get("name_keywords", [])
                if name_keywords:
                    actual_name = ws.cell(row=row_idx, column=1).value
                    actual_name_norm = normalize_name(actual_name)
                    missing_keywords = [kw for kw in name_keywords if normalize_name(kw) not in actual_name_norm]
                    if missing_keywords:
                        errors.append(f"Несоответствие названия в строке {num} на листе {sheet_name} в {fname}: отсутствуют ключевые слова {missing_keywords} в '{actual_name}'")

        if log_callback and not errors:
            log_callback(f"   ✅ {fname} лист {sheet_name} – структура в порядке")

    # 2120
    if "2120" in wb.sheetnames:
        ws2120 = wb["2120"]
        sheet_conf_2120 = sheets_config.get("2120", {})
        markers_2120 = sheet_conf_2120.get("column_markers_row", ["1","2","3","4","5","6"])
        marker_row_2120 = find_marker_row(ws2120, markers_2120)
        if marker_row_2120 is None:
            errors.append(f"Не найдена строка с маркерами колонок {markers_2120} на листе 2120 в {fname}")
        else:
            data_row = marker_row_2120 + sheet_conf_2120.get("data_row_after_markers", 1)
            if data_row > ws2120.max_row:
                errors.append(f"Нет данных после маркеров на листе 2120 в {fname}")
            else:
                for cell_idx in sheet_conf_2120.get("check_numeric_cells", []):
                    val = ws2120.cell(row=data_row, column=cell_idx).value
                    if val is not None:
                        try:
                            float(val)
                        except (ValueError, TypeError):
                            errors.append(f"Нечисловое значение в {fname}, лист 2120, ячейка ({data_row},{cell_idx}): '{val}'")
    else:
        errors.append(f"Лист 2120 отсутствует в {fname}")

    wb.close()
    if log_callback:
        if not errors:
            log_callback(f"   ✅ {fname} – структура в порядке")
        else:
            for err in errors:
                log_callback(f"   ❌ {err}")
    return errors

def validate_folder(folder, config_path, log_callback=None, log_file=None):
    config = load_structure_config(config_path)
    error_dict = {}
    report_lines = []
    files = [f for f in os.listdir(folder) if f.lower().endswith('.xlsx') and not f.startswith('~$')]
    for file in files:
        filepath = os.path.join(folder, file)
        errs = validate_file(filepath, config, log_callback=None)
        if errs:
            error_dict[file] = errs
        status = "ОШИБКИ" if errs else "ОК"
        report_lines.append(f"{file}: {status}")
        if errs:
            for e in errs:
                report_lines.append(f"   - {e}")

    if log_file:
        os.makedirs(os.path.dirname(log_file), exist_ok=True)
        with open(log_file, 'w', encoding='utf-8') as f:
            f.write("\n".join(report_lines))
    if log_callback:
        for line in report_lines:
            log_callback(line)

    return error_dict