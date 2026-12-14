# converter.py
import os
import re
import shutil
import json
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import openpyxl

from core.paths import app_dir

# ===== КАНОНИЧЕСКИЕ ИМЕНА (БЕЗ РАСШИРЕНИЙ) =====
CANONICAL_NAMES = [
    "Башмаковский", "Бековский", "Белинский", "Бессоновский", "Вадинский",
    "Городищенский", "Городская_детская_поликлиника", "Городская_поликлиника",
    "Земетчинский", "Иссинский", "Каменский", "Камешкирский", "Колышлейский",
    "Кузнецкий_г_кузнецк", "Лопатинский", "Лунинский", "Малосердобинский",
    "Мокшанский", "Мсч_59", "Наровчатский", "Неверкинский", "Нижнеломовский",
    "Никольский", "Пачелмский", "Пенза", "Пензенская_область", "Пензенский",
    "Сердобский", "Сосновоборский", "Спасский", "Тамалинский", "Шемышейский",
    "Поликлиника_1", "Поликлиника_2", "Поликлиника_3", "Поликлиника_4",
    "Поликлиника_5", "Поликлиника_6", "Поликлиника_7", "Поликлиника_8",
    "Поликлиника_9", "Поликлиника_10", "Поликлиника_11", "Поликлиника_12",
    "Поликлиника_13", "Поликлиника_14"
]

# ===== УНИВЕРСАЛЬНЫЙ МАППИНГ =====
UNIVERSAL_MAPPING = {
    "башмаково": "Башмаковский",
    "беково": "Бековский",
    "белинский": "Белинский",
    "бессоновка": "Бессоновский",
    "вадинск": "Вадинский",
    "городище": "Городищенский",
    "земетчино": "Земетчинский",
    "исса": "Иссинский",
    "каменка": "Каменский",
    "камешкир": "Камешкирский",
    "колышлей": "Колышлейский",
    "кузнецкий": "Кузнецкий_г_кузнецк",
    "лопатино": "Лопатинский",
    "лунино": "Лунинский",
    "малосердобинский": "Малосердобинский",
    "м-сердоба": "Малосердобинский",
    "мокшан": "Мокшанский",
    "мсч_59": "Мсч_59",
    "заречный": "Мсч_59",
    "наровчат": "Наровчатский",
    "неверкино": "Неверкинский",
    "нижнеломовский": "Нижнеломовский",
    "н-ломов": "Нижнеломовский",
    "никольский": "Никольский",
    "пачелма": "Пачелмский",
    "пенза": "Пенза",
    "пензенская_область": "Пензенская_область",
    "область": "Пензенская_область",
    "пензенский": "Пензенский",
    "сердобск": "Сердобский",
    "сосновоборск": "Сосновоборский",
    "спасск": "Спасский",
    "тамала": "Тамалинский",
    "шемышейка": "Шемышейский",
    "шмешвейка": "Шемышейский",
    "городская_поликлиника": "Городская_поликлиника",
    "городская пол-ка": "Городская_поликлиника",
    "городская п-ка": "Городская_поликлиника",
    "городская поликлиника": "Городская_поликлиника",
    "п-каа": "Городская_поликлиника",
    "городская_детская_поликлиника": "Городская_детская_поликлиника",
    "детская пол-ка": "Городская_детская_поликлиника",
    "детская п-ка": "Городская_детская_поликлиника",
    "детская поликлиника": "Городская_детская_поликлиника",
    "детска ап-ка": "Городская_детская_поликлиника",
    "поликлиника_1": "Поликлиника_1",
    "поликлиника_2": "Поликлиника_2",
    "поликлиника_3": "Поликлиника_3",
    "поликлиника_4": "Поликлиника_4",
    "поликлиника_5": "Поликлиника_5",
    "поликлиника_6": "Поликлиника_6",
    "поликлиника_7": "Поликлиника_7",
    "поликлиника_8": "Поликлиника_8",
    "поликлиника_9": "Поликлиника_9",
    "поликлиника_10": "Поликлиника_10",
    "поликлиника_11": "Поликлиника_11",
    "поликлиника_12": "Поликлиника_12",
    "поликлиника_13": "Поликлиника_13",
    "поликлиника_14": "Поликлиника_14",
    "пол1": "Поликлиника_1",
    "пол2": "Поликлиника_2",
    "пол3": "Поликлиника_3",
    "пол4": "Поликлиника_4",
    "пол5": "Поликлиника_5",
    "пол6": "Поликлиника_6",
    "пол7": "Поликлиника_7",
    "пол8": "Поликлиника_8",
    "пол9": "Поликлиника_9",
    "пол10": "Поликлиника_10",
    "пол11": "Поликлиника_11",
    "пол12": "Поликлиника_12",
    "пол13": "Поликлиника_13",
    "пол14": "Поликлиника_14",
}

CUSTOM_MAPPING_PATH = os.path.join(app_dir(__file__), "custom_mapping.json")

def load_custom_mapping():
    if os.path.exists(CUSTOM_MAPPING_PATH):
        with open(CUSTOM_MAPPING_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

def save_custom_mapping(mapping):
    with open(CUSTOM_MAPPING_PATH, 'w', encoding='utf-8') as f:
        json.dump(mapping, f, ensure_ascii=False, indent=2)

def normalize_filename_for_mapping(filename):
    name = filename
    # B3: отбрасываем расширение .xlsx/.xls, иначе «пенза.xlsx» превращалось
    # в «пенза_xlsx» и не находилось в маппинге. Внутренние точки (напр. «г. Пенза»)
    # не затрагиваются — отрезается только реальное расширение Excel.
    lower = name.lower()
    for _ext in ('.xlsx', '.xls'):
        if lower.endswith(_ext):
            name = name[:-len(_ext)]
            break
    name = re.sub(r'^F7[_\s]*', '', name, flags=re.IGNORECASE)
    name = re.sub(r'\d+\s*мес(?:яц(?:ев)?)?\.?\s*\d*', '', name, flags=re.IGNORECASE)
    name = re.sub(r'\d{4}\s*г\.?', '', name)
    name = re.sub(r'\([^)]*\)', '', name)
    name = re.sub(r'[.,\-]', ' ', name)
    name = re.sub(r'\s+', '_', name)
    name = name.strip('_')
    return name.lower()

def extract_number_from_poliklinika(name):
    match = re.search(r'(?:пол|поликлиника)[_\s]*(\d+)', name, re.IGNORECASE)
    if match:
        return match.group(1)
    return None

def get_canonical_name(filename, custom_mapping):
    if filename in custom_mapping:
        val = custom_mapping[filename]
        if val.endswith('.xlsx'):
            val = val[:-5]
        return val
    norm = normalize_filename_for_mapping(filename)
    if norm in UNIVERSAL_MAPPING:
        return UNIVERSAL_MAPPING[norm]
    num = extract_number_from_poliklinika(norm)
    if num:
        candidate = f"Поликлиника_{num}"
        if candidate in CANONICAL_NAMES:
            return candidate
    extracted = extract_name_from_sheet(filename)
    if extracted:
        extracted_norm = normalize_filename_for_mapping(extracted)
        if extracted_norm in UNIVERSAL_MAPPING:
            return UNIVERSAL_MAPPING[extracted_norm]
        num_ext = extract_number_from_poliklinika(extracted_norm)
        if num_ext:
            candidate = f"Поликлиника_{num_ext}"
            if candidate in CANONICAL_NAMES:
                return candidate
    return None

def extract_name_from_sheet(filepath):
    try:
        if filepath.lower().endswith('.xls'):
            df = pd.read_excel(filepath, sheet_name="2100", header=None, dtype=str, nrows=5, engine='xlrd')
        else:
            df = pd.read_excel(filepath, sheet_name="2100", header=None, dtype=str, nrows=5)
    except Exception:
        return None
    for idx in [3, 2]:
        if idx < len(df):
            val = df.iloc[idx, 0]
            if pd.notna(val) and str(val).strip():
                raw = str(val).strip()
                if ":" in raw:
                    raw = raw.split(":", 1)[1].strip()
                return raw
    return None

def sanitize_filename(name):
    name = re.sub(r'[^\w\-]', '_', name, flags=re.UNICODE)
    name = re.sub(r'_+', '_', name)
    name = name.strip('_')
    if len(name) > 100:
        name = name[:100]
    if not name:
        name = "file"
    return name

def simplify_extracted_name(name):
    if ',' in name:
        name = name.split(',')[0].strip()
    if ';' in name:
        name = name.split(';')[0].strip()
    words = name.split('_')
    if len(name) > 30 and len(words) > 3:
        name = '_'.join(words[:3])
    seen = []
    for w in words:
        if w not in seen:
            seen.append(w)
    name = '_'.join(seen)
    return name

def clean_original_filename(orig_name):
    base = os.path.splitext(orig_name)[0]
    base = re.sub(r'^F7[\s_]+', '', base, flags=re.IGNORECASE)
    base = re.sub(r'\d+\s*(мес|месяц|год)[а-я]*\s*\d*', '', base, flags=re.IGNORECASE)
    base = re.sub(r'\d{4}\s*г\.?', '', base)
    base = re.sub(r'\d+[\.\s]*мес\.?\d*', '', base)
    base = re.sub(r'\([^)]*\)', '', base)
    base = re.sub(r',.*$', '', base)
    base = re.sub(r';.*$', '', base)
    base = re.sub(r'^[А-Яа-я]\.?\s+', '', base)
    base = re.sub(r'\s+[А-Яа-я]\.?$', '', base)
    base = re.sub(r'\.', '', base)
    base = re.sub(r'[\s\-]+', '_', base).strip('_')
    if not base:
        base = "file"
    return base

def is_bad_name(name):
    if ',' in name or ';' in name:
        return True
    if name.count('_') > 2:
        return True
    if len(name) > 60:
        return True
    words = name.split('_')
    if len(words) != len(set(words)):
        return True
    return False

# ===== ЛОГГЕР =====
KEEP_LOGS = 10  # сколько последних логов каждого вида хранить

def cleanup_old_logs(log_dir, patterns, keep=KEEP_LOGS):
    """C1: старые логи копятся бесконечно — оставляем только последние `keep`."""
    import glob as _glob
    for pattern in patterns:
        try:
            files = sorted(_glob.glob(os.path.join(log_dir, pattern)),
                           key=os.path.getmtime, reverse=True)
        except OSError:
            continue
        for old_file in files[keep:]:
            try:
                os.remove(old_file)
            except OSError:
                pass

class ConverterLogger:
    def __init__(self):
        log_dir = os.path.join(app_dir(__file__), "logs")
        os.makedirs(log_dir, exist_ok=True)
        cleanup_old_logs(log_dir, ["converter_log_*.txt"])
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.log_path = os.path.join(log_dir, f"converter_log_{timestamp}.txt")
        self.file = open(self.log_path, 'w', encoding='utf-8')
        self.write("=== ЛОГ КОНВЕРТАЦИИ ===\n")
        self.write(f"Начало: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        self.write("=" * 60 + "\n")

    def write(self, msg):
        self.file.write(msg + "\n")
        self.file.flush()

    def close(self):
        self.write("=" * 60 + "\n")
        self.write(f"Конец: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        self.file.close()

    def log_file_processing(self, filename, canonical_name, dest_path, status="ok"):
        self.write(f"Файл: {filename}")
        self.write(f"  Каноническое имя: {canonical_name}")
        self.write(f"  Путь назначения: {dest_path}")
        self.write(f"  Статус: {status}")

    def log_mapping_fail(self, filename, reason):
        self.write(f"Файл: {filename} - НЕ РАСПОЗНАН")
        self.write(f"  Причина: {reason}")

    def log_duplicate(self, canonical_name, existing_file, new_file, decision):
        self.write(f"ДУБЛИКАТ для {canonical_name}.xlsx")
        self.write(f"  Существующий файл: {existing_file}")
        self.write(f"  Новый файл: {new_file}")
        self.write(f"  Решение: {decision}")

    def log_user_mapping(self, canonical, original_file):
        self.write(f"Пользователь назначил: {original_file} -> {canonical}.xlsx")

    def log_error(self, msg):
        self.write(f"ОШИБКА: {msg}")

# ===== ДИАЛОГ НЕИЗВЕСТНОГО ФАЙЛА =====
class UnknownFileDialog(tk.Toplevel):
    def __init__(self, parent, filename, extracted_name, log_callback=None):
        super().__init__(parent)
        self.title("Неизвестный файл")
        self.geometry("600x300")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.result = None

        tk.Label(self, text="Не удалось распознать файл:", font=('Arial', 10, 'bold')).pack(pady=10)
        tk.Label(self, text=filename, font=('Arial', 10), fg='blue').pack()
        tk.Label(self, text=f"Извлечено / предложено: {extracted_name}", font=('Arial', 9), fg='gray').pack(pady=5)
        tk.Label(self, text="Выберите соответствующее каноническое имя или удалите файл:", font=('Arial', 9)).pack(pady=5)

        self.selected = tk.StringVar()
        combo = ttk.Combobox(self, values=sorted(CANONICAL_NAMES), textvariable=self.selected, state='readonly', width=50)
        combo.pack(pady=10)
        if extracted_name in CANONICAL_NAMES:
            combo.set(extracted_name)
        else:
            combo.current(0)

        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=15)
        ttk.Button(btn_frame, text="Выбрать", command=self.on_choose, width=15).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="Удалить (пропустить)", command=self.on_delete, width=15).pack(side=tk.LEFT, padx=10)

        self.wait_window()

    def on_choose(self):
        choice = self.selected.get()
        if choice:
            self.result = choice
            self.destroy()
        else:
            messagebox.showwarning("Предупреждение", "Выберите имя из списка.")

    def on_delete(self):
        self.result = None
        self.destroy()

# ===== ДИАЛОГ ДЛЯ НЕДОСТАЮЩЕГО ФАЙЛА (С ВОЗМОЖНОСТЬЮ ВЫБРАТЬ ЛЮБОЙ ФАЙЛ ИЛИ ОБЗОР) =====
class MissingFileDialog(tk.Toplevel):
    def __init__(self, parent, canonical_name, all_original_files, log_callback=None):
        super().__init__(parent)
        self.title("Отсутствует файл")
        self.geometry("650x250")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.result = None
        self.selected_file = tk.StringVar()

        self.all_files = all_original_files
        self.log_callback = log_callback

        tk.Label(self, text=f"Не хватает файла для: {canonical_name}.xlsx", font=('Arial', 10, 'bold')).pack(pady=10)
        tk.Label(self, text="Выберите исходный файл, который соответствует этому имени, или укажите файл вручную:", font=('Arial', 9)).pack(pady=5)

        # Список файлов + поле выбора
        frame = ttk.Frame(self)
        frame.pack(fill=tk.X, padx=20, pady=5)

        self.combo = ttk.Combobox(frame, values=sorted(self.all_files), textvariable=self.selected_file, state='readonly', width=50)
        self.combo.pack(side=tk.LEFT, padx=5)
        if self.all_files:
            self.combo.current(0)

        btn_browse = ttk.Button(frame, text="Обзор...", command=self.browse_file, width=10)
        btn_browse.pack(side=tk.LEFT, padx=5)

        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=15)
        ttk.Button(btn_frame, text="Выбрать", command=self.on_choose, width=15).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="Игнорировать", command=self.on_ignore, width=15).pack(side=tk.LEFT, padx=10)

        self.wait_window()

    def browse_file(self):
        file_path = filedialog.askopenfilename(
            title="Выберите исходный файл",
            filetypes=[("Excel файлы", "*.xlsx;*.xls"), ("Все файлы", "*.*")]
        )
        if file_path:
            # Показываем только имя файла, но сохраняем полный путь
            self.selected_file.set(os.path.basename(file_path))
            # Запоминаем полный путь для использования
            self.selected_file_full = file_path
            # Также добавляем в список, если его там нет
            values = list(self.combo['values'])
            if os.path.basename(file_path) not in values:
                values.append(os.path.basename(file_path))
                self.combo['values'] = sorted(values)

    def on_choose(self):
        choice = self.selected_file.get()
        if choice:
            # B4: приоритет у файла, выбранного через «Обзор» (полный путь).
            # Раньше если имя выбранного извне файла совпадало с именем в исходной
            # папке, молча брался файл ИЗ ИСХОДНОЙ папки — не тот, что выбрал пользователь.
            full = getattr(self, 'selected_file_full', None)
            if full and os.path.basename(full) == choice:
                self.result = full
            elif choice in self.all_files:
                self.result = choice
            else:
                self.result = full if full else choice
            self.destroy()
        else:
            messagebox.showwarning("Предупреждение", "Выберите файл из списка или через Обзор.")

    def on_ignore(self):
        self.result = None
        self.destroy()

# ===== БЕЗОПАСНОЕ КОПИРОВАНИЕ/КОНВЕРТАЦИЯ =====
def safe_convert_file(src, dst, logger):
    temp_dir = os.path.dirname(dst)
    temp_name = f"temp_{os.getpid()}_{os.path.basename(dst)}"
    temp_path = os.path.join(temp_dir, temp_name)

    try:
        if src.lower().endswith('.xls'):
            df_dict = pd.read_excel(src, sheet_name=None, header=None, dtype=str, engine='xlrd')
            with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
                for sheet, data in df_dict.items():
                    data.to_excel(writer, sheet_name=sheet, index=False, header=False)
        else:
            shutil.copy2(src, temp_path)

        if os.path.getsize(temp_path) == 0:
            logger.write(f"Ошибка: временный файл {temp_path} имеет нулевой размер")
            os.remove(temp_path)
            return False

        try:
            wb = openpyxl.load_workbook(temp_path, read_only=True)
            wb.close()
        except Exception as e:
            logger.write(f"Ошибка при проверке временного файла {temp_path}: {e}")
            os.remove(temp_path)
            return False

        if os.path.exists(dst):
            os.remove(dst)

        os.rename(temp_path, dst)
        return True

    except Exception as e:
        logger.write(f"Ошибка при копировании/конвертации {src} -> {dst}: {e}")
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except:
                pass
        return False

# ===== ОСНОВНАЯ ФУНКЦИЯ =====
def convert_folder(input_folder, output_folder=None, log_callback=None, parent_window=None, strict=False):
    """strict=True (E1, строгий режим): если какой-то файл НЕ удалось
    сконвертировать/прочитать — конвертация падает с RuntimeError,
    чтобы генерация отчётов не продолжалась по неполным данным."""
    if log_callback is None:
        log_callback = print

    logger = ConverterLogger()
    log_callback(f"Лог конвертации: {logger.log_path}")

    custom_mapping = load_custom_mapping()
    failed_files = []  # имена файлов, конвертация которых не удалась

    if output_folder is None:
        output_folder = os.path.join(input_folder, "converted")

    if os.path.exists(output_folder):
        shutil.rmtree(output_folder)
    os.makedirs(output_folder, exist_ok=True)

    files = [f for f in os.listdir(input_folder)
             if os.path.isfile(os.path.join(input_folder, f))
             and f.lower().endswith(('.xls', '.xlsx'))
             and not f.startswith('~$')]

    total = len(files)
    log_callback(f"Найдено файлов для конвертации: {total}")
    logger.write(f"Всего файлов: {total}")

    used_files = set()

    # ---- ЭТАП 1: Конвертация ----
    for idx, filename in enumerate(files, 1):
        file_path = os.path.join(input_folder, filename)
        log_callback(f"[{idx}/{total}] Обработка: {filename} ...")

        canonical = None

        if filename in custom_mapping:
            val = custom_mapping[filename]
            if val.endswith('.xlsx'):
                val = val[:-5]
            canonical = val
            logger.write(f"Файл: {filename} -> {canonical}.xlsx (пользовательский)")
            log_callback(f"   Использован пользовательский маппинг: '{canonical}'")
        else:
            canonical = get_canonical_name(filename, custom_mapping)
            if canonical:
                logger.write(f"Файл: {filename} -> {canonical}.xlsx")
                log_callback(f"   Маппинг: '{filename}' -> '{canonical}'")
            else:
                extracted = extract_name_from_sheet(file_path)
                if extracted:
                    cleaned = sanitize_filename(extracted)
                    simplified = simplify_extracted_name(cleaned)
                    if is_bad_name(simplified):
                        proposed = clean_original_filename(filename)
                        proposed = sanitize_filename(proposed)
                    else:
                        proposed = simplified
                    proposed = proposed.capitalize()
                    logger.log_mapping_fail(filename, f"Извлечено: {extracted}")
                    log_callback(f"   Резерв: извлечено '{extracted}' -> '{proposed}'")
                else:
                    proposed = clean_original_filename(filename)
                    proposed = sanitize_filename(proposed).capitalize()
                    logger.log_mapping_fail(filename, "Не удалось извлечь, очистка имени")
                    log_callback(f"   Резерв: очистка имени -> '{proposed}'")

                if proposed in CANONICAL_NAMES:
                    canonical = proposed
                else:
                    if parent_window:
                        dialog = UnknownFileDialog(parent_window, filename, proposed, log_callback)
                        if dialog.result is not None:
                            canonical = dialog.result
                            custom_mapping[filename] = canonical + ".xlsx"
                            save_custom_mapping(custom_mapping)
                            logger.log_user_mapping(canonical, filename)
                            log_callback(f"   Пользователь выбрал: '{canonical}'")
                        else:
                            log_callback(f"   ❌ Файл удалён (пропущен) пользователем.")
                            logger.write(f"Файл {filename} удалён (пропущен) пользователем.")
                            continue
                    else:
                        log_callback(f"   ❌ Нет родительского окна, файл пропущен.")
                        logger.write(f"Файл {filename} пропущен (нет окна).")
                        continue

        if canonical and canonical.endswith('.xlsx'):
            canonical = canonical[:-5]

        if canonical not in CANONICAL_NAMES:
            if parent_window:
                dialog = UnknownFileDialog(parent_window, filename, canonical, log_callback)
                if dialog.result is not None:
                    canonical = dialog.result
                    custom_mapping[filename] = canonical + ".xlsx"
                    save_custom_mapping(custom_mapping)
                    logger.log_user_mapping(canonical, filename)
                    log_callback(f"   Пользователь выбрал: '{canonical}'")
                else:
                    log_callback(f"   ❌ Файл удалён (пропущен) пользователем.")
                    logger.write(f"Файл {filename} удалён (пропущен) пользователем.")
                    continue
            else:
                log_callback(f"   ❌ Имя не в списке, нет окна, пропущен.")
                logger.write(f"Файл {filename} пропущен (имя не в списке).")
                continue

        dest_name = canonical + ".xlsx"
        dest_path = os.path.join(output_folder, dest_name)

        if os.path.exists(dest_path):
            if parent_window:
                resp = messagebox.askyesno("Конфликт имён", f"Файл '{dest_name}' уже существует.\nЗаменить его?", icon='question')
                if resp:
                    if safe_convert_file(file_path, dest_path, logger):
                        log_callback(f"   🗑️ Файл '{dest_name}' заменён.")
                        logger.log_duplicate(canonical, dest_path, file_path, "replace")
                    else:
                        log_callback(f"   ❌ Ошибка при замене '{dest_name}'.")
                        logger.log_error(f"Ошибка замены {dest_name} из {filename}")
                        failed_files.append(filename)
                        continue
                else:
                    log_callback(f"   ⚠️ Файл '{dest_name}' уже существует, пропускаем.")
                    logger.log_duplicate(canonical, dest_path, file_path, "skip")
                    continue
            else:
                log_callback(f"   ⚠️ Файл '{dest_name}' уже существует, пропускаем (нет окна).")
                logger.log_duplicate(canonical, dest_path, file_path, "skip (нет окна)")
                continue
        else:
            if safe_convert_file(file_path, dest_path, logger):
                log_callback(f"   ✅ Сохранён как {dest_name}")
                logger.log_file_processing(filename, canonical, dest_path, "ok")
                used_files.add(filename)
            else:
                log_callback(f"   ❌ Ошибка сохранения {dest_name}")
                logger.log_error(f"Ошибка сохранения {dest_path} из {filename}")
                failed_files.append(filename)

    # ---- ЭТАП 2: Проверка полноты ----
    final_names = [f for f in os.listdir(output_folder) if f.endswith('.xlsx')]
    expected_names = [name + ".xlsx" for name in CANONICAL_NAMES]
    missing = [name for name in expected_names if name not in final_names]

    if missing:
        log_callback(f"⚠️ Отсутствуют файлы для: {', '.join(missing)}")
        logger.write(f"Отсутствуют файлы: {', '.join(missing)}")
        if parent_window:
            for missing_name in missing:
                canonical = missing_name[:-5]
                dialog = MissingFileDialog(parent_window, canonical, files, log_callback)
                if dialog.result is not None:
                    src_file = dialog.result
                    # Проверяем, является ли src_file полным путём или именем из исходной папки
                    if os.path.exists(src_file) and os.path.sep in src_file:
                        # Это полный путь к файлу из другого места
                        src_path = src_file
                    else:
                        # Это имя файла из исходной папки
                        src_path = os.path.join(input_folder, src_file)
                    dst_path = os.path.join(output_folder, missing_name)
                    if os.path.exists(src_path):
                        if safe_convert_file(src_path, dst_path, logger):
                            log_callback(f"   ✅ Дополнительно скопирован: {os.path.basename(src_path)} -> {missing_name}")
                            logger.log_file_processing(os.path.basename(src_path), canonical, dst_path, "manual")
                            used_files.add(os.path.basename(src_path))
                        else:
                            log_callback(f"   ❌ Ошибка копирования {os.path.basename(src_path)} -> {missing_name}")
                            logger.log_error(f"Ошибка копирования {os.path.basename(src_path)} в {dst_path}")
                    else:
                        log_callback(f"   ❌ Файл не найден: {src_path}")
                        logger.log_error(f"Файл не найден: {src_path}")
                        failed_files.append(src_file)
                else:
                    log_callback(f"   ⚠️ Пользователь игнорирует {canonical}")
                    logger.write(f"Пользователь игнорирует {canonical}")
        else:
            log_callback("⚠️ Родительское окно не передано, ручной выбор невозможен.")
            logger.write("Ручной выбор невозможен — родительское окно не передано.")

    # ---- Удаление лишних файлов ----
    final_names_after = [f for f in os.listdir(output_folder) if f.endswith('.xlsx')]
    extra = [f for f in final_names_after if f not in expected_names]
    if extra:
        log_callback(f"⚠️ Лишние файлы (должны отсутствовать): {', '.join(extra)}")
        logger.write(f"Лишние файлы: {', '.join(extra)}")
        for f in extra:
            try:
                os.remove(os.path.join(output_folder, f))
                log_callback(f"   🗑️ Удалён лишний файл: {f}")
                logger.write(f"Удалён лишний файл: {f}")
            except Exception as e:
                log_callback(f"   ❌ Ошибка удаления {f}: {e}")
                logger.write(f"Ошибка удаления {f}: {e}")

    log_callback("🎉 Конвертация завершена!")
    logger.write("Конвертация завершена.")
    logger.close()

    # E1 (строгий режим): непрочитанные файлы = недостающие данные => дальше идти нельзя
    if strict and failed_files:
        raise RuntimeError(
            "Конвертация прервана: не удалось обработать файлы: " +
            ", ".join(failed_files) +
            ". Отчёты по неполным данным не формировались. Проверьте исходные файлы.")

    return output_folder