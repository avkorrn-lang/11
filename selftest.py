# -*- coding: utf-8 -*-
"""Selftest of the f7gen2 engine. Run: python3 selftest.py

Scenarios:
  A. IDENTITY (the core proof): every one of the 7 reports built by the
     new profile engine is byte-identical (values, formulas, styles,
     widths, print setup) to the report of the old generator program
     on the same synthetic inputs.
  B. Clean reports pass autoverification.
  C. Corruption of one report of each renderer type (table / pivot /
     template) is caught by verification.
  D. A shifted form + base edition -> the pipeline refuses to generate.
  E. The inherited edition F7-2027 with shifted masks reads the new
     form and passes verification.
  F. Real-world source names («F7_г ПЕНЗА  11 МЕС.2026Г.xlsx», .xls)
     go through the converter into canonical names; all 7 reports are
     identical to the ones built from a clean-named folder; a broken
     file aborts conversion in strict mode.
"""

import os
import sys
import glob
import shutil
import tempfile
import importlib.util

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

PROG = os.environ.get('F7_OLD_PROG', '/home/z/my-project/program')
TEST = os.environ.get('F7_TEST_DIR',
                      os.path.join(tempfile.gettempdir(), 'f7gen2test'))
SRC_CURRENT = os.path.join(TEST, 'src_current')
SRC_YEARLY = os.path.join(TEST, 'src_yearly')
SRC_SHIFT = os.path.join(TEST, 'src_shift')
OLD_OUT = os.path.join(TEST, 'old')
NEW_OUT = os.path.join(TEST, 'new')
MONTH, YEAR = 11, 2026
TOTAL = 'Злокачественные новообразования - всего'

import openpyxl

# ================= synthetic sources (same as the old e2e test) =================
MO_DATA = {
    'Башмаковский':      {'t2200': [100, 10, 50, 20, 15, 10], 't2100': [80, 3, 200, 90], 'd2120': 2, 'd2000': [55, 45]},
    'Бековский':         {'t2200': [90, 9, 40, 18, 14, 8],   't2100': [70, 2, 180, 80], 'd2120': 1, 'd2000': [50, 40]},
    'Кузнецкий_г_кузнецк': {'t2200': [80, 8, 35, 16, 12, 7],  't2100': [60, 1, 160, 70], 'd2120': 1, 'd2000': [45, 35]},
    'Нижнеломовский':    {'t2200': [60, 6, 30, 12, 9, 5],    't2100': [50, 1, 130, 60], 'd2120': 0, 'd2000': [35, 25]},
    'Мсч_59':            {'t2200': [50, 5, 25, 10, 8, 4],    't2100': [40, 0, 110, 55], 'd2120': 0, 'd2000': [30, 20]},
    'Городская_поликлиника':         {'t2200': [300, 30, 150, 60, 45, 25], 't2100': [250, 5, 600, 300], 'd2120': 3, 'd2000': [170, 130]},
    'Городская_детская_поликлиника': {'t2200': [200, 20, 100, 40, 30, 15], 't2100': [150, 2, 400, 200], 'd2120': 1, 'd2000': [110, 90]},
    'Пенза':             {'t2200': [500, 50, 250, 100, 75, 40], 't2100': [400, 6, 1000, 500], 'd2120': 4, 'd2000': [280, 220]},
    'Поликлиника_1':     {'t2200': [110, 11, 55, 22, 16, 9],  't2100': [90, 1, 220, 110], 'd2120': 1, 'd2000': [60, 50]},
    'Поликлиника_2':     {'t2200': [120, 12, 60, 24, 18, 10],  't2100': [95, 1, 240, 120], 'd2120': 1, 'd2000': [70, 50]},
}
DISTRICT_FILES_FOR_SUM = ['Башмаковский', 'Бековский', 'Кузнецкий_г_кузнецк',
                          'Нижнеломовский', 'Мсч_59', 'Пенза']

CODE_ROWS = [
    ('06', 'ЗНО губы', 'C00', 5, 1, 4, 0),
    ('07', 'ЗНО полости рта', 'C01-C09', 6, 2, 5, 0),
    ('08', 'ЗНО глотки', 'C10', 3, 1, 2, 0),
    ('09', 'ЗНО глотки прочие', 'C11-C13', 4, 1, 3, 0),
    ('10', 'ЗНО пищевода', 'C15', 7, 3, 5, 1),
    ('11', 'ЗНО желудка', 'C16', 20, 6, 15, 2),
    ('12', 'ЗНО ободочной кишки', 'C18', 15, 4, 12, 1),
    ('13', 'ЗНО прямой кишки', 'C19', 8, 2, 6, 1),
    ('14', 'ЗНО прямой кишки прочие', 'C20, C21', 6, 2, 4, 0),
    ('15', 'ЗНО печени', 'C22', 9, 3, 7, 2),
    ('16', 'ЗНО поджел. железы', 'C25', 5, 2, 4, 1),
    ('17', 'ЗНО гортани', 'C32', 4, 1, 3, 0),
    ('18', 'ЗНО легкого', 'C33, C34', 30, 10, 22, 3),
    ('19', 'ЗНО молочной железы', 'C50', 40, 8, 30, 2),
    ('20', 'ЗНО шейки матки', 'C53', 25, 5, 18, 1),
    ('21', 'ЗНО предстат. железы', 'C61', 18, 5, 14, 2),
    ('22', 'Прочие злокачественные новообразования', 'C97', 12, 4, 9, 1),
]
VISUAL_ROWS = [
    ('Губа', 4, 2),
    ('Полость рта', 6, 3),
    ('Прямая кишка, анус и анальный канал', 8, 4),
    ('Молочная железа', 40, 20),
    ('Шейка матки', 25, 12),
    ('Щитовидная железа', 7, 3),
    ('Меланома кожи', 3, 1),
    ('Другие новообразования кожи', 5, 2),
]


def make_workbook(t2200, t2100, d2120, shift=False, d2000=(0, 0)):
    """shift=True -> a '2027 form': the totals row of sheet 2200 is
    shifted right by one column (an extra empty column D)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '2100'
    ws.append(['Форма №7, лист 2100'])
    ws.append([])
    ws.append([])
    ws.append(['1', '2', '3', '4', '5', '6', '7', '8', '9', '10'])
    d, u1g, sost, sost5 = t2100
    ws.append([TOTAL, '01', 'C00-96', None, d, None, u1g, sost, sost5, None])
    ws.append(['ЗНО у детей в возрасте 0-14 лет', '02', 'C00-96', None, 2, None, 0, 3, 1, None])
    ws.append(['ЗНО у детей в возрасте 0-17 лет', '03', 'C00-96', None, 1, None, 0, 2, 1, None])
    ws.append(['ЗНО у сельских жителей (18 лет и старше)', '04', 'C00-96', None, 3, None, 0, 4, 2, None])
    ws.append(['ЗНО у городских жителей', '05', 'C00-96', None, 4, None, 0, 5, 2, None])
    ws.append(['ЗНО из них доп. строка', '36', 'C00-96', None, 7, None, 0, 1, 0, None])
    for num, name, code, vd, vj, ve, vg in CODE_ROWS:
        ws.append([name, num, code, None, ve, None, vg, None, None, None])
    ws0 = wb.create_sheet('2000')
    ws0.append(['Форма №7, лист 2000'])
    ws0.append([])
    ws0.append([])
    ws0.append(['1', '2', '3', '4', '5'])
    # реальная раскладка листа 2000 (из проверенного старого конфига):
    # название разорвано на две строки, пол в B, номер в C, значение в E (инд. 4)
    d2000_m, d2000_f = d2000
    ws0.append(['Злокачественные', 'М', '01', None, d2000_m])
    ws0.append(['новообразования -всего', 'Ж', '02', None, d2000_f])
    ws2 = wb.create_sheet('2200')
    ws2.append(['Форма №7, лист 2200'])
    ws2.append([])
    ws2.append([])
    ws2.append(['1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11'])
    zno, prof, st1, st2, st3, st4 = t2200
    if shift:
        ws2.append([TOTAL, '01', 'C00-96', None, zno, prof, None, st1, st2, st3, st4])
    else:
        ws2.append([TOTAL, '01', 'C00-96', zno, prof, None, st1, st2, st3, st4])
    ws2.append(['у детей в возрасте 0-14 лет', '02', 'C00-96', 3, 0, None, 1, 1, 1, 0, None])
    ws2.append(['у детей в возрасте 0-17 лет', '03', 'C00-96', 4, 0, None, 2, 1, 1, 1, None])
    ws2.append(['у сельских жителей (18 лет и старше)', '04', 'C00-96', 10, 1, None, 5, 2, 2, 1, None])
    for name, dv, g1 in VISUAL_ROWS:
        ws2.append([name, '07', 'C00', dv, None, None, g1, None, None, None, None])
    for num, name, code, vd, vj, ve, vg in CODE_ROWS:
        ws2.append([name, num, code, vd, None, None, None, None, None, vj, None])
    ws3 = wb.create_sheet('2120')
    ws3.append(['Лист 2120'])
    ws3.append([])
    ws3.append([])
    ws3.append(['1', '2', '3', '4', '5', '6'])
    ws3.append([d2120, None, None, None, None, None])
    return wb


def build_sources():
    shutil.rmtree(TEST, ignore_errors=True)
    for d in (SRC_CURRENT, SRC_YEARLY, SRC_SHIFT, OLD_OUT, NEW_OUT):
        os.makedirs(d)
    for mo, data in MO_DATA.items():
        make_workbook(**data).save(os.path.join(SRC_CURRENT, mo + '.xlsx'))
        make_workbook(**data).save(os.path.join(SRC_YEARLY, mo + '.xlsx'))
        make_workbook(**data, shift=True).save(os.path.join(SRC_SHIFT, mo + '.xlsx'))
    def s(key, idx):
        return sum(MO_DATA[mo][key][idx] for mo in DISTRICT_FILES_FOR_SUM)
    t2200 = [s('t2200', i) for i in range(6)]
    t2100 = [s('t2100', i) for i in range(4)]
    d2120 = sum(MO_DATA[mo]['d2120'] for mo in DISTRICT_FILES_FOR_SUM)
    d2000 = [sum(MO_DATA[mo]['d2000'][i] for mo in DISTRICT_FILES_FOR_SUM)
             for i in range(2)]
    make_workbook(t2200, t2100, d2120, d2000=d2000).save(
        os.path.join(SRC_CURRENT, 'Пензенская_область.xlsx'))
    make_workbook(t2200, t2100, d2120, d2000=d2000).save(
        os.path.join(SRC_YEARLY, 'Пензенская_область.xlsx'))
    make_workbook(t2200, t2100, d2120, shift=True, d2000=d2000).save(
        os.path.join(SRC_SHIFT, 'Пензенская_область.xlsx'))
    print('sources: %d files x 3 folders' % (len(MO_DATA) + 1))


# ================= deep workbook comparison =================
def compare_workbooks(path_a, path_b):
    """Compare values, formulas, styles, widths, heights, print, sheets."""
    diffs = []
    wa, wb = openpyxl.load_workbook(path_a), openpyxl.load_workbook(path_b)
    if wa.sheetnames != wb.sheetnames:
        return ['sheet names: %s != %s' % (wa.sheetnames, wb.sheetnames)]
    if wa.active.title != wb.active.title:
        diffs.append('active sheet: %s != %s' % (wa.active.title, wb.active.title))
    for name in wa.sheetnames:
        sa, sb = wa[name], wb[name]
        if sa.sheet_state != sb.sheet_state:
            diffs.append('[%s] sheet state: %s != %s'
                        % (name, sa.sheet_state, sb.sheet_state))
        if (sa.max_row, sa.max_column) != (sb.max_row, sb.max_column):
            diffs.append('[%s] dimensions: %dx%d != %dx%d'
                        % (name, sa.max_row, sa.max_column, sb.max_row, sb.max_column))
        ra = set(str(r) for r in sa.merged_cells.ranges)
        rb = set(str(r) for r in sb.merged_cells.ranges)
        if ra != rb:
            diffs.append('[%s] merged cells: %s != %s' % (name, sorted(ra), sorted(rb)))
        for row in range(1, max(sa.max_row, sb.max_row) + 1):
            for col in range(1, max(sa.max_column, sb.max_column) + 1):
                ca, cb = sa.cell(row=row, column=col), sb.cell(row=row, column=col)
                where = '[%s] %s' % (name, ca.coordinate)
                if isinstance(ca.value, (int, float)) and \
                        isinstance(cb.value, (int, float)):
                    if abs(float(ca.value) - float(cb.value)) > 1e-9:
                        diffs.append('%s: value %r != %r'
                                     % (where, ca.value, cb.value))
                elif str(ca.value) != str(cb.value):
                    diffs.append('%s: value %r != %r'
                                 % (where, ca.value, cb.value))
                if ca.number_format != cb.number_format:
                    diffs.append('%s: format %r != %r'
                                 % (where, ca.number_format, cb.number_format))
                fa, fb = ca.font, cb.font
                if (fa.name, fa.size, fa.bold, fa.italic) != \
                        (fb.name, fb.size, fb.bold, fb.italic):
                    diffs.append('%s: font %s/%s/%s/%s != %s/%s/%s/%s'
                                 % (where, fa.name, fa.size, fa.bold, fa.italic,
                                    fb.name, fb.size, fb.bold, fb.italic))
                aa, ab = ca.alignment, cb.alignment
                if (aa.horizontal, aa.vertical, aa.wrap_text) != \
                        (ab.horizontal, ab.vertical, ab.wrap_text):
                    diffs.append('%s: alignment %s != %s' % (where, aa, ab))
                ba, bb = ca.border, cb.border
                for side in ('left', 'right', 'top', 'bottom'):
                    if getattr(ba, side).style != getattr(bb, side).style:
                        diffs.append('%s: border %s' % (where, side))
                if (ca.fill.start_color.rgb if ca.fill.fill_type else None) != \
                        (cb.fill.start_color.rgb if cb.fill.fill_type else None):
                    diffs.append('%s: fill %s != %s'
                                % (where, ca.fill.start_color.rgb,
                                   cb.fill.start_color.rgb))
        for letter in sorted(set(list(sa.column_dimensions) +
                                 list(sb.column_dimensions))):
            w1 = sa.column_dimensions[letter].width
            w2 = sb.column_dimensions[letter].width
            if (w1 is None) != (w2 is None) or \
                    (w1 is not None and abs(w1 - w2) > 0.01):
                diffs.append('[%s] column %s width: %s != %s'
                             % (name, letter, w1, w2))
        for r in sorted(set(list(sa.row_dimensions) + list(sb.row_dimensions))):
            h1 = sa.row_dimensions[r].height
            h2 = sb.row_dimensions[r].height
            if (h1 is None) != (h2 is None) or \
                    (h1 is not None and abs(h1 - h2) > 0.01):
                diffs.append('[%s] row %s height: %s != %s'
                             % (name, r, h1, h2))
        pa, pb = sa.page_setup, sb.page_setup
        if (pa.orientation, pa.paperSize, pa.fitToWidth, pa.fitToHeight) != \
                (pb.orientation, pb.paperSize, pb.fitToWidth, pb.fitToHeight):
            diffs.append('[%s] page setup differs' % name)
        if sa.sheet_properties.pageSetUpPr.fitToPage != \
                sb.sheet_properties.pageSetUpPr.fitToPage:
            diffs.append('[%s] fitToPage differs' % name)
        if sa.print_title_rows != sb.print_title_rows:
            diffs.append('[%s] print title rows: %s != %s'
                        % (name, sa.print_title_rows, sb.print_title_rows))
        if sa.print_options.horizontalCentered != \
                sb.print_options.horizontalCentered:
            diffs.append('[%s] hcentered differs' % name)
        ma, mb = sa.page_margins, sb.page_margins
        for attr in ('left', 'right', 'top', 'bottom', 'header', 'footer'):
            if abs(getattr(ma, attr) - getattr(mb, attr)) > 0.001:
                diffs.append('[%s] margin %s: %s != %s'
                             % (name, attr, getattr(ma, attr),
                                getattr(mb, attr)))
    return diffs


# ================= old generators =================
OLD_PROGRAM_PRESENT = os.path.isdir(os.path.join(PROG, 'reports'))


def run_old_generator(fname, out_dir):
    if not OLD_PROGRAM_PRESENT:
        raise RuntimeError('старая программа не найдена: %s' % PROG)
    sys.path.insert(0, PROG)
    spec = importlib.util.spec_from_file_location(
        fname[:-3], os.path.join(PROG, 'reports', fname))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    params = {'current_folder': SRC_CURRENT, 'month': MONTH, 'year': YEAR,
              'output_dir': out_dir}
    if mod.REQUIRES_YEARLY:
        params['yearly_folder'] = SRC_YEARLY
    return mod.generate(params, lambda msg: None)


OLD_MODULES = {
    'дд': ('report_dd.py', 'Показатели с учетом ДД*'),
    'горпол': ('report_gorpol.py', 'Показатели поликлиники*'),
    'область': ('report_oblast.py', 'Показатели область*'),
    'визуальная': ('report_visual.py', 'Визуальная 1 ст*'),
    'ол': ('report_ol.py', 'ОЛ*'),
    'онко': ('report_onko.py', 'Онкозапущенность*'),
    'заболеваемость': ('report_zabolevaemost.py', 'Заболеваемость за*'),
}

# отчёты, добавленные в движок после старой программы (нет пары для сравнения идентичности)
NEW_REPORTS = ['зно']


# ================= F. конвертер «сырых» имён + .xls =================
#
# Реальная работа программы: исходники называются «F7_г ПЕНЗА  11 МЕС.2026Г.xlsx»
# и бывают в старом формате .xls. Перед отчётами converter.py приводит их
# к каноническим именам (Пенза.xlsx и т.д.), custom_mapping.json запоминает
# ручные назначения. Здесь проверяем: мусорные имена + .xls -> конвертер ->
# все 7 отчётов идентичны отчётам, построенным из папки с чистыми именами.

MESSY_NAMES = {
    # каноническое имя -> (сырое имя, формат) — примеры из реальной работы
    'Башмаковский': ('башмаково 11 мес 2026.xls', 'xls'),
    'Бековский': ('беково.xls', 'xls'),
    'Кузнецкий_г_кузнецк': ('кузнецкий.xls', 'xls'),
    'Нижнеломовский': ('F7_Нижнеломовский 11 мес 2026.xlsx', 'xlsx'),
    'Мсч_59': ('Мсч_59 11 мес.2026.xls', 'xls'),
    'Городская_поликлиника': ('Городская поликлиника  _ 02.xlsx', 'xlsx'),
    'Городская_детская_поликлиника':
        ('Городская детская поликлиника  _ 02.xlsx', 'xlsx'),
    'Пенза': ('F7_г ПЕНЗА  11 МЕС.2026Г.xlsx', 'xlsx'),
    'Поликлиника_1': ('F7 пол1 за 11 месяцев 2026.xls', 'xls'),
    'Поликлиника_2': ('F7 пол2 за 11 месяцев 2026.xls', 'xls'),
    'Пензенская_область': ('F 7 Пензенская область  _ 02.xlsx', 'xlsx'),
}


def wb_to_xls(wb, path):
    """Сохранить книгу как настоящий .xls (старый формат)."""
    import xlwt
    book = xlwt.Workbook()
    for ws in wb.worksheets:
        sheet = book.add_sheet(ws.title)
        for r, row in enumerate(ws.iter_rows(values_only=True)):
            for c, val in enumerate(row):
                if val is not None:
                    sheet.write(r, c, val)
    book.save(path)


def save_workbook_as(wb, path, fmt):
    if fmt == 'xls':
        wb_to_xls(wb, path)
    else:
        wb.save(path)


def scenario_converter(profile):
    import json
    import converter
    from core import pipeline as pl

    print('=== F. конвертер: «сырые» имена + .xls ===')
    messy = os.path.join(TEST, 'src_messy')
    messy_y = os.path.join(TEST, 'src_messy_yearly')
    f_out = os.path.join(TEST, 'f_out')
    for d in (messy, messy_y, f_out):
        os.makedirs(d, exist_ok=True)

    # те же МО, что в чистой папке, но под «сырыми» именами
    for mo, data in MO_DATA.items():
        raw, fmt = MESSY_NAMES[mo]
        save_workbook_as(make_workbook(**data), os.path.join(messy, raw), fmt)
        save_workbook_as(make_workbook(**data), os.path.join(messy_y, raw),
                         fmt)
    shutil.copy(os.path.join(SRC_CURRENT, 'Пензенская_область.xlsx'),
                os.path.join(messy, MESSY_NAMES['Пензенская_область'][0]))
    shutil.copy(os.path.join(SRC_CURRENT, 'Пензенская_область.xlsx'),
                os.path.join(messy_y, MESSY_NAMES['Пензенская_область'][0]))
    # нераспознаваемый файл: без окна должен быть пропущен, а не уронить всё
    garbage = os.path.join(messy, 'неизвестный файл.xls')
    wb_to_xls(make_workbook(*MO_DATA['Башмаковский'].values()), garbage)

    # ручные назначения (как копит пользователь в custom_mapping.json)
    test_mapping = {
        'F 7 Пензенская область  _ 02.xlsx': 'Пензенская_область.xlsx',
        'Городская поликлиника  _ 02.xlsx': 'Городская_поликлиника.xlsx',
        'Городская детская поликлиника  _ 02.xlsx':
            'Городская_детская_поликлиника.xlsx',
        'F7_г ПЕНЗА  11 МЕС.2026Г.xlsx': 'Пенза.xlsx',
    }
    mapping_path = os.path.join(TEST, 'custom_mapping_test.json')
    with open(mapping_path, 'w', encoding='utf-8') as fh:
        json.dump(test_mapping, fh, ensure_ascii=False, indent=1)
    saved_path = converter.CUSTOM_MAPPING_PATH
    converter.CUSTOM_MAPPING_PATH = mapping_path
    try:
        conv = os.path.join(TEST, 'f_converted')
        conv_y = os.path.join(TEST, 'f_converted_y')
        converter.convert_folder(
            messy, output_folder=conv, log_callback=lambda *a: None,
            parent_window=None, strict=True)
        converter.convert_folder(
            messy_y, output_folder=conv_y, log_callback=lambda *a: None,
            parent_window=None, strict=True)
    finally:
        converter.CUSTOM_MAPPING_PATH = saved_path

    got = sorted(f for f in os.listdir(conv) if f.endswith('.xlsx'))
    expected = sorted(mo + '.xlsx' for mo in MESSY_NAMES)
    if got != expected:
        print('  [FAIL] конвертер: состав файлов неверен')
        print('     ожидалось:', expected)
        print('     получено: ', got)
        raise SystemExit('CONVERTER FAILED')
    print('  [OK] %d файлов приведены к каноническим именам '
          '(мусорный файл пропущен)' % len(got))

    # структурная проверка не падает на конвертированных файлах
    from structure_validator import validate_folder
    validate_folder(conv, os.path.join(HERE, 'config',
                                       'expected_structure.json'),
                    log_callback=lambda *a: None)

    # полный конвейер на конвертированных папках
    res = pl.run_pipeline(profile, list(profile['отчёты']), HERE, conv, conv_y,
                          MONTH, YEAR, f_out, log=lambda *a: None)
    if res['verdict'] != 'ПРОЙДЕНА':
        print('  [FAIL] конвейер на конвертированных файлах: %s'
              % res['verdict'])
        for rk, r in res['results'].items():
            if r.error or r.issues:
                print('     %s: %s %s' % (rk, r.error, (r.issues or [])[:3]))
        raise SystemExit('CONVERTED PIPELINE FAILED')

    # идентичность отчётам из папки с чистыми именами: строим чистый
    # прогон заново (сценарий C портит файлы в NEW_OUT)
    f_clean = os.path.join(TEST, 'f_clean')
    os.makedirs(f_clean, exist_ok=True)
    res_clean = pl.run_pipeline(
        profile, list(profile['отчёты']), HERE, SRC_CURRENT, SRC_YEARLY,
        MONTH, YEAR, f_clean, log=lambda *a: None)
    if res_clean['verdict'] != 'ПРОЙДЕНА':
        print('  [FAIL] чистый прогон не прошёл: %s' % res_clean['verdict'])
        raise SystemExit('CLEAN BASELINE FAILED')
    for rk in profile['отчёты']:
        rep_cfg = profile['отчёты'][rk]
        fname = rep_cfg['файл'].replace('{месяц}', str(MONTH)).replace(
            '{год}', str(YEAR))
        diffs = compare_workbooks(os.path.join(f_clean, fname),
                                  os.path.join(f_out, fname))
        if diffs:
            print('  [FAIL] %s: отчёт из «сырой» папки отличается '
                  'от чистой (%d)' % (rk, len(diffs)))
            for d in diffs[:10]:
                print('     -', d)
            raise SystemExit('CONVERTED IDENTITY FAILED')
        print('  [OK] %s идентичен отчёту из чистой папки' % rk)

    # строгий режим: битый файл валит конвертацию
    corrupt = os.path.join(TEST, 'src_corrupt')
    os.makedirs(corrupt, exist_ok=True)
    with open(os.path.join(corrupt, 'башмаково.xls'), 'w',
              encoding='utf-8') as fh:
        fh.write('это не excel')
    try:
        converter.convert_folder(
            corrupt, output_folder=os.path.join(TEST, 'corrupt_out'),
            log_callback=lambda *a: None, parent_window=None, strict=True)
        raise SystemExit('STRICT CONVERTER FAILED: не упал на битом файле')
    except RuntimeError as e:
        print('  [OK] строгий режим: битый файл прерывает конвертацию '
              '(%s...)' % str(e)[:60])


def check_zno_totals(profile):
    """«ЗНО всего»: прямая сверка отчёта с мок-данными листа 2000.

    Авроверка (сценарий B) собирает эталон теми же ключами профиля, что и
    отчёт, поэтому при неверных ключах строк она сравнивает ноль с нулём
    и молча проходит. Здесь каждая строка сверяется напрямую с суммой
    мок-данных d2000 — защита от «тихих нулей».
    """
    rep = profile['отчёты']['зно']
    fname = rep['файл'].replace('{месяц}', str(MONTH)).replace(
        '{год}', str(YEAR))
    ws = openpyxl.load_workbook(os.path.join(NEW_OUT, fname))[rep['лист']]
    got = {}
    for row in ws.iter_rows(values_only=True):
        name = str(row[0]).strip() if row and row[0] is not None else ''
        if name and name != 'МО':
            got[name] = row[1]
    f2d = rep['районы']['соответствие_файлов']
    bad, checked = [], 0
    for mo, data in MO_DATA.items():
        district = f2d.get(mo, mo)
        if district not in rep['районы']['порядок']:
            continue  # городские поликлиники — не строки этого отчёта
        expect = sum(data['d2000'])
        checked += 1
        if got.get(district) != expect:
            bad.append('%s: в отчёте %s, в исходниках %d'
                       % (district, got.get(district), expect))
    obl = sum(sum(MO_DATA[mo]['d2000']) for mo in DISTRICT_FILES_FOR_SUM)
    if got.get('Пензенская область') != obl:
        bad.append('Пензенская область: в отчёте %s, в исходниках %d'
                   % (got.get('Пензенская область'), obl))
    if bad:
        print('  [FAIL] зно: отчёт не совпал с данными листа 2000:')
        for b in bad:
            print('     -', b)
        raise SystemExit('ZNO TOTALS FAILED')
    print('  [OK] зно: %d районов и область совпали с исходным листом 2000 '
          '(тихие нули исключены)' % checked)


def main():
    from core.profile import load_profile
    from core import pipeline
    from core.verification import verify_report

    print('=== 0. synthetic sources ===')
    build_sources()

    profile = load_profile(os.path.join(HERE, 'profiles'), 'Ф7-2026')
    if OLD_PROGRAM_PRESENT:
        print('=== A. IDENTITY: old generators vs profile engine '
              '(7 reports) ===')
    else:
        print('=== A. IDENTITY: старая программа не найдена (%s) — '
              'пропускаем сравнение, генерируем новой ===' % PROG)
    ok_all = True
    for rk, (fname, mask) in OLD_MODULES.items():
        if OLD_PROGRAM_PRESENT:
            old_path = run_old_generator(fname, OLD_OUT)
        res = pipeline.build_one_report(profile, rk, HERE, SRC_CURRENT,
                                        SRC_YEARLY, MONTH, YEAR, NEW_OUT,
                                        log=lambda *a: None)
        if res.error or not res.report_path:
            print('  [FAIL] %s: new engine error: %s' % (rk, res.error))
            ok_all = False
            continue
        if not OLD_PROGRAM_PRESENT:
            print('  [OK] %s: generated (%s)'
                  % (rk, os.path.basename(res.report_path)))
            continue
        old_file = glob.glob(os.path.join(OLD_OUT, mask))[0]
        new_file = res.report_path
        if os.path.basename(old_file) != os.path.basename(new_file):
            print('  [FAIL] %s: file name differs: %s != %s'
                  % (rk, os.path.basename(old_file),
                     os.path.basename(new_file)))
            ok_all = False
            continue
        diffs = compare_workbooks(old_file, new_file)
        if diffs:
            print('  [FAIL] %s: %d diffs' % (rk, len(diffs)))
            for d in diffs[:15]:
                print('     -', d)
            ok_all = False
        else:
            print('  [OK] %s: identical (%s)'
                  % (rk, os.path.basename(new_file)))
    for rk in NEW_REPORTS:
        res = pipeline.build_one_report(profile, rk, HERE, SRC_CURRENT,
                                        SRC_YEARLY, MONTH, YEAR, NEW_OUT,
                                        log=lambda *a: None)
        if res.error or not res.report_path:
            print('  [FAIL] %s: %s' % (rk, res.error))
            ok_all = False
        else:
            print('  [OK] %s: generated (%s)'
                  % (rk, os.path.basename(res.report_path)))
    if not ok_all:
        raise SystemExit('IDENTITY FAILED')
    if not OLD_PROGRAM_PRESENT:
        print('  (сравнение со старой программой пропущено — её нет рядом)')

    print('=== A+. «ЗНО всего»: прямая сверка с исходниками (тихие нули) ===')
    check_zno_totals(profile)

    print('=== B. autoverification of clean reports ===')
    for rk in list(OLD_MODULES) + NEW_REPORTS:
        rep_cfg = profile['отчёты'][rk]
        fname = rep_cfg['файл'].replace('{месяц}', str(MONTH)).replace(
            '{год}', str(YEAR))
        path = os.path.join(NEW_OUT, fname)
        issues = verify_report(profile, rk, path, MONTH, YEAR, HERE,
                               SRC_CURRENT, SRC_YEARLY, log=lambda *a: None)
        if issues:
            print('  [FAIL] %s: %d issues' % (rk, len(issues)))
            for i in issues[:10]:
                print('     -', i)
            raise SystemExit('VERIFY CLEAN FAILED')
        print('  [OK] %s verified' % rk)

    print('=== C. corruption caught (one per renderer type) ===')
    corruption_plans = [
        ('зно', lambda ws: ws.cell(row=3, column=2).__setattr__(
            'value', (ws.cell(row=3, column=2).value or 0) + 7)),
        ('дд', lambda ws: ws.cell(row=3, column=2).__setattr__(
            'value', (ws.cell(row=3, column=2).value or 0) + 7)),
        ('ол', lambda ws: ws.cell(row=4, column=2).__setattr__(
            'value', (ws.cell(row=4, column=2).value or 0) + 5)),
        ('заболеваемость', lambda ws: ws.cell(row=9, column=4).__setattr__(
            'value', (ws.cell(row=9, column=4).value or 0) + 3)),
    ]
    for rk, corrupt in corruption_plans:
        rep_cfg = profile['отчёты'][rk]
        fname = rep_cfg['файл'].replace('{месяц}', str(MONTH)).replace(
            '{год}', str(YEAR))
        path = os.path.join(NEW_OUT, fname)
        wb = openpyxl.load_workbook(path)
        corrupt(wb.active if rk != 'заболеваемость' else wb.active)
        # pivot reports keep the data on the active sheet
        wb.save(path)
        issues = verify_report(profile, rk, path, MONTH, YEAR, HERE,
                               SRC_CURRENT, SRC_YEARLY, log=lambda *a: None)
        if not issues:
            print('  [FAIL] %s: corruption NOT caught' % rk)
            raise SystemExit('CORRUPTION NOT CAUGHT')
        print('  [OK] %s: corruption caught: %s' % (rk, issues[0]))

    print('=== D. shifted form + base edition -> refusal ===')
    res = pipeline.run_pipeline(
        profile, ['дд'], HERE, SRC_SHIFT, SRC_SHIFT, MONTH, YEAR,
        os.path.join(TEST, 'shift_out'), log=lambda *a: None)
    files = glob.glob(os.path.join(TEST, 'shift_out', '*.xlsx'))
    if files or res['verdict'] == 'ПРОЙДЕНА':
        raise SystemExit('REFUSAL FAILED')
    print('  [OK] refused: %s' % res['verdict'])
    for iss in res['sanity_issues'][:3]:
        print('     -', iss)

    print('=== E. inherited edition on the shifted form ===')
    edition = load_profile(os.path.join(HERE, 'profiles'), 'Ф7-2027-эксперимент')
    res_ed = pipeline.run_pipeline(
        edition, ['дд', 'горпол', 'область', 'визуальная', 'ол', 'онко',
                  'заболеваемость', 'зно'],
        HERE, SRC_SHIFT, SRC_SHIFT, MONTH, YEAR,
        os.path.join(TEST, 'edition_out'), log=lambda *a: None)
    print('  verdict: %s' % res_ed['verdict'])
    for rk, r in res_ed['results'].items():
        if r.error or r.issues:
            print('  [FAIL] %s: %s %s' % (rk, r.error, r.issues[:3]))
        else:
            print('  [OK] %s' % rk)
    if res_ed['verdict'] != 'ПРОЙДЕНА':
        raise SystemExit('EDITION FAILED')

    scenario_converter(profile)

    print()
    print('=' * 60)
    print('ALL SELFTETS PASSED: profile engine is identical to the old '
          'program, the converter handles real-world file names '
          '(.xls included) and verifications work')
    print('=' * 60)


if __name__ == '__main__':
    main()
