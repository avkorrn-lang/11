# -*- coding: utf-8 -*-
"""Рендер «шаблон»: Заболеваемость (заполнение структуры шаблона).

Структура (заголовки, МО, строка области, «в том числе», примечания),
цвета и формулы повторяют старый генератор в точности. Планы читаются
из Шаблон.xlsx (листы «Планмесоб» и «Лист1») как источник данных.
"""

import os

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

from .reporter_table import _subst
from .numbers import parse_number

# цвета — ТОЧНО КАК В ШАБЛОНЕ
FILL_YELLOW = PatternFill(start_color='FFFFFF99', end_color='FFFFFF99',
                          fill_type='solid')
FILL_BLUE = PatternFill(start_color='FFCCFFFF', end_color='FFCCFFFF',
                        fill_type='solid')
FILL_PINK = PatternFill(start_color='FFFF99CC', end_color='FFFF99CC',
                        fill_type='solid')

SIDE_MED = Side(style='medium', color='000000')

FONT_TITLE = Font(name='Times New Roman', size=10, bold=True)
FONT_LOC_HDR = Font(name='Times New Roman', size=9, bold=True)
FONT_SUB_HDR = Font(name='Times New Roman', size=8, bold=True)
FONT_COL_HDR = Font(name='Times New Roman', size=7, bold=True)
FONT_FACT_HDR = Font(name='Times New Roman', size=12, bold=True)
FONT_DATA = Font(name='Times New Roman', size=11)
FONT_MO_NAME = Font(name='Times New Roman', size=9, bold=True)
FONT_NOTE = Font(name='Times New Roman', size=8, italic=True)

ALIGN_CENTER_WRAP = Alignment(horizontal='center', vertical='center',
                              wrap_text=True)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center')
ALIGN_RIGHT = Alignment(horizontal='right', vertical='center')


def _border():
    return Border(left=SIDE_MED, right=SIDE_MED, top=SIDE_MED, bottom=SIDE_MED)


def _style(cell, font=None, fill=None, border=None, align=None, num_fmt=None):
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    if num_fmt:
        cell.number_format = num_fmt


def _style_range(ws, r1, c1, r2, c2, **kw):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            _style(ws.cell(r, c), **kw)


# ---------------- чтение планов из Шаблон.xlsx ----------------

def load_plans(template_path, report_cfg, month, log=print):
    """Планы из Шаблон.xlsx: месячные (Планмесоб) и годовые (Лист1)."""
    plan_cfg = report_cfg['план']
    monthly, yearly = {}, {}
    if not os.path.exists(template_path):
        log('Файл Шаблон.xlsx не найден — плановые значения не будут подставлены.')
        return monthly, yearly
    try:
        wb = load_workbook(template_path, data_only=True)
    except Exception as e:
        log(f'Не удалось открыть Шаблон.xlsx: {e}')
        return monthly, yearly

    # месячные планы (Планмесоб): накопительные, только для «ЗНО всего»
    if plan_cfg['лист_месяцы'] in wb.sheetnames:
        ws = wb[plan_cfg['лист_месяцы']]
        for r in range(plan_cfg.get('строки_с', 3), ws.max_row + 1):
            mo = ws.cell(row=r, column=plan_cfg.get('колонка_названия', 1)).value
            if not mo:
                continue
            vals = [parse_number(ws.cell(row=r, column=c).value, 0)
                    for c in range(plan_cfg.get('месяцы_с', 3),
                                   plan_cfg.get('месяцы_с', 3) +
                                   plan_cfg.get('месяцев', 12))]
            if len(vals) >= 12:
                monthly[str(mo).strip()] = vals

    # годовые планы по локализациям (Лист1): ручные значения шаблона
    if plan_cfg['лист_годы'] in wb.sheetnames:
        ws = wb[plan_cfg['лист_годы']]
        loc_cols = report_cfg['_колонки_планов']   # {локализация: колонка}
        for r in range(plan_cfg.get('строки_годы_с', 9),
                       plan_cfg.get('строки_годы_по', 43) + 1):
            mo = ws.cell(row=r, column=1).value
            if not mo:
                continue
            yearly[str(mo).strip()] = {
                loc: parse_number(ws.cell(row=r, column=c).value, 0)
                for loc, c in loc_cols.items()}
    wb.close()
    log(f'Загружены планы: месячные для {len(monthly)} МО, '
        f'годовые для {len(yearly)} строк.')
    return monthly, yearly


# ---------------- структура шаблона ----------------

def _build_structure(ws, report_cfg, month, year, base_dir, log):
    """Заголовки + шапка таблицы + названия строк — без данных."""
    locs = report_cfg['_layout']           # [(имя, старт_кол, число_колонок)]
    last_col = locs[-1][1] + locs[-1][2] - 1
    ws.row_dimensions[2].height = 18.0
    ws.row_dimensions[3].height = 4.0
    ws.row_dimensions[4].height = 4.0
    ws.row_dimensions[5].height = 18.0
    ws.row_dimensions[6].height = 18.0
    ws.row_dimensions[7].height = 18.0
    ws.row_dimensions[8].height = 26.0

    # R2 — главный заголовок
    _style_range(ws, 2, 1, 2, last_col, font=FONT_TITLE, align=ALIGN_CENTER_WRAP,
                 border=_border())
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.cell(2, 1, _subst(report_cfg['заголовок'], month, year))

    # A5:A8 — «Наименование МО»
    _style_range(ws, 5, 1, 8, 1, font=FONT_LOC_HDR, border=_border(),
                 align=ALIGN_CENTER_WRAP)
    ws.merge_cells('A5:A8')
    ws.cell(5, 1, 'Наименование МО')

    for loc_name, start_col, n_cols in locs:
        end_col = start_col + n_cols - 1
        # R5 — название локализации (merged)
        _style_range(ws, 5, start_col, 5, end_col, font=FONT_LOC_HDR,
                     border=_border(), align=ALIGN_CENTER_WRAP)
        ws.merge_cells(start_row=5, start_column=start_col, end_row=5,
                       end_column=end_col)
        ws.cell(5, start_col, loc_name + (' ' if loc_name == 'ЗНО всего' else ''))

        # R6 — «План» + «Факт» (merged)
        if n_cols == 6:
            _style(ws.cell(6, start_col, 'План'), font=FONT_SUB_HDR,
                   border=_border(), align=ALIGN_CENTER_WRAP, fill=FILL_YELLOW)
            _style(ws.cell(6, start_col + 1, 'План'), font=FONT_SUB_HDR,
                   border=_border(), align=ALIGN_CENTER_WRAP, fill=FILL_YELLOW)
            _style_range(ws, 6, start_col + 2, 6, end_col, font=FONT_FACT_HDR,
                         border=_border(), align=ALIGN_CENTER_WRAP)
            ws.merge_cells(start_row=6, start_column=start_col + 2,
                           end_row=6, end_column=end_col)
            ws.cell(6, start_col + 2, 'Факт')
            sub = [
                (f'{year} г.', FILL_YELLOW),
                (f'{month} мес. {year}г.', FILL_YELLOW),
                (f'{month} мес. {year}г.', None),
                ('% выпол.\nплана', FILL_PINK),
                ('Выявлено\nв IV ст', FILL_BLUE),
                ('% запущ.\nслучаев', FILL_PINK),
            ]
        else:
            _style(ws.cell(6, start_col, 'План'), font=FONT_SUB_HDR,
                   border=_border(), align=ALIGN_CENTER_WRAP, fill=FILL_YELLOW)
            _style_range(ws, 6, start_col + 1, 6, end_col, font=FONT_FACT_HDR,
                         border=_border(), align=ALIGN_CENTER_WRAP)
            ws.merge_cells(start_row=6, start_column=start_col + 1,
                           end_row=6, end_column=end_col)
            ws.cell(6, start_col + 1, 'Факт')
            sub = [
                (f'{year} г.', FILL_YELLOW),
                (f'{month} мес. {year}г.', None),
                ('% выпол.\nплана', FILL_PINK),
                ('Выявлено\nв IV ст', FILL_BLUE),
                ('% запущ.\nслучаев', FILL_PINK),
            ]
        # R7-8 — подзаголовки (merged по вертикали)
        for i, (hdr, fill) in enumerate(sub):
            col = start_col + i
            _style_range(ws, 7, col, 8, col, font=FONT_COL_HDR, border=_border(),
                         align=ALIGN_CENTER_WRAP, fill=fill)
            ws.merge_cells(start_row=7, start_column=col, end_row=8,
                           end_column=col)
            ws.cell(7, col, hdr)

    # строки МО (9-38), ОБЛАСТЬ (39), «в том числе» (40), статичные (41+)
    rows_meta = report_cfg['_строки_листа']   # [(row, имя, тип)]
    for r, name, kind in rows_meta:
        ws.row_dimensions[r].height = 16.0
        c = ws.cell(r, 1, name)
        if kind == 'заголовок_группы':          # «в том числе»
            _style(c, font=FONT_MO_NAME, align=ALIGN_RIGHT)
        else:
            _style(c, font=FONT_MO_NAME, border=_border(), align=ALIGN_LEFT)

    # примечания
    notes = report_cfg.get('примечания', [])
    if notes:
        r = rows_meta[-1][0] + 2
        for i, note in enumerate(notes):
            ws.merge_cells(start_row=r + i, start_column=3, end_row=r + i,
                           end_column=last_col)
            c = ws.cell(r + i, 3, note.replace('N', str(month)))
            _style(c, font=FONT_NOTE,
                   align=Alignment(horizontal='left', vertical='center',
                                   wrap_text=True))

    # ширины
    ws.column_dimensions['A'].width = 18.0
    for loc_name, start_col, n_cols in locs:
        widths = [5.0, 5.0, 5.0, 6.0, 4.0, 6.0] if n_cols == 6 \
            else [5.0, 5.0, 6.0, 4.0, 6.0]
        for i, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + i)].width = w


# ---------------- данные и формулы ----------------

def _fill_data(ws, report_cfg, form_data, monthly_plans, yearly_plans,
               month, year, log):
    locs = report_cfg['_layout']
    plan_map = report_cfg['план'].get('соответствие_МО', {})
    static = report_cfg.get('статические_строки', {})
    first_mo_row = report_cfg['_строки_листа'][0][0]
    last_mo_row = report_cfg['_строки_листа'][0][0] + \
        len(report_cfg['строки']) - 1

    for r, display, kind in report_cfg['_строки_листа']:
        if kind == 'заголовок_группы':
            continue
        is_oblast = kind == 'область'
        # данные строки
        if is_oblast:
            data_for_row = None
        elif kind == 'статическая':
            data_for_row = static.get(display, {})
        else:
            template = report_cfg['_файл_в_шаблон'].get(display, display)
            data_for_row = form_data.get(template)

        # план на N мес (только «ЗНО всего»)
        plan_for_row = None
        if not is_oblast:
            template = report_cfg['_файл_в_шаблон'].get(display, display)
            plan_mo = plan_map.get(template) or plan_map.get(display)
            if plan_mo and plan_mo in monthly_plans:
                plan_for_row = monthly_plans[plan_mo]
        year_plans = yearly_plans.get(display, {})

        for loc_name, start_col, n_cols in locs:
            fact = iv = 0.0
            if data_for_row and loc_name in data_for_row:
                fact = data_for_row[loc_name].get('факт', 0) or 0
                iv = data_for_row[loc_name].get('IV', 0) or 0
            plan_year = year_plans.get(loc_name, 0)

            def put(col, value, fill=None, num_fmt='0'):
                c = ws.cell(r, col, value)
                _style(c, font=FONT_DATA, border=_border(), align=ALIGN_CENTER,
                       fill=fill, num_fmt=num_fmt)

            def put_sum(col, fill=None):
                letter = get_column_letter(col)
                c = ws.cell(r, col, f'=SUM({letter}{first_mo_row}:{letter}{last_mo_row})')
                _style(c, font=FONT_DATA, border=_border(), align=ALIGN_CENTER,
                       fill=fill, num_fmt='0')

            # колонка «план на год»
            if is_oblast:
                put_sum(start_col, FILL_YELLOW)
            else:
                put(start_col, plan_year, FILL_YELLOW)

            if n_cols == 6:
                # ЗНО всего: C=план N мес, D=факт, E=%вып, F=IV, G=%зап
                if is_oblast:
                    put_sum(start_col + 1, FILL_YELLOW)
                    put_sum(start_col + 2)
                else:
                    pm = 0
                    if plan_for_row and len(plan_for_row) >= month:
                        pm = plan_for_row[month - 1]
                    put(start_col + 1, pm if pm else 0, FILL_YELLOW)
                    put(start_col + 2, fact)
                c1 = get_column_letter(start_col + 1)
                d = get_column_letter(start_col + 2)
                put(start_col + 3, f'=IFERROR({d}{r}*100/{c1}{r},0)', FILL_PINK, '0.0')
                if is_oblast:
                    put_sum(start_col + 4, FILL_BLUE)
                else:
                    put(start_col + 4, iv, FILL_BLUE)
                f = get_column_letter(start_col + 4)
                put(start_col + 5, f'=IFERROR({f}{r}*100/{d}{r},0)', FILL_PINK, '0.0')
            else:
                # 5-колоночные: план, факт, %вып, IV, %зап
                if is_oblast:
                    put_sum(start_col + 1)
                else:
                    put(start_col + 1, fact)
                c2 = get_column_letter(start_col + 1)
                c1 = get_column_letter(start_col)
                put(start_col + 2, f'=IFERROR({c2}{r}*100/{c1}{r},0)', FILL_PINK, '0.0')
                if is_oblast:
                    put_sum(start_col + 3, FILL_BLUE)
                else:
                    put(start_col + 3, iv, FILL_BLUE)
                c4 = get_column_letter(start_col + 3)
                put(start_col + 4, f'=IFERROR({c4}{r}*100/{c2}{r},0)', FILL_PINK, '0.0')


# ---------------- генерация ----------------

def build_zab_report(report_cfg, form_data, month, year, output_dir,
                     base_dir, log=print):
    """Собрать отчёт «Заболеваемость». Возвращает путь к файлу."""
    # ---- подготовить вычисляемую разметку из профиля ----
    layout = []
    col = 2
    for loc_name in report_cfg['порядок_локализаций']:
        spec = report_cfg['локализации'][loc_name]
        n = spec['колонок']
        layout.append((loc_name, col, n))
        col += n
    report_cfg['_layout'] = layout
    report_cfg['_колонки_планов'] = {loc: sc for loc, sc, _ in layout}
    report_cfg['_файл_в_шаблон'] = {
        s['имя']: report_cfg['соответствие_файлов'].get(s['файл'], s['имя'])
        for s in report_cfg['строки']}

    rows_meta = []
    r = 9
    for s in report_cfg['строки']:
        rows_meta.append((r, s['имя'], 'мо'))
        r += 1
    rows_meta.append((r, report_cfg.get('строка_области_имя', 'ОБЛАСТЬ'), 'область'))
    r += 1
    rows_meta.append((r, report_cfg.get('строка_втом_имя', 'в том числе'),
                      'заголовок_группы'))
    r += 1
    for name in report_cfg.get('порядок_статических', []):
        rows_meta.append((r, name, 'статическая'))
        r += 1
    report_cfg['_строки_листа'] = rows_meta

    # ---- планы ----
    template_path = os.path.join(base_dir, report_cfg['план'].get(
        'файл', 'Шаблон.xlsx'))
    monthly_plans, yearly_plans = load_plans(template_path, report_cfg, month,
                                             log=log)

    # ---- файл ----
    out_name = _subst(report_cfg['файл'], month, year)
    output_path = os.path.normpath(os.path.join(output_dir, out_name))
    os.makedirs(output_dir, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = report_cfg.get('лист', 'Лист1')

    _build_structure(ws, report_cfg, month, year, base_dir, log)
    _fill_data(ws, report_cfg, form_data, monthly_plans, yearly_plans,
               month, year, log)

    # печать
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.1
    ws.page_margins.right = 0.1
    ws.page_margins.top = 0.2
    ws.page_margins.bottom = 0.2
    ws.page_margins.header = 0.05
    ws.page_margins.footer = 0.05
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    ws.print_title_rows = '1:8'

    wb.save(output_path)
    log(f'Отчёт сохранён: {output_path}')
    return output_path
