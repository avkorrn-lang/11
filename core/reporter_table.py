# -*- coding: utf-8 -*-
"""Рендер «таблица»: плоские отчёты (ДД, Горпол, Область, Визуальная).

Оформление повторяет старые генераторы в точности (шрифты, границы,
форматы, ширины, печать) — это проверяется тестом идентичности. Всё
меняемое (колонки, заголовки, ширины, формулы) описано в профиле.
"""

import os

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


def _subst(text, month, year):
    """Подставить {месяц}, {год}, {год-1} в текст профиля."""
    return (str(text).replace('{год-1}', str(year - 1))
                     .replace('{год}', str(year))
                     .replace('{месяц}', str(month)))


def build_table_report(report_cfg, rows, month, year, output_dir, log=print):
    """Собрать файл табличного отчёта. Возвращает путь к файлу."""
    columns = report_cfg['колонки']
    n_cols = len(columns)
    style = report_cfg.get('стиль', {})
    font_name = style.get('шрифт', 'Times New Roman')
    size_hdr = style.get('размер_шапки', 10)
    size_data = style.get('размер_данных', 10)
    hdr_fill = style.get('заливка_шапки')
    pct_fill = style.get('заливка_процентов')

    out_name = _subst(report_cfg['файл'], month, year)
    output_path = os.path.normpath(os.path.join(output_dir, out_name))
    os.makedirs(output_dir, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = report_cfg.get('лист', 'Отчёт')

    title = report_cfg.get('заголовок')
    if title:
        header_row, data_start = 2, 3
    else:
        header_row, data_start = 1, 2

    # ---------- заголовок-строка (ДД) ----------
    if title:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        cell = ws.cell(row=1, column=1, value=_subst(title, month, year))
        cell.font = Font(name=font_name, size=style.get('размер_заголовка', 14),
                         bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # ---------- шапка колонок ----------
    thin = Side(style='thin')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col_idx, col in enumerate(columns, 1):
        cell = ws.cell(row=header_row, column=col_idx,
                       value=_subst(col['имя'], month, year))
        cell.font = Font(name=font_name, size=size_hdr, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center',
                                   wrap_text=True)
        cell.border = border_all
        if hdr_fill:
            cell.fill = PatternFill(start_color=hdr_fill, end_color=hdr_fill,
                                    fill_type='solid')

    # ---------- данные ----------
    for idx, row_data in enumerate(rows):
        row_num = data_start + idx
        for col_idx, col in enumerate(columns, 1):
            value = row_data.get(col['поле']) if col.get('поле') else None
            if col_idx > 1 and isinstance(value, (int, float)):
                value = float(value)
            cell = ws.cell(row=row_num, column=col_idx, value=value)
            cell.font = Font(name=font_name, size=size_data)
            align = col.get('выравнивание',
                            'left' if col.get('поле') == 'район' else 'center')
            wrap = style.get('перенос_данных', False) and align != 'left'
            cell.alignment = Alignment(horizontal=align, vertical='center',
                                       wrap_text=wrap)
            cell.border = border_all
            if col.get('формат'):
                cell.number_format = col['формат']
            if col.get('процент') and pct_fill:
                cell.fill = PatternFill(start_color=pct_fill, end_color=pct_fill,
                                        fill_type='solid')
        # Excel-формулы поверх значений (проценты — живые формулы)
        for col_idx, col in enumerate(columns, 1):
            if 'формула' in col:
                cell = ws.cell(row=row_num, column=col_idx)
                cell.value = _subst(col['формула'], month, year).replace(
                    '{строка}', str(row_num))
                cell.number_format = col.get('формат', '# ##0.0')

    # ---------- ширины ----------
    for i, width in enumerate(report_cfg.get('ширины', []), 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # ---------- печать ----------
    _apply_print_setup(ws, report_cfg.get('печать', {}))
    wb.save(output_path)
    log(f'Отчёт сохранён: {output_path}')
    return output_path


def _apply_print_setup(ws, print_cfg):
    """Настройка печати из профиля (всё на одну страницу)."""
    if not print_cfg:
        return
    ws.page_setup.orientation = (ws.ORIENTATION_LANDSCAPE
                                 if print_cfg.get('ориентация') == 'landscape'
                                 else ws.ORIENTATION_PORTRAIT)
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    margins = print_cfg.get('поля', {})
    m = ws.page_margins
    m.left = margins.get('слева', 0.2)
    m.right = margins.get('справа', 0.2)
    m.top = margins.get('сверху', 0.3)
    m.bottom = margins.get('снизу', 0.3)
    m.header = margins.get('колонтитул', 0.1)
    m.footer = margins.get('нижний_колонтитул', 0.1)
    ws.print_options.horizontalCentered = print_cfg.get('центрировать', True)
    ws.print_options.verticalCentered = False
    if print_cfg.get('повтор_шапки'):
        ws.print_title_rows = print_cfg['повтор_шапки']
