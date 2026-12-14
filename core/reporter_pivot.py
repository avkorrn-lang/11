# -*- coding: utf-8 -*-
"""Рендер «свод»: отчёты-матрицы район x локализация (ОЛ, Онкозапущенность).

Два листа: «Данные» (технический, скрытый) и «Отчёт» (3 колонки на
локализацию: мера1, мера2, %). Оформление повторяет старые генераторы
в точности — это проверяется тестом идентичности.
"""

import os

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

from .reporter_table import _subst


def build_pivot_report(report_cfg, data, month, year, output_dir, log=print):
    """Собрать файл сводного отчёта.

    data — результат collect_pivot: {"районы", "локализации", "значения"}.
    Возвращает путь к файлу.
    """
    districts = data['районы']
    locs = data['локализации']
    values = data['значения']

    out_name = _subst(report_cfg['файл'], month, year)
    output_path = os.path.normpath(os.path.join(output_dir, out_name))
    os.makedirs(output_dir, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)

    # ================= лист «Данные» (технический, скрытый) =================
    ws_data = wb.create_sheet('Данные', 0)
    suffixes = report_cfg['лист_данных']['суффиксы']
    headers = ['Район']
    for s in suffixes:
        headers.extend(f'{loc}_{s}' for loc in locs)
    for r, district in enumerate(districts, 1):
        row_data = [district]
        for s_i, _s in enumerate(suffixes):
            row_data.extend(values[district][loc][s_i] for loc in locs)
        if r == 1:
            for c, h in enumerate(headers, 1):
                ws_data.cell(row=1, column=c, value=h)
        for c, val in enumerate(row_data, 1):
            ws_data.cell(row=r + 1, column=c, value=val)

    # ================= лист «Отчёт» =================
    ws = wb.create_sheet('Отчёт', 0)

    font_title = Font(name='Times New Roman', size=10, bold=True)
    font_loc_hdr = Font(name='Times New Roman', size=8, bold=True)
    font_sub_hdr = Font(name='Times New Roman', size=7, bold=True)
    font_normal = Font(name='Times New Roman', size=11)
    font_bold = Font(name='Times New Roman', size=11, bold=True)
    font_mo_name = Font(name='Times New Roman', size=9, bold=True)
    center_alignment = Alignment(horizontal='center', vertical='center',
                                 wrap_text=True)
    left_alignment = Alignment(horizontal='left', vertical='center')
    thin_border = Border(
        left=Side(style='medium', color='000000'),
        right=Side(style='medium', color='000000'),
        top=Side(style='medium', color='000000'),
        bottom=Side(style='medium', color='000000'))
    pct_fill = PatternFill(start_color='D7D7D7', end_color='D7D7D7',
                           fill_type='solid')

    # A1:A3 — заголовок (границы на все ячейки merged, иначе «парят»)
    ws.merge_cells('A1:A3')
    ws.cell(row=1, column=1, value=_subst(report_cfg['заголовок'], month, year))
    for r in range(1, 4):
        cc = ws.cell(row=r, column=1)
        cc.font = font_title
        cc.alignment = center_alignment
        cc.border = thin_border

    # R2 — локализации (merged по 3 колонки)
    col_offset = 2
    for loc in locs:
        start_col, end_col = col_offset, col_offset + 2
        ws.merge_cells(start_row=2, start_column=start_col,
                       end_row=2, end_column=end_col)
        for c in range(start_col, end_col + 1):
            cc = ws.cell(row=2, column=c)
            cc.font = font_loc_hdr
            cc.alignment = center_alignment
            cc.border = thin_border
        ws.cell(row=2, column=start_col, value=loc)
        col_offset += 3

    # R3 — подзаголовки
    sub_headers = [_subst(s, month, year) for s in report_cfg['подзаголовки']]
    col_offset = 2
    for loc in locs:
        for i, sub in enumerate(sub_headers):
            cell = ws.cell(row=3, column=col_offset + i, value=sub)
            cell.font = font_sub_hdr
            cell.alignment = center_alignment
            cell.border = thin_border
        ws.cell(row=3, column=col_offset + 2).fill = pct_fill  # «%» — заливка
        col_offset += 3

    # данные
    row_num = 4
    for district in districts:
        c = ws.cell(row=row_num, column=1, value=district)
        c.alignment = left_alignment
        c.font = font_mo_name
        c.border = thin_border

        col_offset = 2
        for loc in locs:
            m1, m2, _pct = values[district][loc]

            cell = ws.cell(row=row_num, column=col_offset, value=m1)
            cell.font = font_normal
            cell.alignment = center_alignment
            cell.border = thin_border
            cell.number_format = '# ##0'

            cell = ws.cell(row=row_num, column=col_offset + 1, value=m2)
            cell.font = font_bold
            cell.alignment = center_alignment
            cell.border = thin_border
            cell.number_format = '# ##0'

            col_1 = get_column_letter(col_offset)
            col_2 = get_column_letter(col_offset + 1)
            formula = f'=IFERROR({col_2}{row_num}/{col_1}{row_num}*100,0)'
            cell = ws.cell(row=row_num, column=col_offset + 2, value=formula)
            cell.font = font_normal
            cell.alignment = center_alignment
            cell.border = thin_border
            cell.fill = pct_fill
            cell.number_format = '# ##0.0'
            col_offset += 3
        row_num += 1

    # ширины: A=18; в группе: мера1=5.0, мера2=4.0, %=6.0
    ws.column_dimensions['A'].width = 18
    widths = report_cfg.get('ширины_группы', [5.0, 4.0, 6.0])
    for col_idx in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = \
            widths[(col_idx - 2) % 3]

    # высоты строк данных — компактные
    for r in range(4, row_num):
        ws.row_dimensions[r].height = 16.0

    # печать: скрыть «Данные», всё на одну страницу A4 landscape
    ws_data.sheet_state = 'hidden'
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
    ws.print_title_rows = '1:3'
    ws.sheet_view.tabSelected = True
    wb.active = wb.sheetnames.index('Отчёт')

    wb.save(output_path)
    log(f'Отчёт сохранён: {output_path}')
    return output_path
