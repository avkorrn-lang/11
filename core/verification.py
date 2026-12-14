# -*- coding: utf-8 -*-
"""Verification of reports against the reference computed FROM THE SAME PROFILE.

The reference is not written by separate code -- it is built by the same
collectors using the same masks and formulas. Change the edition and the
reference rebuilds itself automatically.

Per report type:
  table  -- title, header, rows, values (tol 0.001), formulas verbatim
            plus percent recompute from report cells
  pivot  -- title, locations, subheaders, value matrix, formulas,
            technical sheet "Data"
  template -- fact/IV per MO, static rows, SUM formulas for the region
            row, plan values against Shablon.xlsx
"""

import os
import re

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .builder import collect_table_rows, collect_pivot, collect_zab, load_mkb
from .formulas import evaluate_formula, FormulaError
from .reporter_table import _subst

TOL_COUNTS = 0.001
TOL_PCT = 0.06


# ============ recompute an Excel formula from report cells ============

def excel_formula_to_profile(formula):
    """"=IF(B3=0,0,C3/B3*100)" -> "если B3 = 0 то 0 иначе C3/B3*100".

    Supports IF(cond,0,expr) and IFERROR(expr,0) -- all report formulas.
    """
    src = formula[1:] if formula.startswith('=') else formula
    if src.startswith('IF(') and src.endswith(')'):
        inner = src[3:-1]
        cond, rest = inner.split(',', 1)
        _zero, expr = rest.split(',', 1)
        return 'если ' + cond + ' то 0 иначе ' + expr
    if src.startswith('IFERROR(') and src.endswith(')'):
        inner = src[8:-1]
        expr, _zero = inner.rsplit(',', 1)
        return expr
    raise FormulaError('Неподдерживаемая формула: ' + formula)


_CELL_RE = re.compile(r'\b([A-Z]{1,2})(\d+)\b')


def evaluate_excel_formula(formula, ws, row):
    """Evaluate a report Excel formula using the report's own cell values."""
    profile_src = excel_formula_to_profile(formula)
    cells = {}
    for m in _CELL_RE.finditer(profile_src):
        cells[m.group(0)] = ws.cell(
            row=int(m.group(2)),
            column=column_index_from_string(m.group(1))).value
    if any(not isinstance(v, (int, float)) for v in cells.values()):
        return None
    return evaluate_formula(profile_src, cells)


# ============ table ============

def verify_table_report(profile, report_key, report_path, ref_rows,
                        month, year, log=print):
    """Verify a flat-table report. Returns a list of discrepancies."""
    rep = profile['отчёты'][report_key]
    columns = rep['колонки']
    issues = []

    wb = load_workbook(report_path)
    ws = wb.active

    title = rep.get('заголовок')
    header_row, data_start = (2, 3) if title else (1, 2)

    if title:
        expected = _subst(title, month, year)
        actual = ws.cell(row=1, column=1).value
        if actual != expected:
            issues.append('Заголовок отчёта не совпадает: "%s" ожидалось "%s"'
                          % (actual, expected))

    for col_idx, col in enumerate(columns, 1):
        actual = ws.cell(row=header_row, column=col_idx).value
        expected = _subst(col['имя'], month, year)
        if actual != expected:
            issues.append('Шапка колонки %d: "%s" ожидалось "%s"'
                          % (col_idx, actual, expected))

    # data rows of the report
    report_rows = []
    r = data_start
    while ws.cell(row=r, column=1).value is not None:
        report_rows.append(r)
        r += 1

    if len(report_rows) != len(ref_rows):
        issues.append('Строк в отчёте %d, по эталону %d'
                      % (len(report_rows), len(ref_rows)))
    for i, r in enumerate(report_rows):
        if i >= len(ref_rows):
            break
        ref = ref_rows[i]
        district = str(ws.cell(row=r, column=1).value).strip()
        if district != ref['район']:
            issues.append('Строка %d: район "%s", по эталону "%s"'
                          % (r, district, ref['район']))
        # plain values
        for col_idx, col in enumerate(columns, 1):
            field = col.get('поле')
            if not field or field == 'район':
                continue
            cell_val = ws.cell(row=r, column=col_idx).value
            if not isinstance(cell_val, (int, float)):
                issues.append('%s, "%s": не число (%r)'
                              % (district, col['имя'], cell_val))
                continue
            if abs(float(cell_val) - float(ref[field])) > TOL_COUNTS:
                issues.append('%s, "%s": в отчёте %g, эталон %g'
                              % (district, col['имя'], float(cell_val),
                                 float(ref[field])))
        # formulas: verbatim + recompute against the profile reference
        for col_idx, col in enumerate(columns, 1):
            if 'формула' not in col:
                continue
            cell_val = ws.cell(row=r, column=col_idx).value
            expected_formula = _subst(col['формула'], month, year).replace(
                '{строка}', str(r))
            if str(cell_val) != expected_formula:
                issues.append('%s, "%s": формула в отчёте "%s" не совпадает '
                              'с ожидаемой "%s"'
                              % (district, col['имя'], cell_val,
                                 expected_formula))
                continue
            recomputed = evaluate_excel_formula(expected_formula, ws, r)
            if recomputed is None:
                continue
            ref_name = col.get('расчёт')
            if ref_name and ref_name in ref:
                ref_val = float(ref[ref_name])
                if abs(recomputed - ref_val) > TOL_PCT:
                    issues.append('%s, "%s": пересчёт из отчёта %g против '
                                  'эталона %g'
                                  % (district, col['имя'], recomputed, ref_val))
    return issues


# ============ pivot ============

def verify_pivot_report(profile, report_key, report_path, ref_data,
                        month, year, log=print):
    """Verify a pivot report (OL / onko zapushchennost) against the reference."""
    rep = profile['отчёты'][report_key]
    issues = []
    locs = ref_data['локализации']
    districts = ref_data['районы']
    values = ref_data['значения']

    wb = load_workbook(report_path)
    if 'Отчёт' not in wb.sheetnames:
        return ['Лист "Отчёт" не найден в ' + os.path.basename(report_path)]
    ws = wb['Отчёт']

    # title
    expected_title = _subst(rep['заголовок'], month, year)
    if ws.cell(row=1, column=1).value != expected_title:
        issues.append('Заголовок не совпадает: "%s" ожидалось "%s"'
                      % (ws.cell(row=1, column=1).value, expected_title))

    # locations in R2
    col_offset = 2
    for loc in locs:
        actual = ws.cell(row=2, column=col_offset).value
        if str(actual).strip() != loc:
            issues.append('R2 колонка %d: "%s" ожидалось "%s"'
                          % (col_offset, actual, loc))
        col_offset += 3

    # subheaders in R3
    sub_headers = [_subst(s, month, year) for s in rep['подзаголовки']]
    col_offset = 2
    for loc in locs:
        for i, sub in enumerate(sub_headers):
            actual = ws.cell(row=3, column=col_offset + i).value
            if actual != sub:
                issues.append('R3 колонка %d: "%s" ожидалось "%s"'
                              % (col_offset + i, actual, sub))
        col_offset += 3

    # data
    for idx, district in enumerate(districts):
        r = 4 + idx
        actual_district = str(ws.cell(row=r, column=1).value).strip()
        if actual_district != district:
            issues.append('Строка %d: "%s" ожидалось "%s"'
                          % (r, actual_district, district))
        col_offset = 2
        for loc in locs:
            m1_ref, m2_ref, pct_ref = values[district][loc]
            m1 = ws.cell(row=r, column=col_offset).value
            m2 = ws.cell(row=r, column=col_offset + 1).value
            f = ws.cell(row=r, column=col_offset + 2).value
            c1 = get_column_letter(col_offset)
            c2 = get_column_letter(col_offset + 1)
            expected_formula = '=IFERROR(%s%d/%s%d*100,0)' % (c2, r, c1, r)
            if not isinstance(m1, (int, float)) or \
                    abs(float(m1) - m1_ref) > TOL_COUNTS:
                issues.append('%s, %s: мера1 в отчёте %r, эталон %g'
                              % (district, loc, m1, m1_ref))
            if not isinstance(m2, (int, float)) or \
                    abs(float(m2) - m2_ref) > TOL_COUNTS:
                issues.append('%s, %s: мера2 в отчёте %r, эталон %g'
                              % (district, loc, m2, m2_ref))
            if str(f) != expected_formula:
                issues.append('%s, %s: формула "%s" ожидалась "%s"'
                              % (district, loc, f, expected_formula))
            else:
                recomputed = evaluate_excel_formula(expected_formula, ws, r)
                if recomputed is not None and abs(recomputed - pct_ref) > TOL_PCT:
                    issues.append('%s, %s: пересчёт процента %g против '
                                  'эталона %g'
                                  % (district, loc, recomputed, pct_ref))
            col_offset += 3

    # technical sheet "Данные"
    if 'Данные' in wb.sheetnames:
        ws_d = wb['Данные']
        suffixes = rep['лист_данных']['суффиксы']
        headers = ['Район']
        for s in suffixes:
            headers.extend('%s_%s' % (loc, s) for loc in locs)
        for c, h in enumerate(headers, 1):
            if ws_d.cell(row=1, column=c).value != h:
                issues.append('Лист "Данные", шапка колонка %d: "%s" '
                              'ожидалось "%s"'
                              % (c, ws_d.cell(row=1, column=c).value, h))
        for idx, district in enumerate(districts):
            r = idx + 2
            for j, loc in enumerate(locs):
                m1_ref, m2_ref, pct_ref = values[district][loc]
                for k, ref in enumerate((m1_ref, m2_ref, pct_ref)):
                    v = ws_d.cell(row=r, column=2 + k * len(locs) + j).value
                    if not isinstance(v, (int, float)) or \
                            abs(float(v) - ref) > TOL_COUNTS:
                        issues.append('Лист "Данные", %s/%s[%d]: %r != %g'
                                      % (district, loc, k, v, ref))
    else:
        issues.append('Технический лист "Данные" не найден')
    return issues


# ============ template (zabolevaemost) ============

def _zab_layout(rep):
    """[(location name, start column, n columns)] from the profile."""
    layout = []
    col = 2
    for loc_name in rep['порядок_локализаций']:
        n = rep['локализации'][loc_name]['колонок']
        layout.append((loc_name, col, n))
        col += n
    return layout


def _zab_rows_meta(rep):
    """[(row number, display name, kind)] as drawn on the sheet."""
    rows_meta = []
    r = 9
    for s in rep['строки']:
        rows_meta.append((r, s['имя'], 'mo'))
        r += 1
    rows_meta.append((r, rep.get('строка_области_имя', 'ОБЛАСТЬ'), 'oblast'))
    r += 1
    rows_meta.append((r, rep.get('строка_втом_имя', 'в том числе'), 'header'))
    r += 1
    for name in rep.get('порядок_статических', []):
        rows_meta.append((r, name, 'static'))
        r += 1
    return rows_meta


def verify_zab_report(profile, report_key, report_path, ref_form_data,
                      month, year, base_dir, log=print):
    """Verify "Zabolevaemost" against the reference (fact/IV, sums, plans)."""
    from .reporter_zab import load_plans
    rep = profile['отчёты'][report_key]
    issues = []

    layout = _zab_layout(rep)
    rows_meta = _zab_rows_meta(rep)
    first_mo, last_mo = 9, 9 + len(rep['строки']) - 1

    template_path = os.path.join(base_dir,
                                 rep['план'].get('файл', 'Шаблон.xlsx'))
    monthly_plans, yearly_plans = load_plans(
        template_path,
        dict(rep, **{'_колонки_планов': {loc: sc for loc, sc, _n in layout}}),
        month, log=lambda *a: None)
    plan_map = rep['план'].get('соответствие_МО', {})
    static = rep.get('статические_строки', {})
    file_map = {s['имя']: rep['соответствие_файлов'].get(s['файл'], s['имя'])
                for s in rep['строки']}

    wb = load_workbook(report_path)
    ws = wb.active

    def check_num(r, c, ref, what):
        v = ws.cell(row=r, column=c).value
        if not isinstance(v, (int, float)) or \
                abs(float(v) - float(ref)) > TOL_COUNTS:
            issues.append('%s (строка %d, колонка %d): %r != %g'
                          % (what, r, c, v, float(ref)))

    def check_sum(r, start_col, off, what, label):
        letter = get_column_letter(start_col + off)
        exp = '=SUM(%s%d:%s%d)' % (letter, first_mo, letter, last_mo)
        got = ws.cell(row=r, column=start_col + off).value
        if got != exp:
            issues.append('%s/%s: SUM-формула области неверна ("%s")'
                          % (what, label, got))

    for r, display, kind in rows_meta:
        if kind == 'header':
            continue
        is_oblast = kind == 'oblast'
        if is_oblast:
            data_for_row = None
        elif kind == 'static':
            data_for_row = static.get(display, {})
        else:
            data_for_row = ref_form_data.get(file_map.get(display, display))

        template = file_map.get(display, display)
        plan_for_row = None
        if not is_oblast:
            plan_mo = plan_map.get(template) or plan_map.get(display)
            if plan_mo and plan_mo in monthly_plans:
                plan_for_row = monthly_plans[plan_mo]
        year_plans = yearly_plans.get(display, {})

        for loc_name, start_col, n_cols in layout:
            fact = iv = 0.0
            if data_for_row and loc_name in data_for_row:
                fact = data_for_row[loc_name].get('факт', 0) or 0
                iv = data_for_row[loc_name].get('IV', 0) or 0
            plan_year = year_plans.get(loc_name, 0)
            what = '%s / %s' % (display, loc_name)

            if is_oblast:
                check_sum(r, start_col, 0, what, 'план год')
                if n_cols == 6:
                    for off, label in ((1, 'план N мес'), (2, 'факт'),
                                       (4, 'IV')):
                        check_sum(r, start_col, off, what, label)
                else:
                    for off, label in ((1, 'факт'), (3, 'IV')):
                        check_sum(r, start_col, off, what, label)
            else:
                check_num(r, start_col, plan_year, what + '/план год')
                if n_cols == 6:
                    pm = 0
                    if plan_for_row and len(plan_for_row) >= month:
                        pm = plan_for_row[month - 1]
                    check_num(r, start_col + 1, pm if pm else 0,
                              what + '/план N мес')
                    check_num(r, start_col + 2, fact, what + '/факт')
                    check_num(r, start_col + 4, iv, what + '/IV')
                else:
                    check_num(r, start_col + 1, fact, what + '/факт')
                    check_num(r, start_col + 3, iv, what + '/IV')
    return issues


# ============ dispatcher ============

def verify_report(profile, report_key, report_path, month, year, base_dir,
                  current_folder, yearly_folder, log=print):
    """Verify one report against the reference computed from the profile."""
    rep = profile['отчёты'][report_key]
    rtype = rep.get('тип', 'таблица')
    try:
        if rtype == 'таблица':
            ref_rows, _sk = collect_table_rows(
                profile, report_key, current_folder, yearly_folder,
                log=lambda *a: None, quiet=True)
            return verify_table_report(profile, report_key, report_path,
                                       ref_rows, month, year, log=log)
        if rtype == 'свод':
            mkb = load_mkb(base_dir, profile.get('справочники', {}).get(
                'мкб', 'СправочникМКБ.xlsx'))
            ref = collect_pivot(profile, report_key, current_folder,
                                yearly_folder, mkb, log=lambda *a: None,
                                quiet=True)
            return verify_pivot_report(profile, report_key, report_path, ref,
                                       month, year, log=log)
        if rtype == 'шаблон':
            ref_data, _sk = collect_zab(profile, report_key, current_folder,
                                        log=lambda *a: None, quiet=True)
            return verify_zab_report(profile, report_key, report_path,
                                     ref_data, month, year, base_dir, log=log)
        return ['Неизвестный тип отчёта %r' % rtype]
    except Exception as e:
        return ['Не удалось построить эталон для сверки: %s' % e]
