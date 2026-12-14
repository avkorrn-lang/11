# -*- coding: utf-8 -*-
"""Сбор данных по профилю: файлы -> районы -> показатели.

Заменяет собой И генератор, И эталон verify: обе стороны читают одни и
те же маски и считают одни и те же формулы из профиля. Поэтому при
смене редакции эталон перестраивается автоматически.

Три коллектора:
  collect_table_rows  — построчные отчёты (ДД, Горпол, Область, Визуальная)
  collect_pivot       — сводные (ОЛ, Онкозапущенность)
  collect_zab         — заболеваемость (факт/IV по локализациям из кодов)
"""

import os

import pandas as pd

from .numbers import parse_number
from .source_reader import SourceFile, SourceError
from .formulas import evaluate_formula, formula_variables, FormulaError


class FormMismatch(Exception):
    """Исходные файлы не соответствуют редакции (маски не сработали)."""


# ==================== общие ====================

def district_of_file(filename, mapping):
    """Имя файла -> район (до расширения, потом словарь соответствия)."""
    raw = os.path.splitext(os.path.basename(filename))[0]
    return mapping.get(raw, raw)


def load_mkb(base_dir, filename):
    """Справочник МКБ: код -> локализация. Первый файл — эталон порядка."""
    path = os.path.join(base_dir, filename)
    df = pd.read_excel(path, sheet_name=0, header=0)
    mkb = {}
    for _, row in df.iterrows():
        code = row['Код_МКБ']
        loc = row['Локализация']
        if pd.notna(code) and pd.notna(loc):
            key = str(code).strip()
            if key not in mkb:
                mkb[key] = str(loc).strip()
    return mkb


def _compute_indicator(name, indicators, cache, work):
    """Рекурсивное вычисление расчёта с мемоизацией и контролем циклов."""
    if name in cache:
        return cache[name]
    if name in work['_вычисляется']:
        raise FormulaError(f'Циклическая зависимость показателя "{name}"')
    work['_вычисляется'].add(name)
    spec = indicators.get(name)
    if spec is None:
        # переменная — обычное поле строки (уже прочитано по маскам)
        val = work.get(name, 0.0)
    elif 'формула' not in spec:
        val = work.get(spec.get('источник', name), 0.0)
    else:
        needed = formula_variables(spec['формула'])
        try:
            ctx = {k: _compute_indicator(k, indicators, cache, work) for k in needed}
            val = evaluate_formula(spec['формула'], ctx)
        except FormulaError:
            raise
        if 'округление' in spec:
            val = float(round(val, int(spec['округление'])))
    work['_вычисляется'].discard(name)
    cache[name] = val
    return val


def apply_formulas(rows, расчёты):
    """Применить расчёты профиля к каждой строке (мемоизация на строку)."""
    for row in rows:
        work = dict(row)
        work['_вычисляется'] = set()
        cache = {}
        for name, spec in расчёты.items():
            row[name] = _compute_indicator(name, расчёты, cache, work)
        row.pop('_вычисляется', None)
    return rows


def _read_file_fields(sf, profile, fields, overrides=None, log=None):
    """Прочитать поля одного файла по маскам. Возвращает (dict|None, err).

    overrides: {имя_источника: политика} — переопределение поведения при
    отсутствии строки/листа для конкретного отчёта (ноль/пропустить_файл).
    """
    overrides = overrides or {}
    sources = profile['исходники']
    raw = {}
    for field_name, ref in fields.items():
        if isinstance(ref, str):
            # простая ссылка "источник.колонка"
            src_name, _, col_name = ref.partition('.')
            src = sources[src_name]
            col_cfg = src['колонки'][col_name]
            policy = overrides.get(src_name, src.get('при_отсутствии', 'пропустить_файл'))
            try:
                raw[field_name] = sf.read_indicator(
                    src, {'колонка': col_cfg}, f'{field_name}')
            except SourceError as e:
                if policy == 'ноль':
                    raw[field_name] = 0.0
                else:
                    return None, str(e)
        elif isinstance(ref, dict) and ref.get('агрегат') == 'сумма':
            # сумма по списку строк (например, визуальные локализации)
            src = sources[ref['из']]
            col_idx = ref['колонка']
            try:
                named = sf.read_named_rows(src)
            except SourceError as e:
                return None, str(e)
            raw[field_name] = float(sum(named[n][col_idx]
                                        for n in src.get('названия', [])
                                        if n in named))
        else:
            raise FormMismatch(f'поле "{field_name}": непонятная ссылка {ref!r}')
    return raw, None


def _list_source_files(folder):
    if not folder or not os.path.isdir(folder):
        return []
    return [f for f in os.listdir(folder)
            if f.lower().endswith(('.xlsx', '.xls')) and not f.startswith('~$')]


# ==================== таблицы (ДД, Горпол, Область, Визуальная) ====================

def collect_table_rows(profile, report_key, current_folder, yearly_folder=None,
                       log=print, quiet=False):
    """Собрать строки табличного отчёта по профилю.

    Возвращает (rows, skipped). rows: список dict {"район": имя, ...поля,
    ...расчёты} в порядке районов редакции.
    Поднимает FormMismatch, если ни один файл не прочитан.
    """
    rep = profile['отчёты'][report_key]
    order = rep['районы']['порядок']
    mapping = rep['районы'].get('соответствие_файлов', {})
    fields = rep.get('поля', {})
    yearly_fields = rep.get('годовые_поля', {})
    dup_policy = rep.get('дубликаты', 'отдельные_строки')
    computed = rep.get('вычисляемые_строки', [])
    zero_rows = rep.get('нулевые_строки', False)
    расчёты = rep.get('расчёты', {})

    def collect(folder, only_fields):
        rows, skipped = [], []
        for fname in _list_source_files(folder):
            district = district_of_file(fname, mapping)
            if district not in order:
                skipped.append((fname, f'"{district}" не входит в порядок районов'))
                continue
            raw, err = _read_file_fields(SourceFile(os.path.join(folder, fname)),
                                          profile, only_fields,
                                         overrides=rep.get('политика_отсутствия'))
            if raw is None:
                skipped.append((fname, f'не читается по маскам редакции: {err}'))
                continue
            raw['район'] = district
            rows.append(raw)
            if not quiet:
                log(f'  {fname} -> {district}')
        return rows, skipped

    # ---- текущие файлы ----
    rows, skipped = collect(current_folder, fields)
    if not rows:
        raise FormMismatch(
            'Не удалось собрать данные ни из одного файла — форма не '
            'соответствует редакции?')

    # ---- дубликаты районов ----
    if dup_policy == 'суммировать':
        merged = {}
        for r in rows:
            d = r['район']
            if d in merged:
                for k, v in r.items():
                    if k != 'район':
                        merged[d][k] = merged[d].get(k, 0.0) + v
            else:
                merged[d] = dict(r)
        rows = list(merged.values())
    elif dup_policy == 'отдельные_строки_с_источником':
        seen, out = set(), []
        for r in rows:
            d = r['район']
            if d in seen:
                r = dict(r)
                r['район'] = f'{d} (из файла)'   # пометка; имя файла подставит рендер
                r['_дубликат_источника'] = d
                out.append(r)
            else:
                seen.add(d)
                out.append(r)
        rows = out

    # ---- годовые поля ----
    if yearly_fields:
        yrows, _ = collect(yearly_folder or current_folder, yearly_fields)
        ymap = {}
        for r in yrows:
            d = r['район']
            if d in ymap:
                for k, v in r.items():
                    if k != 'район':
                        ymap[d][k] = ymap[d].get(k, 0.0) + v
            else:
                ymap[d] = dict(r)
        present = {r['район'] for r in rows}
        for r in rows:
            for f in yearly_fields:
                r[f] = ymap.get(r['район'], {}).get(f, 0.0)
        # районы из годовых, которых нет в текущих, не добавляются (как в старой программе)

    # ---- вычисляемые строки (замена данных) ----
    all_field_names = list(fields) + list(yearly_fields)
    for spec in computed:
        target = spec['имя']
        if spec.get('тип') == 'сумма_остальных':
            base = {k: 0.0 for k in all_field_names}
            for r in rows:
                if r['район'] == target:
                    continue
                for k in all_field_names:
                    base[k] += r.get(k, 0.0)
        elif spec.get('тип') == 'сумма_районов':
            src_names = spec.get('из', [])
            base = {k: 0.0 for k in all_field_names}
            for r in rows:
                if r['район'] in src_names:
                    for k in all_field_names:
                        base[k] += r.get(k, 0.0)
        else:
            raise FormMismatch(f'вычисляемая строка "{target}": неизвестный тип {spec.get("тип")!r}')
        rows = [r for r in rows if r['район'] != target] + \
               [dict(base, район=target)]

    # ---- нулевые строки для отсутствующих районов ----
    if zero_rows:
        present = {r['район'] for r in rows}
        for d in order:
            if d not in present:
                rows.append(dict({'район': d},
                                **{k: 0.0 for k in all_field_names}))

    # ---- расчёты ----
    apply_formulas(rows, расчёты)

    # ---- сортировка по порядку районов ----
    order_index = {d: i for i, d in enumerate(order)}
    def sort_key(r):
        base = r.get('_дубликат_источника', r['район'])
        if r.get('_дубликат_источника'):
            return len(order) + 1      # дубликаты — в конец (как в старой программе)
        return order_index.get(base, len(order))
    rows.sort(key=sort_key)
    return rows, skipped


# ==================== сводные (ОЛ, Онкозапущенность) ====================

def collect_pivot(profile, report_key, current_folder, yearly_folder, mkb,
                  log=print, quiet=False):
    """Собрать матрицу район x локализация.

    Возвращает dict:
      {"районы": [...], "локализации": [...],
       "значения": {район: {локализация: [м1, м2, процент]}},
       "итог": {район: [м1, м2]} or None}    # спец-колонка «ЗНО всего» (Онко)
    """
    rep = profile['отчёты'][report_key]
    order = rep['районы']['порядок']
    mapping = rep['районы'].get('соответствие_файлов', {})
    locations = rep['локализации']
    read_cfg = rep['чтение']          # маска кодов + меры + папки
    dedup_codes = set(rep.get('дедуп_кодов', []))
    src = profile['исходники'][read_cfg['маска_кодов']]
    exclude_prefixes = read_cfg.get('исключить_префиксы', [])
    exclude_row_num = read_cfg.get('исключить_номер_строки')

    # какая мера из какой папки: {'м1': {'папка': 'годовая', 'колонка': 'выявлено'}, ...}
    measure_defs = read_cfg['меры']
    by_folder = {'текущая': current_folder, 'годовая': yearly_folder}

    # acc[район][локализация][имя_меры] = сумма
    acc = {}
    zno_special = {}
    skipped = []

    for folder_key in ('текущая', 'годовая'):
        folder = by_folder.get(folder_key)
        if not folder or not os.path.isdir(folder):
            continue
        folder_measures = {k: m for k, m in measure_defs.items()
                           if m['папка'] == folder_key}
        if not folder_measures:
            continue
        for fname in _list_source_files(folder):
            district = district_of_file(fname, mapping)
            if district not in order:
                skipped.append((fname, f'"{district}" не входит в порядок районов'))
                continue
            sf = SourceFile(os.path.join(folder, fname))
            # спец-колонка итогов (Онко «ЗНО всего»): последний файл побеждает
            spec = rep.get('спец_колонка')
            if spec and spec.get('папка', 'текущая') == folder_key:
                s = profile['исходники'][spec['маска']]
                try:
                    vals = {}
                    for col_name, col_cfg in s['колонки'].items():
                        vals[col_name] = sf.read_indicator(s, {'колонка': col_cfg}, col_name)
                    zno_special[district] = vals
                except SourceError as e:
                    skipped.append((fname, f'не читается по маскам редакции: {e}'))
                    continue
            try:
                code_rows = sf.read_code_rows(src)
            except SourceError as e:
                skipped.append((fname, f'не читается по маскам редакции: {e}'))
                continue

            # фильтрация строк (как в старой программе)
            if dedup_codes:
                first_seen = set()
                filtered = []
                for row in code_rows:
                    code = row['код']
                    if code in dedup_codes:
                        if code in first_seen:
                            continue          # повторный C00-96 — выбрасываем
                        first_seen.add(code)
                    filtered.append(row)
                code_rows = filtered
            if exclude_prefixes:
                code_rows = _filter_by_prefixes(sf, src, code_rows, exclude_prefixes)
            if exclude_row_num:
                code_rows = [r for r in code_rows if r.get('номер') != exclude_row_num]

            # накопление мер
            for row in code_rows:
                loc = mkb.get(row['код'])
                if loc is None:
                    continue
                cell = acc.setdefault(district, {}).setdefault(loc, {})
                for m_key, m in folder_measures.items():
                    cell[m_key] = cell.get(m_key, 0.0) + row.get(m['колонка'], 0.0)
            if not quiet:
                log(f'  {fname} -> {district}: {len(code_rows)} строк кодов')

    # ---- формирование матрицы ----
    if not acc and not zno_special:
        raise FormMismatch('Не удалось собрать данные ни из одного файла — '
                           'форма не соответствует редакции?')

    # локализации: порядок из профиля; для Онко — только присутствующие в данных
    existing = set()
    for d in acc.values():
        existing.update(d.keys())
    if rep.get('только_присутствующие_локализации'):
        locs = [l for l in locations if l in existing]
    else:
        locs = list(locations)

    special_first = rep.get('спец_колонка') is not None
    values = {}
    for d in order:
        row_vals = {}
        dacc = acc.get(d, {})
        if special_first:
            sp = zno_special.get(d, {})
            row_vals[rep['спец_колонка']['имя']] = [
                sp.get(rep['спец_колонка']['м1'], 0.0),
                sp.get(rep['спец_колонка']['м2'], 0.0)]
        for l in locs:
            if special_first and l == rep['спец_колонка']['имя']:
                continue
            m1 = dacc.get(l, {}).get('м1', 0.0)
            m2 = dacc.get(l, {}).get('м2', 0.0)
            row_vals[l] = [m1, m2]
        values[d] = row_vals

    # порядок колонок: спец-колонка первой (Онко)
    if special_first:
        locs_final = [rep['спец_колонка']['имя']] + locs
    else:
        locs_final = locs

    # проценты (для листа «Данные»)
    for d in values:
        for l, pair in values[d].items():
            pct = round(pair[1] / pair[0] * 100, 1) if pair[0] != 0 else 0
            pair.append(pct)

    return {'районы': list(order), 'локализации': locs_final, 'значения': values}


def _filter_by_prefixes(sf, src, code_rows, prefixes):
    """Исключить строки, у которых колонка названий начинается с префиксов.

    Названия берутся из колонки 0 листа (как в старой программе).
    """
    name_col = 0
    df = sf.sheet(src['лист'])
    # соответствие код -> список названий: перебираем лист один раз
    cc = src['колонки']['код']
    code_col = cc.get('колонка') if isinstance(cc, dict) else cc
    allowed = {}
    for i in range(len(df)):
        code = df.iat[i, code_col] if code_col < df.shape[1] else None
        if code is None:
            continue
        code = str(code).strip()
        if not code or code.lower() == 'nan':
            continue
        name = df.iat[i, name_col] if name_col < df.shape[1] else ''
        name = '' if name is None else str(name).strip()
        allowed.setdefault(code, []).append(name)
    out = []
    for row in code_rows:
        names = allowed.get(row['код'], [''])
        if any(n.startswith(p) for n in names for p in prefixes):
            continue
        out.append(row)
    return out


# ==================== заболеваемость ====================

def collect_zab(profile, report_key, current_folder, log=print, quiet=False):
    """Собрать факт/IV по МО и локализациям (Заболеваемость).

    Возвращает (form_data, skipped):
      form_data: {template_name: {локализация: {'факт': x, 'IV': y}}}
    Дубликаты МО: последний файл побеждает (как в старой программе).
    """
    rep = profile['отчёты'][report_key]
    file_map = rep['соответствие_файлов']
    loc_specs = rep['локализации']
    total_src = profile['исходники'][rep['маска_итога']]
    code_src = profile['исходники'][rep['маска_кодов']]

    form_data, skipped = {}, []
    for fname in _list_source_files(current_folder):
        raw = os.path.splitext(fname)[0]
        template = file_map.get(raw)
        if not template:
            skipped.append((fname, 'нет соответствия в шаблоне (пропущен)'))
            continue
        if template == rep.get('строка_области_имя', 'ОБЛАСТЬ'):
            skipped.append((fname, 'файл области пропущен — строка области '
                                    'будет вычислена как сумма МО'))
            continue
        sf = SourceFile(os.path.join(current_folder, fname))
        try:
            data = {}
            # ЗНО всего — по строке итогов
            vals = {}
            for col_name, col_cfg in total_src['колонки'].items():
                vals[col_name] = sf.read_indicator(total_src, {'колонка': col_cfg}, col_name)
            first_loc = rep['порядок_локализаций'][0]
            data[first_loc] = {'факт': vals['факт'], 'IV': vals['IV']}
            # остальные локализации — суммы по кодам
            code_rows = sf.read_code_rows(code_src)
            colmap = rep.get('колонки_данных', {})
            fkey = colmap.get('факт', 'факт')
            ikey = colmap.get('IV', 'IV')
            for loc_name, spec in loc_specs.items():
                if spec.get('коды') is None:
                    continue
                fact = iv = 0.0
                for row in code_rows:
                    if row['код'] in spec['коды']:
                        fact += row.get(fkey, 0.0)
                        iv += row.get(ikey, 0.0)
                data[loc_name] = {'факт': fact, 'IV': iv}
        except SourceError as e:
            skipped.append((fname, f'не читается по маскам редакции: {e}'))
            continue
        has_data = any(v['факт'] > 0 or v['IV'] > 0
                       for v in data.values())
        if not has_data:
            skipped.append((fname, 'все данные нулевые (пропущен)'))
            continue
        form_data[template] = data
        if not quiet:
            log(f'  {fname} -> {template}')
    if not form_data:
        raise FormMismatch('Нет данных для заполнения (ни один файл не подошёл).')
    return form_data, skipped


# ==================== инварианты ====================

def check_sanity_rules(profile, rows, log=print):
    """Инварианты данных из профиля. Ловят несоответствие формы редакции
    ДО генерации (например, сдвинутую графу)."""
    issues = []
    for check in profile.get('проверки', []):
        if check.get('тип') == 'правило':
            for row in rows:
                ctx = {k: v for k, v in row.items()
                       if k not in ('район', '_дубликат_источника')}
                try:
                    ok = evaluate_formula(check['правило'], ctx) != 0
                except FormulaError as e:
                    issues.append(f'Проверка "{check.get("правило")}": {e}')
                    break
                if not ok:
                    msg = check.get('сообщение', 'нарушено правило ' + check['правило'])
                    issues.append(f'{row["район"]}: {msg}')
        elif check.get('тип') == 'сумма_районов_равна_области':
            area_name = check.get('район_области')
            allow = float(check.get('допуск', 0.001))
            area_rows = [r for r in rows if r['район'] == area_name]
            district_rows = [r for r in rows if r['район'] != area_name]
            if not area_rows:
                issues.append(f'Нет строки области "{area_name}" в исходниках')
                continue
            if not district_rows:
                issues.append('Нет ни одного районного файла для сверки с областью')
                continue
            area = area_rows[0]
            for ind in check.get('показатели', []):
                total = sum(r[ind] for r in district_rows if ind in r)
                if abs(total - area[ind]) > allow:
                    issues.append(
                        f'Сумма по районам ({total:g}) не совпадает со строкой области '
                        f'({area[ind]:g}) по показателю "{ind}" — форма может не '
                        f'соответствовать редакции "{profile.get("редакция")}"')
    for iss in issues:
        log('  [ОШИБКА] ' + iss)
    return issues
