# -*- coding: utf-8 -*-
"""Profile validation (separate module to keep profile.py tiny).

A broken profile NEVER activates. All checks are about reference
resolution: every column of every report must point at a real field of
that report, every field at a real source column, every calc formula at
known fields.
"""

from .formulas import formula_variables, FormulaError


class _V:
    def __init__(self):
        self.errors = []

    def err(self, msg):
        self.errors.append(msg)


def validate_profile(p):
    v = _V()
    name = p.get('редакция', '?')
    sources = p.get('исходники', {})
    reports = p.get('отчёты', {})

    if not sources:
        v.err('исходники: пусто')

    # ---------- sources ----------
    for sname, src in sources.items():
        where = 'исходники.%s' % sname
        if not isinstance(src, dict):
            v.err('%s: должен быть объектом' % where)
            continue
        mode = src.get('режим')
        if mode is None:
            if 'лист' not in src:
                v.err('%s: нет "лист"' % where)
            loc = src.get('строка')
            if not isinstance(loc, dict) or 'тип' not in loc:
                v.err('%s: нет "строка" (локатор)' % where)
        elif mode not in ('все_строки', 'строки_по_списку'):
            v.err('%s: неизвестный режим %r' % (where, mode))
        cols = src.get('колонки')
        if not isinstance(cols, dict) or not cols:
            v.err('%s: нет "колонки"' % where)
            continue
        if mode == 'все_строки' and 'код' not in cols:
            v.err('%s: режим "все_строки" требует колонку "код"' % where)
        for fld, spec in cols.items():
            n = spec.get('колонка') if isinstance(spec, dict) else spec
            if not isinstance(n, int) or n < 0:
                v.err('%s: колонка "%s" должна быть целым >= 0' % (where, fld))
        if mode == 'строки_по_списку' and not src.get('названия'):
            v.err('%s: режим "строки_по_списку" требует "названия"' % where)

    def check_src_col(ref, where):
        sname, dot, cname = str(ref).partition('.')
        if sname not in sources:
            v.err('%s: источник "%s" не описан' % (where, sname))
        elif dot and cname not in sources[sname].get('колонки', {}):
            v.err('%s: в источнике "%s" нет колонки "%s"' % (where, sname, cname))

    # ---------- reports ----------
    if not reports:
        v.err('отчёты: пусто')
    for rk, rep in reports.items():
        where = 'отчёты.%s' % rk
        if not isinstance(rep, dict):
            v.err('%s: должен быть объектом' % where)
            continue
        if 'файл' not in rep:
            v.err('%s: нет "файл"' % where)
        rtype = rep.get('тип', 'таблица')
        fields = rep.get('поля', {})
        calcs = rep.get('расчёты', {})
        year_fields = rep.get('годовые_поля', {})
        known_fields = set(fields) | set(calcs) | set(year_fields)
        order = rep.get('районы', {}).get('порядок', [])

        if rtype == 'таблица':
            if not order:
                v.err('%s: районы.порядок пуст' % where)
            cols = rep.get('колонки', [])
            if not cols:
                v.err('%s: нет "колонки"' % where)
            for i, col in enumerate(cols, 1):
                cw = '%s.колонки[%d]' % (where, i)
                if 'имя' not in col:
                    v.err('%s: нет "имя"' % cw)
                fld = col.get('поле')
                if fld and fld != 'район' and fld not in known_fields:
                    v.err('%s: поле "%s" не описано' % (cw, fld))
                if 'формула' in col and '{строка}' not in str(col['формула']):
                    v.err('%s: "формула" должна содержать {строка}' % cw)
                calc_ref = col.get('расчёт')
                if calc_ref and calc_ref not in calcs and \
                        calc_ref not in year_fields:
                    v.err('%s: расчёт "%s" не описан' % (cw, calc_ref))
            for fname, ref in fields.items():
                if isinstance(ref, str):
                    check_src_col(ref, '%s.поля.%s' % (where, fname))
                elif isinstance(ref, dict):
                    if ref.get('из') not in sources:
                        v.err('%s.поля.%s: источник "%s" не описан'
                              % (where, fname, ref.get('из')))
                    elif ref.get('колонка') not in \
                            sources.get(ref.get('из'), {}).get('колонки', {}):
                        v.err('%s.поля.%s: нет колонки "%s"'
                              % (where, fname, ref.get('колонка')))
                else:
                    v.err('%s.поля.%s: непонятная ссылка %r'
                          % (where, fname, ref))
            for yf, ref in year_fields.items():
                if isinstance(ref, str):
                    check_src_col(ref, '%s.годовые_поля.%s' % (where, yf))
            for cspec in rep.get('вычисляемые_строки', []):
                if cspec.get('тип') not in ('сумма_остальных', 'сумма_районов'):
                    v.err('%s: неизвестный тип вычисляемой строки %r'
                          % (where, cspec.get('тип')))
            if rep.get('дубликаты', 'отдельные_строки') not in (
                    'отдельные_строки', 'суммировать',
                    'отдельные_строки_с_источником'):
                v.err('%s: неизвестная политика дубликатов' % where)
            for cname, spec in calcs.items():
                if 'формула' in spec:
                    try:
                        bad = [x for x in formula_variables(spec['формула'])
                               if x not in known_fields]
                        for x in bad:
                            v.err('%s.расчёты.%s: неизвестная переменная "%s"'
                                  % (where, cname, x))
                    except FormulaError as exc:
                        v.err('%s.расчёты.%s: %s' % (where, cname, exc))

        elif rtype == 'свод':
            if 'заголовок' not in rep:
                v.err('%s: нет "заголовок"' % where)
            if len(rep.get('подзаголовки', [])) != 3:
                v.err('%s: нужны ровно 3 "подзаголовки"' % where)
            if not rep.get('локализации'):
                v.err('%s: нет "локализации"' % where)
            if not order:
                v.err('%s: районы.порядок пуст' % where)
            reading = rep.get('чтение', {})
            cmask = reading.get('маска_кодов')
            if cmask not in sources:
                v.err('%s: маска кодов "%s" не описана' % (where, cmask))
            else:
                for mname, m in reading.get('меры', {}).items():
                    if m.get('колонка') not in \
                            sources[cmask].get('колонки', {}):
                        v.err('%s.чтение.меры.%s: колонка "%s" не описана'
                              % (where, mname, m.get('колонка')))
            spec = rep.get('спец_колонка')
            if spec:
                if spec.get('маска') not in sources:
                    v.err('%s.спец_колонка: маска "%s" не описана'
                          % (where, spec.get('маска')))
                if not rep.get('только_присутствующие_локализации'):
                    v.err('%s: спец_колонка требует '
                          '"только_присутствующие_локализации"' % where)
            if not rep.get('лист_данных', {}).get('суффиксы'):
                v.err('%s: нет "лист_данных.суффиксы"' % where)

        elif rtype == 'шаблон':
            for key in ('порядок_локализаций', 'локализации', 'строки',
                        'соответствие_файлов', 'маска_итога', 'маска_кодов',
                        'план'):
                if key not in rep:
                    v.err('%s: нет "%s"' % (where, key))
            if rep.get('маска_итога') not in sources:
                v.err('%s: маска итога "%s" не описана'
                      % (where, rep.get('маска_итога')))
            if rep.get('маска_кодов') not in sources:
                v.err('%s: маска кодов "%s" не описана'
                      % (where, rep.get('маска_кодов')))
            for lname in rep.get('порядок_локализаций', []):
                lspec = rep.get('локализации', {}).get(lname)
                if lspec is None:
                    v.err('%s: локализация "%s" не описана' % (where, lname))
                elif lspec.get('колонок') not in (5, 6):
                    v.err('%s.локализации.%s: "колонок" должно быть 5 или 6'
                          % (where, lname))
            for s in rep.get('строки', []):
                if 'имя' not in s or 'файл' not in s:
                    v.err('%s.строки: нужны "имя" и "файл"' % where)
            for sname in rep.get('порядок_статических', []):
                if sname not in rep.get('статические_строки', {}):
                    v.err('%s: статическая строка "%s" не описана'
                          % (where, sname))
        else:
            v.err('%s: неизвестный тип %r' % (where, rtype))

    # ---------- checks ----------
    for i, check in enumerate(p.get('проверки', []), 1):
        where = 'проверки[%d]' % i
        ctype = check.get('тип')
        rk = check.get('отчёт')
        rep = reports.get(rk)
        if rep is None:
            v.err('%s: отчёт "%s" не описан' % (where, rk))
            continue
        rep_fields = set(rep.get('поля', {}))
        if ctype == 'правило':
            try:
                for x in formula_variables(check.get('правило', '')):
                    if x not in rep_fields:
                        v.err('%s: переменная "%s" не является полем отчёта '
                              '"%s"' % (where, x, rk))
            except FormulaError as exc:
                v.err('%s: %s' % (where, exc))
        elif ctype == 'сумма_районов_равна_области':
            rorder = rep.get('районы', {}).get('порядок', [])
            for ind in check.get('показатели', []):
                if ind not in rep_fields:
                    v.err('%s: показатель "%s" не является полем отчёта "%s"'
                          % (where, ind, rk))
            if check.get('район_области') not in rorder:
                v.err('%s: "район_области" не входит в порядок районов '
                      'отчёта "%s"' % (where, rk))
        else:
            v.err('%s: неизвестный тип проверки %r' % (where, ctype))

    if v.errors:
        raise ProfileError('Редакция "%s" не прошла валидацию:\n  - %s'
                           % (name, '\n  - '.join(v.errors)))
    return p


from .profile import ProfileError  # noqa: E402  (cycle-safe late import)
