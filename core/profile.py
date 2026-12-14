# -*- coding: utf-8 -*-
"""Edition profiles: loading, inheritance, validation.

A profile is a complete passport of an F7 form edition:
  sources (маски)  -- where the data lives in the source form
  reports (отчёты) -- the 7 reports: districts, fields, look
  checks (проверки) -- data invariants (fire before generation)

Inheritance: an edition with "наследует" takes its parent as the base and
deep-overrides only what changed. The base edition is untouchable: new
forms are described as deltas.

All Russian profile keys used by the engine are collected in K below, so
a typo cannot hide: any mismatch raises KeyError immediately.
"""

import copy
import json
import os

from .formulas import formula_variables, FormulaError

K = {
    'edition': 'редакция',
    'inherits': 'наследует',
    'name': 'имя',
    'file': 'файл',
    'sheet': 'лист',
    'type': 'тип',
    'title': 'заголовок',
    'subheaders': 'подзаголовки',
    'columns': 'колонки',
    'rows': 'строки',
    'row': 'строка',
    'formula': 'формула',
    'field': 'поле',
    'fields': 'поля',
    'calc': 'расчёт',
    'calcs': 'расчёты',
    'districts': 'районы',
    'order': 'порядок',
    'file_map': 'соответствие_файлов',
    'sources': 'исходники',
    'mode': 'режим',
    'code': 'код',
    'number': 'номер',
    'reports': 'отчёты',
    'checks': 'проверки',
    'values': 'значения',
    'locations': 'локализации',
    'locations_order': 'порядок_локализаций',
    'special_col': 'спец_колонка',
    'read': 'чтение',
    'codes_mask': 'маска_кодов',
    'total_mask': 'маска_итога',
    'measures': 'меры',
    'column': 'колонка',
    'plan': 'план',
    'mo_rows': 'МО_строки',
    'static_rows': 'статические_строки',
    'static_order': 'порядок_статических',
    'year_fields': 'годовые_поля',
    'computed_rows': 'вычисляемые_строки',
    'duplicates': 'дубликаты',
    'zero_rows': 'нулевые_строки',
    'data_sheet': 'лист_данных',
    'suffixes': 'суффиксы',
    'report': 'отчёт',
    'area_district': 'район_области',
    'indicators': 'показатели',
    'tolerance': 'допуск',
    'rule': 'правило',
    'message': 'сообщение',
    'refs': 'справочники',
    'mk': 'мкб',
    'ncols': 'колонок',
    'codes': 'коды',
    'mo_mapping': 'соответствие_МО',
    'area_row': 'строка_области_имя',
    'vtom_row': 'строка_втом_имя',
    'notes': 'примечания',
}


class ProfileError(Exception):
    """The profile is invalid and must not be activated."""


def deep_merge(base, override):
    """Recursive merge: dicts merge, everything else is replaced."""
    if isinstance(base, dict) and isinstance(override, dict):
        out = dict(base)
        for k, v in override.items():
            out[k] = deep_merge(base[k], v) if k in base else copy.deepcopy(v)
        return out
    return copy.deepcopy(override)


def load_profile(profiles_dir, name):
    """Load an edition by name ("наследует" resolves recursively)."""
    path = os.path.join(profiles_dir, name + '.json')
    if not os.path.isfile(path):
        available = [f[:-5] for f in os.listdir(profiles_dir)
                     if f.endswith('.json')]
        raise ProfileError('Редакция "%s" не найдена. Доступны: %s'
                           % (name, ', '.join(available)))
    with open(path, 'r', encoding='utf-8') as fh:
        data = json.load(fh)
    parent = data.get(K['inherits'])
    if parent:
        parent_data = load_profile(profiles_dir, parent)
        data = deep_merge(parent_data, data)
        data[K['inherits']] = None      # inheritance already resolved
        data['_база'] = parent
    data['_имя_файла'] = name
    from ._validate import validate_profile
    validate_profile(data)
    return data


def list_editions(profiles_dir):
    """Available editions: [(name, description, base edition)]."""
    out = []
    for f in sorted(os.listdir(profiles_dir)):
        if not f.endswith('.json'):
            continue
        try:
            with open(os.path.join(profiles_dir, f), encoding='utf-8') as fh:
                data = json.load(fh)
            out.append((f[:-5], data.get('описание', ''),
                        data.get(K['inherits']) or '-'))
        except (OSError, json.JSONDecodeError):
            out.append((f[:-5], 'ФАЙЛ ПОВРЕЖДЁН (не читается)', '-'))
    return out
