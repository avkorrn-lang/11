# -*- coding: utf-8 -*-
"""Парсер чисел — семантика полностью совпадает со старой data_utils.parse_number:
запятая-разделитель, неразрывные пробелы, пусто/None/nan -> default, мусор -> default.
Никогда не бросает исключений."""

def parse_number(val, default=0.0):
    if val is None:
        return default
    if isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace('\xa0', '').replace(' ', '')
    if not s or s.lower() in ('nan', 'none', 'null', '-'):
        return default
    s = s.replace(',', '.')
    try:
        return float(s)
    except (ValueError, TypeError):
        return default


def fmt_num(v):
    """Единообразное представление числа для сообщений."""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)
