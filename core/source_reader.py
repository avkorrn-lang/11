# -*- coding: utf-8 -*-
"""Чтение исходных файлов Ф7 ПО МАСКАМ ПРОФИЛЯ.

Маска источника описывает: какой лист, как найти строку (по полям или по
якорю) и из каких колонок брать значения. Это то самое место, которое
раньше было зашито в коде генераторов, а теперь правится в редакции.

Режимы источников:
  локатор "по_полям"      — одна строка (итоговая): поиск по значениям колонок
  локатор "якорь_строк"  — строка-заголовок + смещение (лист 2120)
  режим "все_строки"     — таблица кодов МКБ (все строки с кодом, опц. skiprows)
  режим "строки_по_списку" — заданные строки по названиям (визуальные лок.)
"""

import os
import pandas as pd
from .numbers import parse_number


class SourceError(Exception):
    """Маска не смогла прочитать данные (лист/строка не найдены и т.п.)."""


class SourceFile:
    """Один исходный файл Ф7 с ленивым кэшем листов."""

    def __init__(self, path):
        self.path = path
        self.name = os.path.basename(path)
        self._sheets = {}

    def sheet(self, sheet_name, skiprows=None):
        key = (sheet_name, skiprows)
        if key not in self._sheets:
            try:
                df = pd.read_excel(self.path, sheet_name=sheet_name,
                                   header=None, dtype=str, skiprows=skiprows)
            except Exception as e:
                raise SourceError(f'лист "{sheet_name}" не читается: {e}')
            # та же нормализация, что в старых генераторах
            df = df.astype(str).apply(lambda x: x.str.strip())
            self._sheets[key] = df
        return self._sheets[key]

    # ---------- поиск строк ----------

    def find_row(self, sheet_name, locator, skiprows=None):
        """Найти строку по описанию из профиля. Возвращает int-индекс или None.

        locator:
          {"тип": "по_полям", "колонки": [0, 1], "значения": [имя, номер],
           "если_нет": "по_первой_колонке"}
          {"тип": "якорь_строк", "колонки": [0, 1, 2], "значения": ["1","2","3"],
           "если_нет": {вложенный локатор}, "смещение_данных": 1}
        """
        df = self.sheet(sheet_name, skiprows)
        if locator.get('тип') == 'якорь_строк':
            idx = self._find_by_values(df, locator.get('колонки', []),
                                        locator.get('значения', []))
            if idx is None:
                fb = locator.get('если_нет')
                if isinstance(fb, dict):
                    idx = self._find_by_values(df, fb.get('колонки', []),
                                                fb.get('значения', []))
            if idx is None:
                return None
            return idx + int(locator.get('смещение_данных', 1))

        # тип "по_полям": сначала все поля одновременно, потом — по первому
        idx = self._find_by_values(df, locator.get('колонки', []),
                                    locator.get('значения', []))
        if idx is None and locator.get('если_нет') == 'по_первой_колонке':
            cols = locator.get('колонки', [])
            vals = locator.get('значения', [])
            if cols and vals:
                idx = self._find_by_values(df, [cols[0]], [vals[0]])
        return idx

    @staticmethod
    def _find_by_values(df, columns, values):
        if not columns or len(columns) != len(values):
            return None
        for i in range(len(df)):
            ok = True
            for c, v in zip(columns, values):
                cell = df.iat[i, c] if c < df.shape[1] else None
                if str(cell).strip() != str(v).strip():
                    ok = False
                    break
            if ok:
                return i
        return None

    # ---------- чтение значений ----------

    def value_at(self, sheet_name, row_idx, column, skiprows=None):
        """Сырое значение ячейки (строка или None)."""
        df = self.sheet(sheet_name, skiprows)
        if row_idx is None or row_idx >= len(df) or column >= df.shape[1]:
            return None
        raw = df.iat[row_idx, column]
        if raw is None:
            return None
        s = str(raw).strip()
        if s == '' or s.lower() == 'nan':
            return None
        return s

    def read_indicator(self, source_cfg, field_cfg, path_hint):
        """Прочитать один показатель источника по маске. Возвращает float.

        field_cfg: int | {"колонка": int} | {"колонка": {"колонка": int}}
        source_cfg["строка"] — локатор строки, source_cfg["лист"] — лист.
        path_hint — имя для сообщений об ошибках.
        """
        col = field_cfg if not isinstance(field_cfg, dict) else \
            field_cfg.get('колонка')
        if isinstance(col, dict):
            col = col.get('колонка')
        row_idx = self.find_row(source_cfg['лист'], source_cfg.get('строка'))
        if row_idx is None:
            raise SourceError(f'{self.name}, лист "{source_cfg["лист"]}": '
                              f'строка не найдена ({path_hint})')
        raw = self.value_at(source_cfg['лист'], row_idx, col)
        if raw is None:
            raise SourceError(f'{self.name}, лист "{source_cfg["лист"]}", '
                              f'колонка {col}: значение пусто ({path_hint})')
        return parse_number(raw, 0.0)

    # ---------- табличные источники ----------

    def read_code_rows(self, source_cfg):
        """Режим "все_строки": все строки таблицы кодов МКБ.

        Возвращает list[dict]: {"код": str, "номер": str, ...: число}.
        "код" и "номер" — строки (как в исходной форме), значения — числа.
        Строки с пустым кодом отбрасываются (dropna, как в старой программе).
        """
        skiprows = source_cfg.get('пропустить_строк') or None
        df = self.sheet(source_cfg['лист'], skiprows)
        cols_cfg = source_cfg['колонки']
        code_col = cols_cfg['код'].get('колонка') if isinstance(cols_cfg['код'], dict) else cols_cfg['код']
        def _col_of(spec):
            return spec.get('колонка') if isinstance(spec, dict) else spec
        rows = []
        for i in range(len(df)):
            code = df.iat[i, code_col] if code_col < df.shape[1] else None
            if code is None:
                continue
            code = str(code).strip()
            if not code or code.lower() == 'nan':
                continue
            row = {'код': code}
            for fname, spec in cols_cfg.items():
                if fname == 'код':
                    continue
                col = _col_of(spec)
                if isinstance(col, dict):
                    col = col.get('колонка')
                raw = df.iat[i, col] if col < df.shape[1] else None
                if raw is None:
                    raw = ''
                raw = str(raw).strip()
                if fname == 'номер':          # номер строки — строка ("01")
                    num_raw = df.iat[i, 1] if df.shape[1] > 1 else ''
                    row[fname] = '' if num_raw is None else str(num_raw).strip()
                else:
                    row[fname] = parse_number(raw, 0.0)
            rows.append(row)
        return rows

    def read_named_rows(self, source_cfg):
        """Режим "строки_по_списку": заданные строки по названиям.

        Возвращает dict: {название: {имя_колонки: число}}.
        Берётся ПЕРВОЕ вхождение названия (как в старой программе).
        """
        df = self.sheet(source_cfg['лист'])
        name_col = source_cfg.get('названия_в_колонке', 0)
        out = {}
        for name in source_cfg.get('названия', []):
            for i in range(len(df)):
                cell = df.iat[i, name_col] if name_col < df.shape[1] else None
                if cell is None:
                    continue
                if str(cell).strip() != str(name).strip():
                    continue
                row = {}
                for fname, col in source_cfg['колонки'].items():
                    if isinstance(col, dict):
                        col = col.get('колонка')
                    raw = df.iat[i, col] if col < df.shape[1] else None
                    row[fname] = parse_number(raw, 0.0)
                out[name] = row
                break
        return out
