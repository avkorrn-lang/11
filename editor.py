# -*- coding: utf-8 -*-
"""Визуальный редактор профилей редакций (вкладка «Редактор редакции»).

Три понятия:
  ОСНОВА  — редакция, от которой наследуем (обычно Ф7-2026). Не меняется.
  ДЕЛЬТА  — файл-наследник: ТОЛЬКО отличия от основы. Именно он лежит на диске
            в папке profiles и показывается на странице «JSON-дельта».
  ИТОГ    — основа + дельта: то, что реально увидит движок отчётов.

Редактор правит дельту, показывает пользователю итог (значения из основы,
если их не переопределили) и перед сохранением всегда прогоняет итог через
штатную валидацию движка (core.profile / core._validate) — файл с ошибкой
сохранить нельзя.
"""

import copy
import json
import os
import re

from core.profile import load_profile, deep_merge, ProfileError
from core._validate import validate_profile

# ---------------------------------------------------------------- буквы Excel

_ALPH = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'


def num_to_letter(n):
    """0 -> 'A', 3 -> 'D', 25 -> 'Z', 26 -> 'AA'."""
    if not isinstance(n, int) or n < 0:
        return '?'
    s = ''
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = _ALPH[r] + s
    return s or '?'


def letter_to_num(s):
    """'A' -> 0, 'D' -> 3, 'AA' -> 26. Бросает ValueError, если не буква."""
    s = str(s).strip().upper()
    if not re.fullmatch(r'[A-Z]{1,2}', s):
        raise ValueError('Нужно 1–2 латинские буквы: A, B, ... Z, AA, AB ...')
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _valid_edition_name(name):
    """Имя файла редакции: буквы/цифры/дефис/пробел/точка, без слэшей."""
    return bool(re.fullmatch(r'[\w][\w\-. ]{0,60}', name, re.ASCII)) or \
        bool(re.fullmatch(r'[А-Яа-яЁё0-9][А-Яа-яЁё0-9\-. ]{0,60}', name))


# ------------------------------------------------------------ чистая логика

class EditorState:
    """Дельта редакции + операции правки + слияние с основой + сохранение.

    Вся логика без интерфейса — легко проверить автотестом.
    """

    def __init__(self, profiles_dir):
        self.dir = profiles_dir
        self._delta = {}          # содержимое файла-наследника (целиком)
        self.loaded_from = None   # имя файла, из которого дельта загружена
        self.dirty = False        # есть несохранённые правки

    # ---------- шапка ----------

    @property
    def name(self):
        return (self._delta.get('редакция') or '').strip()

    @property
    def base(self):
        return (self._delta.get('наследует') or '').strip()

    @property
    def description(self):
        return self._delta.get('описание') or ''

    def set_header(self, name, base, description):
        name = (name or '').strip()
        base = (base or '').strip()
        if name and not _valid_edition_name(name):
            raise ProfileError(
                'Имя редакции «%s» не подходит: только буквы, цифры, дефис,\n'
                'точка и пробелы, без слэшей (пример: Ф7-2027).' % name)
        if name and base == name:
            raise ProfileError('Редакция не может наследовать сама себя.')
        self._delta['редакция'] = name
        self._delta['наследует'] = base
        self._delta['описание'] = description
        self.dirty = True

    def start_new(self, base, name='', description=''):
        self._delta = {'редакция': name, 'наследует': base,
                       'описание': description}
        self.loaded_from = None
        self.dirty = False

    def load_file(self, name):
        path = os.path.join(self.dir, name + '.json')
        if not os.path.isfile(path):
            raise ProfileError('Файл %s.json не найден.' % name)
        with open(path, 'r', encoding='utf-8') as fh:
            data = json.load(fh)
        if not isinstance(data, dict):
            raise ProfileError('Файл %s.json повреждён (внутри не объект).'
                               % name)
        self._delta = data
        self.loaded_from = name
        self.dirty = False

    # ---------- слияние и валидация ----------

    def base_profile(self):
        """Основа, полностью развёрнутая (со всей цепочкой наследования)."""
        if not self.base:
            raise ProfileError('Не выбрана базовая редакция (поле «Основа»).')
        return load_profile(self.dir, self.base)

    def effective(self):
        """Итого: основа + дельта. Ровно это увидит движок отчётов."""
        m = deep_merge(self.base_profile(), copy.deepcopy(self._delta))
        m.pop('_база', None)
        m.pop('_имя_файла', None)
        return m

    def validate(self):
        """Полная проверка итога движком. Бросает ProfileError со списком."""
        validate_profile(self.effective())

    # ---------- правки: маски исходников ----------

    def set_source_column(self, mask, field, num):
        if not isinstance(num, int) or num < 0:
            raise ProfileError('Номер графы должен быть целым от 0.')
        d = self._delta.setdefault('исходники', {}).setdefault(mask, {})
        d.setdefault('колонки', {})[field] = {'колонка': num}
        self.dirty = True

    def reset_source_field(self, mask, field):
        try:
            del self._delta['исходники'][mask]['колонки'][field]
        except KeyError:
            return
        self._prune('исходники', mask, 'колонки')
        self.dirty = True

    def reset_source_mask(self, mask):
        try:
            del self._delta['исходники'][mask]
        except KeyError:
            return
        if not self._delta['исходники']:
            del self._delta['исходники']
        self.dirty = True

    def set_locator_values(self, mask, values):
        """values — список строк (что искать в колонках строки-итога)."""
        values = [str(v) for v in values]
        d = self._delta.setdefault('исходники', {}).setdefault(mask, {})
        d.setdefault('строка', {})['значения'] = values
        self.dirty = True

    def set_locator_cols(self, mask, cols):
        d = self._delta.setdefault('исходники', {}).setdefault(mask, {})
        d.setdefault('строка', {})['колонки'] = [int(c) for c in cols]
        self.dirty = True

    def set_absent_policy(self, mask, policy):
        d = self._delta.setdefault('исходники', {}).setdefault(mask, {})
        d['при_отсутствии'] = policy
        self.dirty = True

    def _prune(self, *path):
        """Удалить пустые словари после сброса переопределений."""
        d = self._delta
        for key in path:
            child = d.get(key)
            if child is None:
                return
            if not isinstance(child, dict) or child:
                d = child if isinstance(child, dict) else {}
                continue
            del d[key]
            return
        # дошли до конца — чистим и саму ветку, если опустела
        if path and isinstance(self._delta.get(path[0]), dict) \
                and not self._delta[path[0]]:
            del self._delta[path[0]]

    # ---------- правки: отчёты ----------

    def set_report_title(self, rk, title):
        d = self._delta.setdefault('отчёты', {}).setdefault(rk, {})
        d['заголовок'] = title
        self.dirty = True

    def set_report_column(self, rk, idx, patch):
        """Переопределить колонку отчёта. Списки замещаются целиком,
        поэтому в дельту кладём ПОЛНЫЙ список колонок (и ширин)."""
        eff = self.effective()
        rep = eff['отчёты'][rk]
        cols = copy.deepcopy(rep['колонки'])
        if not (0 <= idx < len(cols)):
            raise ProfileError('Нет колонки №%d у отчёта %s.' % (idx + 1, rk))
        patch = {k: v for k, v in patch.items() if v is not None}
        if 'ширина' in patch:
            width = patch.pop('ширина')
            cols[idx].update(patch)
            widths = list(rep.get('ширины') or [])
            if widths:
                while len(widths) < len(cols):
                    widths.append(widths[-1] if widths else 10)
                widths[idx] = width
                self._delta.setdefault('отчёты', {}).setdefault(
                    rk, {})['ширины'] = widths
        else:
            cols[idx].update(patch)
        self._delta.setdefault('отчёты', {}).setdefault(rk, {})['колонки'] = cols
        self.dirty = True

    def set_report_calc(self, rk, calc, formula, rounding=None):
        if not str(formula).strip():
            raise ProfileError('Формула пустая.')
        spec = {'формула': str(formula).strip()}
        if rounding is not None:
            spec['округление'] = int(rounding)
        self._delta.setdefault('отчёты', {}).setdefault(rk, {}).setdefault(
            'расчёты', {})[calc] = spec
        self.dirty = True

    def reset_report(self, rk):
        try:
            del self._delta['отчёты'][rk]
        except KeyError:
            return
        if not self._delta['отчёты']:
            del self._delta['отчёты']
        self.dirty = True

    # ---------- JSON-дельта целиком ----------

    def delta_json(self):
        return json.dumps(self._delta, ensure_ascii=False, indent=2) + '\n'

    def set_delta_raw(self, text):
        data = json.loads(text)
        if not isinstance(data, dict):
            raise ProfileError('В файле должен быть объект {...}.')
        if data.get('наследует') is None or not data.get('наследует'):
            raise ProfileError('У файла-наследника должно быть непустое '
                               'поле "наследует" (какая редакция базовая).')
        self._delta = data
        self.dirty = True

    # ---------- что изменилось относительно основы ----------

    def changed_summary(self):
        base = self.base_profile()
        eff = self.effective()
        out = []

        def short(v):
            s = json.dumps(v, ensure_ascii=False)
            return s if len(s) <= 46 else s[:44] + '…'

        def walk(a, b, path):
            if isinstance(a, dict) and isinstance(b, dict):
                for k in sorted(set(a) | set(b)):
                    if k in ('_база', '_имя_файла'):
                        continue
                    walk(a.get(k), b.get(k), path + [str(k)])
            elif a != b and path:
                if a is None:
                    out.append('%s: появилось %s' % ('.'.join(path), short(b)))
                elif b is None:
                    out.append('%s: удалено' % '.'.join(path))
                else:
                    out.append('%s: %s → %s'
                               % ('.'.join(path), short(a), short(b)))

        for key in ('исходники', 'отчёты', 'проверки', 'справочники'):
            walk(base.get(key), eff.get(key), [key])
        return out

    # ---------- сохранение ----------

    def _check_cycles(self):
        seen = {self.name}
        b = self.base
        while b:
            if b in seen:
                raise ProfileError(
                    'Цикл наследования: редакция «%s» участвует в цепочке '
                    '«наследует».' % b)
            seen.add(b)
            path = os.path.join(self.dir, b + '.json')
            if not os.path.isfile(path):
                break
            with open(path, 'r', encoding='utf-8') as fh:
                parent = json.load(fh)
            b = parent.get('наследует') or None

    def save(self):
        if not self.name or not self.base:
            raise ProfileError('Заполните «Файл редакции» и «Основа».')
        self._check_cycles()
        self.validate()
        path = os.path.join(self.dir, self.name + '.json')
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write(self.delta_json())
        self.loaded_from = self.name
        self.dirty = False
        return path

    def file_exists(self):
        return os.path.isfile(os.path.join(self.dir, self.name + '.json'))


# ================================================================ интерфейс

import tkinter as tk
from tkinter import ttk, messagebox

from core.formulas import formula_variables, FormulaError


class ProfileEditor(ttk.Frame):
    """Вкладка «Редактор редакции»: правим дельту, видим итог, сохраняем
    только то, что прошло проверку движком."""

    MASKS_HINT = {
        'итог_2200': 'итоговая строка листа 2200',
        'итог_2200_по_названию': 'итог листа 2200 по одному названию',
        'итог_2200_онко': 'итог листа 2200 для онкозапущенности',
        'итог_2100': 'итоговая строка листа 2100',
        'умершие_2120': 'умершие листа 2120',
        'коды_2200': 'все строки-коды листа 2200',
        'коды_2100': 'все строки-коды листа 2100',
        'визуальные_2200': 'строки визуальных форм листа 2200',
    }

    def __init__(self, master, app, profiles_dir):
        super().__init__(master, padding=6)
        self.app = app
        self.state = EditorState(profiles_dir)
        self._busy = False            # защита от зацикливания синхронизации
        self._cur_mask = None
        self._cur_report = None
        self.state.start_new('Ф7-2026')
        self._build()
        self._refresh_all()

    # ================= сборка вкладки =================

    def _build(self):
        self.pack(fill='both', expand=True)   # без этого вкладка пустая!
        pad = dict(padx=5, pady=3)

        head = ttk.LabelFrame(self, text=' Файл редакции (наследник) ')
        head.pack(fill='x', pady=(0, 5))
        ttk.Label(head, text='Файл:').grid(row=0, column=0, **pad)
        self.file_var = tk.StringVar()
        self.file_combo = ttk.Combobox(head, textvariable=self.file_var,
                                       width=24)
        self.file_combo.grid(row=0, column=1, **pad)
        self.file_combo.bind('<<ComboboxSelected>>',
                             lambda e: self._load_selected())
        ttk.Button(head, text='Загрузить для правки',
                   command=self._load_selected).grid(row=0, column=2, **pad)
        ttk.Label(head, text='Основа (наследует):').grid(row=0, column=3,
                                                         **pad)
        self.base_var = tk.StringVar(value='Ф7-2026')
        self.base_combo = ttk.Combobox(head, textvariable=self.base_var,
                                       width=22, state='readonly')
        self.base_combo.grid(row=0, column=4, **pad)
        self.base_combo.bind('<<ComboboxSelected>>',
                             lambda e: self._base_changed())
        ttk.Label(head, text='Описание:').grid(row=1, column=0, **pad)
        self.desc_var = tk.StringVar()
        ttk.Entry(head, textvariable=self.desc_var, width=96).grid(
            row=1, column=1, columnspan=4, sticky='we', **pad)
        ttk.Button(head, text='Новая редакция (очистить правки)',
                   command=self._new_edition).grid(row=0, column=5,
                                                   rowspan=2, **pad)
        head.columnconfigure(1, weight=1)
        ttk.Label(head, foreground='#666', text=(
            'Правки сохраняются в МАЛЕНЬКИЙ файл-наследник: основа '
            'не меняется. Имя файла = имя редакции в списке '
            '(пример: Ф7-2027).'), justify='left').grid(
            row=2, column=0, columnspan=6, sticky='w', padx=8, pady=(0, 4))

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill='both', expand=True)
        self.nb.bind('<<NotebookTabChanged>>',
                     lambda e: self._on_page_changed())

        self.mask_page = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.mask_page, text=' Графы исходников ')
        self._build_mask_page(self.mask_page)

        self.rep_page = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.rep_page, text=' Отчёты и формулы ')
        self._build_report_page(self.rep_page)

        self.json_page = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.json_page, text=' JSON-дельта ')
        self._build_json_page(self.json_page)

        bottom = ttk.Frame(self)
        bottom.pack(fill='x', pady=(6, 0))
        ttk.Button(bottom, text='Проверить профиль',
                   command=self._check).pack(side='left', padx=3)
        self.save_btn = ttk.Button(bottom, text='Сохранить редакцию',
                                   command=self._save)
        self.save_btn.pack(side='left', padx=3)
        ttk.Button(bottom, text='Открыть папку profiles',
                   command=self._open_profiles).pack(side='left', padx=3)
        self.summary_lbl = ttk.Label(bottom, text='', foreground='#555',
                                     wraplength=640, justify='left',
                                     font=('Segoe UI', 9))
        self.summary_lbl.pack(side='left', padx=12, fill='x')

        self.status = ttk.Label(self, text='', wraplength=980,
                                justify='left', foreground='#0a5d0a')
        self.status.pack(fill='x', pady=(6, 0))

    # ---------- страница «Графы исходников» ----------

    def _build_mask_page(self, parent):
        left = ttk.Frame(parent)
        left.pack(side='left', fill='y', padx=(0, 8))
        ttk.Label(left, text='Маска (что читаем из файлов Ф7):').pack(
            anchor='w')
        self.mask_tree = ttk.Treeview(left, show='headings', height=16,
                                      columns=('mask', 'sheet', 'chg'))
        self.mask_tree.heading('mask', text='маска')
        self.mask_tree.heading('sheet', text='лист')
        self.mask_tree.heading('chg', text='изм.')
        self.mask_tree.column('mask', width=190)
        self.mask_tree.column('sheet', width=46, anchor='center')
        self.mask_tree.column('chg', width=40, anchor='center')
        self.mask_tree.pack(fill='y')
        self.mask_tree.bind('<<TreeviewSelect>>',
                            lambda e: self._on_mask_selected())

        right = ttk.Frame(parent)
        right.pack(side='left', fill='both', expand=True)
        self.mask_body = ttk.Frame(right)
        self.mask_body.pack(fill='both', expand=True)

    # ---------- страница «Отчёты и формулы» ----------

    def _build_report_page(self, parent):
        top = ttk.Frame(parent)
        top.pack(fill='x')
        ttk.Label(top, text='Отчёт:').pack(side='left')
        self.rep_var = tk.StringVar()
        self.rep_combo = ttk.Combobox(top, textvariable=self.rep_var,
                                      state='readonly', width=44)
        self.rep_combo.pack(side='left', padx=4)
        self.rep_combo.bind('<<ComboboxSelected>>',
                            lambda e: self._render_report())
        self.rep_body = ttk.Frame(parent)
        self.rep_body.pack(fill='both', expand=True)

    # ---------- страница «JSON-дельта» ----------

    def _build_json_page(self, parent):
        bar = ttk.Frame(parent)
        bar.pack(fill='x')
        ttk.Button(bar, text='Обновить из правок',
                   command=self._refresh_json_text).pack(side='left',
                                                         padx=3, pady=3)
        ttk.Button(bar, text='Применить JSON',
                   command=self._apply_json).pack(side='left', padx=3, pady=3)
        ttk.Label(bar, foreground='#666', text=(
            'Это и есть файл-наследник: только отличия от основы. '
            'Можно править текст вручную (для продвинутых) — '
            'кнопка «Применить JSON» проверит и возьмёт его в работу.')).pack(
            side='left', padx=8)
        self.json_text = tk.Text(parent, font=('Consolas', 10), height=28,
                                 undo=True, wrap='none')
        ysb = ttk.Scrollbar(parent, orient='vertical',
                            command=self.json_text.yview)
        self.json_text.configure(yscrollcommand=ysb.set)
        self.json_text.pack(fill='both', expand=True, side='left')
        ysb.pack(fill='y', side='right')

    # ================= обновление интерфейса =================

    def _refresh_all(self):
        self._busy = True
        try:
            names = [e[0] for e in self._editions()]
            self.file_combo['values'] = names
            bases = [n for n in names if n != self.state.name]
            self.base_combo['values'] = bases or ['Ф7-2026']
            if self.state.base and self.state.base in (bases or []):
                self.base_var.set(self.state.base)
            self.file_var.set(self.state.name)
            self.desc_var.set(self.state.description)
            self._refresh_mask_list()
            self._render_mask()
            self._render_report_combo()
            self._render_report()
            self._refresh_json_text()
            self._refresh_summary()
        finally:
            self._busy = False

    def _editions(self):
        from core.profile import list_editions
        try:
            return list_editions(self.state.dir)
        except OSError:
            return []

    def _refresh_mask_list(self):
        tree = self.mask_tree
        tree.delete(*tree.get_children())
        try:
            eff = self.state.effective()
            over = self.state._delta.get('исходники', {})
        except ProfileError:
            return
        first = True
        for mask in eff.get('исходники', {}):
            sheet = eff['исходники'][mask].get('лист', '—')
            mark = '•' if mask in over else ''
            iid = tree.insert('', 'end', iid=mask, values=(mask, sheet, mark))
            if first or mask == self._cur_mask:
                tree.selection_set(mask)
                first = False
        if not tree.selection() and tree.get_children():
            tree.selection_set(tree.get_children()[0])
        sel = tree.selection()
        self._cur_mask = sel[0] if sel else None

    def _on_mask_selected(self):
        sel = self.mask_tree.selection()
        if sel and sel[0] != self._cur_mask:
            self._cur_mask = sel[0]
            self._render_mask()

    def _render_mask(self):
        for w in self.mask_body.winfo_children():
            w.destroy()
        mask = self._cur_mask
        if not mask:
            return
        try:
            base = self.state.base_profile()
            eff = self.state.effective()
        except ProfileError as e:
            ttk.Label(self.mask_body, text=str(e), foreground='#a11a1a',
                      wraplength=560).pack(anchor='w')
            return
        bmask = base['исходники'].get(mask, {})
        emask = eff['исходники'].get(mask, {})
        over = self.state._delta.get('исходники', {}).get(mask)

        # --- графы ---
        cols_frm = ttk.LabelFrame(self.mask_body, padding=8, text=(
            'Графы: %s  (%s, лист %s) — номер с нуля, буква по Excel'
            % (mask, self.MASKS_HINT.get(mask, ''), emask.get('лист', '?'))))
        cols_frm.pack(fill='x')
        ttk.Label(cols_frm, foreground='#666', text=(
            'Меняйте число ИЛИ букву — всё остальное возьмётся из основы. '
            'Полужирное с «*» — переопределено в этой редакции.')).grid(
            row=0, column=0, columnspan=5, sticky='w', pady=(0, 6))
        row = 1
        for field in emask.get('колонки', {}):
            num = emask['колонки'][field].get('колонка')
            bnum = bmask.get('колонки', {}).get(field, {}).get('колонка')
            changed = bool(over and field in (over.get('колонки') or {}))
            name = ('%s *' % field) if changed else field
            lbl = ttk.Label(cols_frm, text=name)
            if changed:
                lbl.configure(font=('Segoe UI', 10, 'bold'))
            lbl.grid(row=row, column=0, sticky='w', padx=(0, 12))
            num_var = tk.StringVar(value=str(num))
            letter_var = tk.StringVar(value=num_to_letter(num))
            ent = ttk.Entry(cols_frm, textvariable=num_var, width=5,
                            justify='center')
            ent.grid(row=row, column=1)
            ttk.Label(cols_frm, text='=').grid(row=row, column=2)
            lent = ttk.Entry(cols_frm, textvariable=letter_var, width=3,
                             justify='center')
            lent.grid(row=row, column=3)
            ttk.Label(cols_frm, foreground='#888',
                      text=('(в основе: %s / %s)' % (bnum,
                             num_to_letter(bnum))) if bnum is not None else ''
                      ).grid(row=row, column=4, sticky='w', padx=8)
            num_var.trace_add('write', lambda *a, m=mask, f=field,
                              v=num_var, lv=letter_var:
                              self._on_num(m, f, v, lv))
            letter_var.trace_add('write', lambda *a, m=mask, f=field,
                                 v=num_var, lv=letter_var:
                                 self._on_letter(m, f, v, lv))
            row += 1

        # --- строка поиска ---
        loc = emask.get('строка')
        if loc:
            lf = ttk.LabelFrame(self.mask_body, padding=8,
                                text='Строка поиска (как найти строку-итог)')
            lf.pack(fill='x', pady=(8, 0))
            ttk.Label(lf, foreground='#666', text=(
                'Меняется, только если в новой форме строка называется '
                'по-другому (например, «ЗНО (0-6) - всего»).')).grid(
                row=0, column=0, columnspan=4, sticky='w', pady=(0, 6))
            ttk.Label(lf, text='Тип:').grid(row=1, column=0, sticky='w')
            ttk.Label(lf, text=str(loc.get('тип', '—'))).grid(
                row=1, column=1, sticky='w', padx=(4, 20))
            ttk.Label(lf, text='Искать в колонках:').grid(row=1, column=2,
                                                          sticky='w')
            cols_var = tk.StringVar(value=', '.join(
                str(c) for c in loc.get('колонки', [])))
            ttk.Entry(lf, textvariable=cols_var, width=10).grid(
                row=1, column=3, sticky='w')
            cols_var.trace_add('write', lambda *a, m=mask, v=cols_var:
                               self._on_loc_cols(m, v))
            ttk.Label(lf, text='Должно быть (по одной на колонку):').grid(
                row=2, column=0, columnspan=2, sticky='w', pady=(6, 0))
            vf = ttk.Frame(lf)
            vf.grid(row=3, column=0, columnspan=4, sticky='w', pady=2)
            self._loc_vars = []
            for i, val in enumerate(loc.get('значения', [])):
                var = tk.StringVar(value=str(val))
                self._loc_vars.append(var)
                ttk.Entry(vf, textvariable=var, width=34).pack(
                    side='left', padx=(0, 6))
                var.trace_add('write', lambda *a, m=mask:
                              self._on_loc_values(m))
            extra = []
            if loc.get('если_нет'):
                extra.append('запасной поиск: %s' % json.dumps(
                    loc['если_нет'], ensure_ascii=False))
            if loc.get('смещение_данных') is not None:
                extra.append('данные со смещением +%s'
                             % loc['смещение_данных'])
            if extra:
                ttk.Label(lf, foreground='#888', text='; '.join(extra)).grid(
                    row=4, column=0, columnspan=4, sticky='w')

        # --- поведение при отсутствии + сброс ---
        bf = ttk.Frame(self.mask_body)
        bf.pack(fill='x', pady=8)
        absent = bmask.get('при_отсутствии')
        if absent:
            ttk.Label(bf, text='Если строки нет в файле:').pack(side='left')
            av = tk.StringVar(value=emask.get('при_отсутствии', absent))
            ac = ttk.Combobox(bf, textvariable=av, width=22,
                              state='readonly',
                              values=['пропустить_файл', 'ноль'])
            ac.pack(side='left', padx=4)
            ac.bind('<<ComboboxSelected>>', lambda e, m=mask, v=av:
                    self._on_absent(m, v.get()))
        if over:
            ttk.Button(bf, text='Сбросить изменения маски (вернуть основу)',
                       command=lambda m=mask: self._reset_mask(m)).pack(
                side='right')

    # ---------- обработчики граф ----------

    def _on_num(self, mask, field, num_var, letter_var):
        if self._busy:
            return
        txt = num_var.get().strip()
        if txt == '':
            return
        try:
            n = int(txt)
        except ValueError:
            self._status('Номер графы должен быть целым числом.', bad=True)
            return
        self._busy = True
        try:
            letter_var.set(num_to_letter(n))
            self.state.set_source_column(mask, field, n)
            self._after_edit()
        finally:
            self._busy = False

    def _on_letter(self, mask, field, num_var, letter_var):
        if self._busy:
            return
        txt = letter_var.get().strip()
        if txt == '':
            return
        try:
            n = letter_to_num(txt)
        except ValueError:
            return
        self._busy = True
        try:
            num_var.set(str(n))
            self.state.set_source_column(mask, field, n)
            self._after_edit()
        finally:
            self._busy = False

    def _on_loc_cols(self, mask, cols_var):
        if self._busy:
            return
        txt = cols_var.get().strip()
        if not txt:
            return
        try:
            cols = [int(c) for c in txt.replace(';', ',').split(',')
                    if c.strip()]
        except ValueError:
            self._status('Колонки поиска — числа через запятую '
                         '(например: 0, 1).', bad=True)
            return
        self.state.set_locator_cols(mask, cols)
        self._after_edit()

    def _on_loc_values(self, mask):
        if self._busy or not getattr(self, '_loc_vars', None):
            return
        self.state.set_locator_values(
            mask, [v.get() for v in self._loc_vars])
        self._after_edit()

    def _on_absent(self, mask, value):
        self.state.set_absent_policy(mask, value)
        self._after_edit()

    def _reset_mask(self, mask):
        self.state.reset_source_mask(mask)
        self._status('Изменения маски «%s» сброшены.' % mask)
        self._refresh_all()

    # ---------- страница отчётов ----------

    def _render_report_combo(self):
        try:
            eff = self.state.effective()
        except ProfileError:
            return
        reports = eff.get('отчёты', {})
        values = ['%s — %s' % (k, reports[k].get('название', ''))
                  for k in reports]
        self.rep_combo['values'] = values
        keys = list(reports.keys())
        cur = self._cur_report if self._cur_report in keys else keys[0]
        self._cur_report = cur
        idx = keys.index(cur)
        self.rep_combo.current(idx)

    def _render_report(self):
        for w in self.rep_body.winfo_children():
            w.destroy()
        rk = self._cur_report
        if not rk:
            return
        try:
            base = self.state.base_profile()
            eff = self.state.effective()
        except ProfileError as e:
            ttk.Label(self.rep_body, text=str(e), foreground='#a11a1a',
                      wraplength=560).pack(anchor='w')
            return
        rep = eff['отчёты'][rk]
        brep = base['отчёты'].get(rk, {})
        over = self.state._delta.get('отчёты', {}).get(rk)

        hf = ttk.LabelFrame(self.rep_body, padding=6,
                            text='Заголовок файла отчёта')
        hf.pack(fill='x')
        tv = tk.StringVar(value=rep.get('заголовок', ''))
        ent = ttk.Entry(hf, textvariable=tv)
        ent.pack(fill='x', padx=4, pady=2)
        tv.trace_add('write', lambda *a, r=rk, v=tv:
                     self._on_title(rk, v))

        if rep.get('тип') != 'таблица':
            ttk.Label(self.rep_body, foreground='#666', justify='left',
                      wraplength=640, text=(
                          'Этот отчёт — «%s»: его графы задаются масками на '
                          'странице «Графы исходников» (коды_2100, коды_2200), '
                          'а прочие настройки — на странице «JSON-дельта».'
                          % rep.get('тип', '?'))).pack(anchor='w', pady=6)
        else:
            cf = ttk.LabelFrame(self.rep_body, padding=6,
                                text='Колонки отчёта (двойной клик — правка '
                                     'названия, формата, ширины)')
            cf.pack(fill='both', expand=True, pady=4)
            tree = ttk.Treeview(cf, show='headings', height=8,
                                columns=('n', 'name', 'src', 'fmt', 'w'))
            for key, txt, w, anch in (
                    ('n', '№', 34, 'center'), ('name', 'название', 330, 'w'),
                    ('src', 'поле / расчёт', 170, 'w'),
                    ('fmt', 'формат', 110, 'w'), ('w', 'ширина', 60, 'center')):
                tree.heading(key, text=txt)
                tree.column(key, width=w, anchor=anch)
            widths = rep.get('ширины') or []
            for i, col in enumerate(rep.get('колонки', [])):
                src = col.get('поле') or (('расчёт: ' + col['расчёт'])
                                          if col.get('расчёт') else '')
                if col.get('формула'):
                    src = (src + ' +IF') if src else 'IF-формула'
                tree.insert('', 'end', iid=str(i), values=(
                    i + 1, col.get('имя', ''), src, col.get('формат') or '',
                    widths[i] if i < len(widths) else ''))
            tree.pack(fill='both', expand=True)
            tree.bind('<Double-1>', lambda e, r=rk, t=tree:
                      self._edit_column(r, t))
            ttk.Label(cf, foreground='#888', text=(
                'Добавление/удаление колонок — через «JSON-дельта»: '
                'формулы колонок ссылаются на буквы Excel и требуют '
                'пересчёта.')).pack(anchor='w', pady=(4, 0))

            if rep.get('расчёты'):
                ff = ttk.LabelFrame(self.rep_body, padding=6, text=(
                    'Формулы показателей (по-русски; имена полей — из '
                    'профиля)'))
                ff.pack(fill='x', pady=4)
                fields = (set(rep.get('поля', {})) | set(rep.get('расчёты',))
                          | set(rep.get('годовые_поля', {})))
                for calc, spec in rep['расчёты'].items():
                    fr = ttk.Frame(ff)
                    fr.pack(fill='x', pady=2)
                    ttk.Label(fr, text=calc, width=16).pack(side='left')
                    fv = tk.StringVar(value=spec.get('формула', ''))
                    fent = tk.Entry(fr, textvariable=fv)
                    fent.pack(side='left', fill='x', expand=True, padx=4)
                    rv = tk.StringVar(value=(
                        str(spec['округление'])
                        if spec.get('округление') is not None else ''))
                    rent = ttk.Entry(fr, textvariable=rv, width=4,
                                     justify='center')
                    rent.pack(side='left')
                    ttk.Label(fr, text='зн.', foreground='#888').pack(
                        side='left', padx=(2, 8))
                    fv.trace_add('write', lambda *a, r=rk, c=calc, v=fv,
                                 e=fent, fl=fields: self._on_calc(
                                     r, c, v, e, fl, None))
                    rv.trace_add('write', lambda *a, r=rk, c=calc, v=rv,
                                 e=fent, fl=fields, fv=fv: self._on_calc(
                                     r, c, fv, e, fl, v))

        if over:
            ttk.Button(self.rep_body,
                       text='Сбросить изменения этого отчёта (вернуть основу)',
                       command=lambda r=rk: self._reset_report(r)).pack(
                anchor='w', pady=4)

    def _on_title(self, rk, var):
        if self._busy:
            return
        self.state.set_report_title(rk, var.get())
        self._after_edit(mark_dirty_only=True)

    def _on_calc(self, rk, calc, formula_var, entry, known_fields,
                 rounding_var):
        if self._busy:
            return
        txt = formula_var.get()
        entry.configure(background=('#ffffff' if not txt else
                                    ('#ffe9e9' if not self._calc_ok(
                                        txt, known_fields) else '#eaf7ea')))
        rounding = None
        if rounding_var is not None:
            r_txt = rounding_var.get().strip()
            if r_txt:
                try:
                    rounding = int(r_txt)
                except ValueError:
                    entry.configure(background='#ffe9e9')
                    return
        try:
            self.state.set_report_calc(rk, calc, txt, rounding)
            self._after_edit(mark_dirty_only=True)
        except ProfileError:
            pass

    def _calc_ok(self, formula, known_fields):
        try:
            bad = [x for x in formula_variables(formula)
                   if x not in known_fields]
            return not bad
        except FormulaError:
            return False

    def _edit_column(self, rk, tree):
        sel = tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        try:
            eff = self.state.effective()
        except ProfileError:
            return
        rep = eff['отчёты'][rk]
        col = rep['колонки'][idx]
        widths = rep.get('ширины') or []
        dlg = tk.Toplevel(self)
        dlg.title('Колонка №%d — %s' % (idx + 1, rep.get('название', rk)))
        dlg.transient(self.winfo_toplevel())
        dlg.resizable(False, False)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=12)
        frm.pack()
        name_v = tk.StringVar(value=col.get('имя', ''))
        fmt_v = tk.StringVar(value=col.get('формат') or '')
        w_v = tk.StringVar(value=(str(widths[idx])
                                  if idx < len(widths) else ''))
        al_v = tk.StringVar(value=col.get('выравнивание') or '')
        f_v = tk.StringVar(value=col.get('формула') or '')
        rows = [('Название колонки:', name_v, 46, None),
                ('Числовой формат:', fmt_v, 16, None),
                ('Ширина:', w_v, 8, None),
                ('Выравнивание:', al_v, 12, ('', 'left', 'center', 'right')),
                ('Excel-формула (для продвинутых, {строка} = № строки):',
                 f_v, 46, None)]
        for i, (lbl, var, width, combo) in enumerate(rows):
            ttk.Label(frm, text=lbl).grid(row=i, column=0, sticky='w',
                                          pady=3)
            if combo:
                ttk.Combobox(frm, textvariable=var, width=width,
                             values=combo, state='readonly').grid(
                    row=i, column=1, sticky='w')
            else:
                ttk.Entry(frm, textvariable=var, width=width).grid(
                    row=i, column=1, sticky='w')
        btns = ttk.Frame(frm)
        btns.grid(row=len(rows), column=0, columnspan=2, pady=(10, 0))

        def apply():
            patch = {}
            if name_v.get().strip():
                patch['имя'] = name_v.get().strip()
            if fmt_v.get().strip():
                patch['формат'] = fmt_v.get().strip()
            if w_v.get().strip():
                try:
                    patch['ширина'] = float(w_v.get().replace(',', '.'))
                except ValueError:
                    messagebox.showerror('Ширина', 'Ширина — число.',
                                         parent=dlg)
                    return
            if al_v.get():
                patch['выравнивание'] = al_v.get()
            if f_v.get().strip():
                patch['формула'] = f_v.get().strip()
            try:
                self.state.set_report_column(rk, idx, patch)
            except ProfileError as e:
                messagebox.showerror('Колонка', str(e), parent=dlg)
                return
            dlg.destroy()
            self._after_edit()

        ttk.Button(btns, text='Сохранить', command=apply).pack(
            side='left', padx=4)
        ttk.Button(btns, text='Отмена', command=dlg.destroy).pack(
            side='left', padx=4)

    def _reset_report(self, rk):
        self.state.reset_report(rk)
        self._status('Изменения отчёта «%s» сброшены.' % rk)
        self._refresh_all()

    # ---------- JSON ----------

    def _refresh_json_text(self):
        self.json_text.delete('1.0', 'end')
        self.json_text.insert('1.0', self.state.delta_json())

    def _apply_json(self):
        try:
            self.state.set_delta_raw(self.json_text.get('1.0', 'end'))
        except (ProfileError, ValueError) as e:
            messagebox.showerror('JSON', str(e))
            self._status(str(e), bad=True)
            return
        self._status('JSON-дельта применена.', good=True)
        self._refresh_all()

    # ---------- шапка ----------

    def _new_edition(self):
        if self.state.dirty and not messagebox.askyesno(
                'Несохранённые правки',
                'Есть несохранённые правки. Очистить их и начать новую '
                'редакцию?'):
            return
        self.state.start_new('Ф7-2026')
        self._cur_mask = None
        self._refresh_all()
        self._status('Начата новая редакция. Меняйте графы и сохраните '
                     'под новым именем (например, Ф7-2027).')

    def _load_selected(self):
        name = self.file_var.get().strip()
        if not name:
            return
        if not os.path.isfile(os.path.join(self.state.dir, name + '.json')):
            self._status('Такого файла пока нет — он будет создан при '
                         'сохранении.', good=True)
            return
        if self.state.dirty and not messagebox.askyesno(
                'Несохранённые правки',
                'Есть несохранённые правки. Загрузить «%s» без сохранения?'
                % name):
            return
        try:
            self.state.load_file(name)
        except (ProfileError, ValueError) as e:
            messagebox.showerror('Файл редакции', str(e))
            self._status(str(e), bad=True)
            return
        if not self.state.base:
            self.state.start_new('Ф7-2026')   # базу не редактируем: новая правка
            messagebox.showinfo(
                'Базовая редакция',
                '«%s» — базовый (корневой) профиль, его не редактируют:\n'
                'он эталон для всех наследников.\n\nСоздайте наследника: '
                'задайте имя файла (например, Ф7-2027), основу «%s»\n'
                'и меняйте только то, что изменилось в форме.' % (name, name))
            self._cur_mask = None
            self._refresh_all()
            return
        self._cur_mask = None
        self._refresh_all()
        self._status('Загружен «%s» для правки. Основа: %s.'
                     % (name, self.state.base), good=True)

    def _base_changed(self):
        if self._busy:
            return
        try:
            self.state.set_header(self.file_var.get(), self.base_var.get(),
                                  self.desc_var.get())
        except ProfileError as e:
            self._status(str(e), bad=True)
            messagebox.showerror('Основа', str(e))
            self.base_var.set(self.state.base)
            return
        self._after_edit()

    # ---------- общие действия ----------

    def _after_edit(self, mark_dirty_only=False):
        self.state.dirty = True
        self._refresh_summary()
        self._refresh_mask_marks()
        if not mark_dirty_only:
            self._status('Правка записана. Не забудьте «Сохранить редакцию» '
                         'и затем «Проверить профиль на исходниках».')

    def _refresh_mask_marks(self):
        over = self.state._delta.get('исходники', {})
        for iid in self.mask_tree.get_children():
            mask = iid
            vals = list(self.mask_tree.item(mask, 'values'))
            vals[2] = '•' if mask in over else ''
            self.mask_tree.item(mask, values=vals)

    def _refresh_summary(self):
        try:
            diffs = self.state.changed_summary()
        except ProfileError:
            self.summary_lbl.config(text='(основа не выбрана)')
            return
        text = ('Изменений: %d' % len(diffs)) if diffs else 'Изменений нет'
        if diffs:
            text += '\n' + '\n'.join(diffs[:6])
            if len(diffs) > 6:
                text += '\n… и ещё %d (см. JSON-дельта)' % (len(diffs) - 6)
        self.summary_lbl.config(text=text)

    def _check(self):
        try:
            self.state.validate()
        except ProfileError as e:
            self._status(str(e), bad=True)
            messagebox.showerror('Проверка профиля', str(e))
            return
        self._status('Профиль прошёл проверку движком: ссылки, формулы и '
                     'структура в порядке. Можно сохранять.', good=True)

    def _save(self):
        try:
            self.state.set_header(self.file_var.get(), self.base_var.get(),
                                   self.desc_var.get())
        except ProfileError as e:
            self._status(str(e), bad=True)
            messagebox.showerror('Сохранение', str(e))
            return
        name = self.state.name
        if self.state.file_exists() and self.state.loaded_from != name:
            if not messagebox.askyesno(
                    'Перезаписать', 'Файл «%s.json» уже существует в папке '
                    'profiles.\nПерезаписать его?' % name):
                return
        try:
            path = self.state.save()
        except ProfileError as e:
            self._status(str(e), bad=True)
            messagebox.showerror('Сохранение', str(e))
            return
        self._refresh_all()
        self._status('Сохранено: %s\nРедакция добавлена в список и '
                     'активирована. Дальше: «Проверить профиль на '
                     'исходниках».' % path, good=True)
        self.app.log('[РЕДАКТОР] сохранена редакция: %s (основа: %s)'
                     % (name, self.state.base))
        try:
            self.app._load_editions()
            self.app.edition_combo.set(name)
            self.app._activate_edition(name)
        except Exception:
            pass

    def _open_profiles(self):
        try:
            self.app._open_dir(self.state.dir)
        except Exception:
            pass

    def _status(self, text, good=False, bad=False):
        self.status.config(
            text=text, foreground=('#a11a1a' if bad else
                                  ('#0a5d0a' if good else '#333')))

    # при показе вкладки обновим список файлов (могли появиться новые)
    def on_show(self):
        self._busy = True
        try:
            names = [e[0] for e in self._editions()]
            self.file_combo['values'] = names
        finally:
            self._busy = False

    def _on_page_changed(self):
        """При переходе на страницу JSON — показать актуальную дельту."""
        if self._busy:
            return
        try:
            if self.nb.index(self.nb.select()) == 2:
                self._refresh_json_text()
        except Exception:
            pass
