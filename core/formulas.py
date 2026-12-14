# -*- coding: utf-8 -*-
"""Движок формул показателей профиля.

Поддерживаемый язык (безопасное подмножество, никакого eval):
  арифметика:        +  -  *  /   (деление на 0 даёт 0 — как в старой версии)
  сравнения:         =  <>  <  >  <=  >=
  логика:            и  или
  условие:            если <условие> то <выражение> иначе <выражение>
  функции:           окр(x, знаков)   мин(...)   макс(...)
  числа:             1.5   1,5   100
  идентификаторы:    имена показателей из профиля (зно, проф_осмотр, ...)

Пример: "если зно = 0 то 0 иначе проф_осмотр / зно * 100"
"""

import re
from .numbers import parse_number

_TOKEN_RE = re.compile(r"""
    \s*(?:
      (?P<num>\d+(?:[.,]\d+)?)
    | (?P<id>[А-Яа-яЁёA-Za-z_][А-Яа-яЁёA-Za-z0-9_]*)
    | (?P<op><>|<=|>=|[=<>+\-*/(),])
    )""", re.VERBOSE)

_KEYWORDS = {'если', 'то', 'иначе', 'и', 'или', 'окр', 'мин', 'макс'}


def _tokenize(src):
    pos, out = 0, []
    while pos < len(src):
        m = _TOKEN_RE.match(src, pos)
        if not m or m.end() == pos:
            if src[pos:].strip() == '':
                break
            raise FormulaError(f'Непонятный символ в формуле: {src[pos:]!r} (формула: {src})')
        pos = m.end()
        if m.group('num') is not None:
            out.append(('num', parse_number(m.group('num').replace(',', '.'))))
        elif m.group('id') is not None:
            w = m.group('id')
            out.append(('kw', w) if w in _KEYWORDS else ('id', w))
        else:
            out.append(('op', m.group('op')))
    return out


class FormulaError(Exception):
    pass


class _Parser:
    def __init__(self, tokens, ctx, src):
        self.t = tokens
        self.i = 0
        self.ctx = ctx
        self.src = src

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def next(self):
        tok = self.peek()
        self.i += 1
        return tok

    def expect_op(self, op):
        kind, val = self.next()
        if kind != 'op' or val != op:
            raise FormulaError(f'Ожидался "{op}", получен {val!r} (формула: {self.src})')

    def parse(self):
        v = self.expr()
        if self.i != len(self.t):
            raise FormulaError(f'Лишние символы в конце формулы: {self.src}')
        return v

    def expr(self):
        kind, val = self.peek()
        if kind == 'kw' and val == 'если':
            self.next()
            cond = self.or_()
            kind, val = self.next()
            if kind != 'kw' or val != 'то':
                raise FormulaError(f'Ожидалось "то" (формула: {self.src})')
            a = self.expr()
            kind, val = self.next()
            if kind != 'kw' or val != 'иначе':
                raise FormulaError(f'Ожидалось "иначе" (формула: {self.src})')
            b = self.expr()
            return a if cond != 0 else b
        return self.or_()

    def or_(self):
        v = self.and_()
        while self.peek() == ('kw', 'или'):
            self.next()
            b = self.and_()
            v = 1.0 if (v != 0 or b != 0) else 0.0
        return v

    def and_(self):
        v = self.cmp()
        while self.peek() == ('kw', 'и'):
            self.next()
            b = self.cmp()
            v = 1.0 if (v != 0 and b != 0) else 0.0
        return v

    def cmp(self):
        a = self.arith()
        kind, val = self.peek()
        if kind == 'op' and val in ('=', '<>', '<', '>', '<=', '>='):
            self.next()
            b = self.arith()
            return {
                '=': lambda: 1.0 if a == b else 0.0,
                '<>': lambda: 1.0 if a != b else 0.0,
                '<': lambda: 1.0 if a < b else 0.0,
                '>': lambda: 1.0 if a > b else 0.0,
                '<=': lambda: 1.0 if a <= b else 0.0,
                '>=': lambda: 1.0 if a >= b else 0.0,
            }[val]()
        return a

    def arith(self):
        v = self.term()
        while True:
            kind, val = self.peek()
            if kind == 'op' and val in ('+', '-'):
                self.next()
                b = self.term()
                v = v + b if val == '+' else v - b
            else:
                return v

    def term(self):
        v = self.unary()
        while True:
            kind, val = self.peek()
            if kind == 'op' and val in ('*', '/'):
                self.next()
                b = self.unary()
                if val == '*':
                    v = v * b
                else:
                    # деление на ноль даёт 0 — семантика старой версии (inf -> 0)
                    v = v / b if b != 0 else 0.0
            else:
                return v

    def unary(self):
        kind, val = self.peek()
        if kind == 'op' and val == '-':
            self.next()
            return -self.unary()
        return self.atom()

    def atom(self):
        kind, val = self.next()
        if kind == 'num':
            return val
        if kind == 'id':
            if val not in self.ctx:
                raise FormulaError(f'Неизвестный показатель "{val}" (формула: {self.src})')
            return float(self.ctx[val])
        if kind == 'kw' and val in ('окр', 'мин', 'макс'):
            self.expect_op('(')
            args = [self.expr()]
            while self.peek() == ('op', ','):
                self.next()
                args.append(self.expr())
            self.expect_op(')')
            if val == 'окр':
                if len(args) != 2:
                    raise FormulaError('окр(x, знаков) требует два аргумента')
                return float(round(args[0], int(args[1])))
            if val == 'мин':
                return float(min(args))
            return float(max(args))
        if kind == 'op' and val == '(':
            v = self.expr()
            self.expect_op(')')
            return v
        raise FormulaError(f'Неожиданный элемент {val!r} (формула: {self.src})')


def evaluate_formula(src, context):
    """Вычислить формулу профиля. context: dict имя_показателя -> число."""
    context = {k: float(v) for k, v in context.items()}
    tokens = _tokenize(src)
    if not tokens:
        raise FormulaError('Пустая формула')
    return _Parser(tokens, context, src).parse()


def formula_variables(src):
    """Имена показателей, на которые ссылается формула (для валидации профиля)."""
    out, pos = set(), 0
    while pos < len(src):
        m = _TOKEN_RE.match(src, pos)
        if not m or m.end() == pos:
            if src[pos:].strip() == '':
                break
            raise FormulaError(f'Непонятный символ в формуле: {src[pos:]!r}')
        pos = m.end()
        if m.group('id') is not None and m.group('id') not in _KEYWORDS:
            out.add(m.group('id'))
    return out
