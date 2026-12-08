# -*- coding: utf-8 -*-
"""Крошечный вычислитель формул листа openpyxl (для скриншотов «как в Excel»).

Поддерживает то, что встречается в наших книгах: ссылки на ячейки (в т.ч. с $),
диапазоны, арифметику + - * / ^, скобки и функции SUM/СУММ, SUMPRODUCT/
СУММПРОИЗВ, MIN/МИН, MAX/МАКС, AVERAGE/СРЗНАЧ, ABS, ROUND, COUNT. Функции
вкладываются друг в друга и участвуют в выражениях вида
=0,7*MIN(B5:E5)+0,3*MAX(B5:E5). Имена функций пишем в формате OOXML (английские) —
так книга гарантированно открывается без #ИМЯ?.
"""
import re

from openpyxl.utils import column_index_from_string, range_boundaries

RANGE = re.compile(r'^\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+$')
CALL = re.compile(r'([A-Za-zА-Яа-яЁё_]+)\s*\(([^()]*)\)')
REF = re.compile(r'\$?([A-Za-z]{1,3})\$?(\d+)')

_FUN = {
    'SUM': lambda v: sum(v),
    'AVERAGE': lambda v: sum(v) / len(v) if v else 0,
    'MIN': lambda v: min(v) if v else 0,
    'MAX': lambda v: max(v) if v else 0,
    'COUNT': lambda v: len(v),
}
_ALIAS = {'СУММ': 'SUM', 'СРЗНАЧ': 'AVERAGE', 'МИН': 'MIN', 'МАКС': 'MAX',
          'СУММПРОИЗВ': 'SUMPRODUCT', 'ABS': 'ABS', 'ОКРЛГ': 'ROUND'}


def _rc(ref):
    return int(ref[1]), column_index_from_string(ref[0].upper())


def _match(needle, values):
    """Номер (1-го) элемента диапазона, равного needle — как MATCH(...,0)."""
    for i, v in enumerate(values):
        if v is not None and abs(float(v) - float(needle)) < 1e-9:
            return i + 1
    return 0


def _split_args(s):
    """Разбор списка аргументов с учётом вложенных скобок и ;/,"""
    out, depth, cur = [], 0, ''
    for ch in s:
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        if ch in ',;' and depth == 0:
            out.append(cur)
            cur = ''
        else:
            cur += ch
    if cur.strip():
        out.append(cur)
    return [a.strip() for a in out if a.strip()]


class SheetCalc:
    def __init__(self, ws):
        self.ws = ws
        self.cache = {}
        self.busy = set()

    def raw(self, r, c):
        return self.ws.cell(row=r, column=c).value

    def value(self, r, c):
        key = (r, c)
        if key in self.cache:
            return self.cache[key]
        if key in self.busy:                       # циклическая ссылка
            return None
        self.busy.add(key)
        v = self.raw(r, c)
        if isinstance(v, str) and v.startswith('='):
            try:
                v = self.eval(v[1:])
            except Exception:
                v = None
        self.busy.discard(key)
        self.cache[key] = v
        return v

    # ------------------------------------------------------------------ ядро
    def eval(self, expr):
        expr = expr.replace('\n', ' ')
        guard = 0
        while CALL.search(expr) and guard < 40:
            guard += 1
            m = CALL.search(expr)
            name = _ALIAS.get(m.group(1).upper(), m.group(1).upper())
            val = self._apply(name, _split_args(m.group(2)))
            expr = expr[:m.start()] + repr(val) + expr[m.end():]
        return self._scalar(expr)

    def _flatten(self, arg):
        """Аргумент → список чисел (если диапазон) либо одно число."""
        if RANGE.match(arg):
            c1, r1, c2, r2 = range_boundaries(arg.replace('$', ''))
            return [self.value(r, c) or 0
                    for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        return [self._scalar(arg) or 0]

    def _apply(self, name, args):
        if name == 'SUMPRODUCT':
            a, b = self._flatten(args[0]), self._flatten(args[1])
            return sum((x or 0) * (y or 0) for x, y in zip(a, b))
        if name == 'ABS':
            return abs(self._scalar(args[0]) or 0)
        if name == 'INDEX':
            vals = self._flatten(args[0])
            k = int(round(self._scalar(args[1]) or 0))
            return vals[k - 1] if 1 <= k <= len(vals) else None
        if name == 'MATCH':
            needle = self._scalar(args[0])
            return _match(needle, self._flatten(args[1]))
        if name == 'ROUND':
            nd = int(args[1]) if len(args) > 1 else 0
            return round(self._scalar(args[0]) or 0, nd)
        if name in _FUN:
            vals = []
            for a in args:
                vals.extend(self._flatten(a))
            return _FUN[name](vals)
        raise ValueError('неизвестная функция: %s' % name)

    def _scalar(self, s):
        s = (s or '').strip()
        if not s:
            return 0
        s = s.replace(',', '.')
        s = REF.sub(lambda m: repr(self.value(*_rc(m.groups())) or 0), s)
        s = s.replace('^', '**')
        try:
            return eval(s, {'__builtins__': {}}, {})
        except Exception:
            return None

    # -------------------------------------------------------------- представление
    def text(self, r, c, nd=4):
        v = self.value(r, c)
        if v is None:
            return ''
        if isinstance(v, str):
            return v.strip()
        if isinstance(v, float):
            if abs(v - round(v)) < 1e-9 and abs(v) < 1e12:
                return str(int(round(v)))
            return f'{v:.{nd}f}'.rstrip('0').rstrip('.').replace('.', ',')
        return str(v)
