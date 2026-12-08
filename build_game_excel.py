# -*- coding: utf-8 -*-
"""Книга Excel для УСР по теме 4 «Модели теории игр» (задания 4.6, вариант в, и 4.11).

Раскладка листов зафиксирована в словаре L; все вычисляемые ячейки — живые
формулы: прибыль строится как p·MIN(x,спрос) + q·(x − MIN(x,спрос)) − d·x,
затраты запаса — c1·MAX(0, потребность − запас) + c2·MAX(0, запас − потребность),
критерии — через MAX/MIN/AVERAGE/SUMPRODUCT/MATCH/INDEX. Имена функций
английские (формат OOXML). Значения для скриншотов и контроль против
независимого расчёта solve_game.py пересчитывает xlcalc.SheetCalc.

Запуск:  python build_game_excel.py   →  outputs/…xlsx
"""
import json
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, 'outputs',
                   'Эконометрика УСР 4 (Пась А.М.) — задания 4.6, 4.11.xlsx')
D = json.load(open('/tmp/game_results.json'))
P6, P11 = D['t46']['data'], D['t411']['data']
G6, G11 = D['t46'], D['t411']

STATE = ['повышенный', 'средний', 'пониженный']
LEVEL_KEY = ['a', 'b', 'c']
ALPHA = P6['alpha']

GRAY = PatternFill('solid', fgColor='F2F2F2')
BLUE = PatternFill('solid', fgColor='DDEBF7')
GOLD = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='808080')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

L = {}                                     # карта раскладки для скриншотов


def put(ws, r, c, v, *, fmt=None, align='right', bold=False, fill=None, box=False):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = Font(name='Calibri', size=11, bold=bold)
    cell.alignment = Alignment(horizontal=align, vertical='center')
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if box:
        cell.border = BOX
    return cell


def head(ws, r, labels, c0=1, fill=GRAY):
    for j, h in enumerate(labels):
        if h:
            put(ws, r, c0 + j, h, align='center', bold=True, fill=fill, box=True)


def label(ws, r, text, span=1, bold=False):
    put(ws, r, 1, text, align='left', bold=bold)
    if span > 1:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=span)


def widths(ws, w):
    for i, x in enumerate(w, start=1):
        ws.column_dimensions[get_column_letter(i)].width = x


def letter(n):
    return get_column_letter(n)


# ------------------------------------------------------------------- лист 4.6 --
# данные: A вид, B d, C p, D q, E a, F b, G c  (строки 5..7)
# матрица: A стратегия, B вид, C выпуск, D..F прибыль, G min, H max, I средн., J Гурвич
def sheet_46(wb):
    ws = wb.active
    ws.title = '4.6'
    widths(ws, [15, 9, 12, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11])
    label(ws, 1, 'Задача 4.6 (вариант в). Выпуск сезонной продукции — игра с природой',
          span=8, bold=True)

    label(ws, 3, 'Исходные данные (табл. 4.2, вариант «в»)', span=5, bold=True)
    head(ws, 4, ['Вид', 'себестоим. d', 'цена сезона p', 'цена уценки q',
                 'спрос a', 'спрос b', 'спрос c'])
    for k in range(3):
        r = 5 + k
        put(ws, r, 1, 'П%d' % (k + 1), align='center', bold=True, box=True)
        for j, v in enumerate([P6['d'][k], P6['p'][k], P6['q'][k]]):
            put(ws, r, 2 + j, v, fmt='0.0', box=True, fill=BLUE)
        for j, key in enumerate(LEVEL_KEY):
            put(ws, r, 5 + j, P6['vol'][key][k], fmt='0', box=True, fill=BLUE)
    label(ws, 8, 'Цены — ден. ед., объёмы — тыс. ед. Продукция, не проданная в '
                 'сезоне, реализуется после его конца по цене q < p; себестоимость '
                 'всего выпущенного объёма — d за единицу.', span=12)
    put(ws, 9, 10, 'α Гурвича =', align='right', bold=True)
    put(ws, 9, 11, ALPHA, fmt='0.0', fill=GOLD, box=True)

    r0 = 10
    label(ws, r0 - 1, 'Платёжная матрица прибыли a(i,j), тыс. ден. ед.: '
                      'столбцы — состояние природы, «Гурвич» = α·min + (1−α)·max',
          span=9, bold=True)
    head(ws, r0, ['Стратегия', 'вид', 'выпуск x', 'спрос a', 'спрос b',
                  'спрос c', 'min', 'max', 'среднее', 'Гурвич'])
    strategies = []
    for k in range(3):                       # вид продукции
        for j, key in enumerate(LEVEL_KEY):  # уровень выпуска = a, b, c
            i = len(strategies)
            r = r0 + 1 + i
            pr = 5 + k                       # строка данных вида
            x = P6['vol'][key][k]
            put(ws, r, 1, 'A%d' % (i + 1), align='center', bold=True, box=True)
            put(ws, r, 2, 'П%d' % (k + 1), align='center', box=True)
            put(ws, r, 3, x, fmt='0', box=True)
            for s in range(3):
                dc = letter(5 + s)           # столбец спроса в данных
                mn = 'MIN($C%d,%s$%d)' % (r, dc, pr)
                f = ('=$C${pr}*{mn}+$D${pr}*($C{r}-{mn})-$B${pr}*$C{r}'
                     ).format(pr=pr, mn=mn, r=r)
                put(ws, r, 4 + s, f, fmt='0.00', box=True)
            put(ws, r, 7, '=MIN(D%d:F%d)' % (r, r), fmt='0.00', box=True)
            put(ws, r, 8, '=MAX(D%d:F%d)' % (r, r), fmt='0.00', box=True)
            put(ws, r, 9, '=AVERAGE(D%d:F%d)' % (r, r), fmt='0.000', box=True)
            put(ws, r, 10, '=$K$9*G%d+(1-$K$9)*H%d' % (r, r), fmt='0.000', box=True)
            strategies.append(dict(i=i + 1, prod=k + 1, level=key, x=x, row=r))
    last = r0 + len(strategies)

    cmax = last + 1                           # служебная строка: max по столбцам
    put(ws, cmax, 1, 'max по столбцу', align='left', bold=True, box=True)
    for c in (4, 5, 6):
        col = letter(c)
        put(ws, cmax, c, '=MAX(%s%d:%s%d)' % (col, r0 + 1, col, last), fmt='0.00',
            box=True, fill=BLUE)

    rc = last + 3                             # 22
    label(ws, rc, 'α = max min a(i,j) — нижняя чистая цена (критерий Вальда)', span=3)
    put(ws, rc, 4, '=MAX(G%d:G%d)' % (r0 + 1, last), fmt='0.00', fill=GOLD, box=True)
    label(ws, rc + 1, 'β = min max a(i,j) — верхняя чистая цена', span=3)
    put(ws, rc + 1, 4, '=MIN(D%d:F%d)' % (cmax, cmax), fmt='0.00', fill=GOLD, box=True)
    label(ws, rc + 2, 'α − β (нуль ⇒ игра имеет седловую точку)', span=3)
    put(ws, rc + 2, 4, '=D%d-D%d' % (rc, rc + 1), fmt='0.00', box=True)
    label(ws, rc + 3, 'номер стратегии максимина', span=3)
    put(ws, rc + 3, 4, '=MATCH(MAX(G%d:G%d),G%d:G%d,0)' % (r0 + 1, last, r0 + 1, last),
        fmt='0', fill=GOLD, box=True)
    label(ws, rc + 4, 'номер состояния природы, отвечающего β', span=3)
    put(ws, rc + 4, 4, '=MATCH(MIN(D%d:F%d),D%d:F%d,0)'
        % (cmax, cmax, cmax, cmax), fmt='0', box=True)

    rr = rc + 6                               # 27
    label(ws, rr, 'Матрица рисков r(i,j) = max по столбцу a(i,j) − a(i,j)', span=6,
          bold=True)
    head(ws, rr + 1, ['Стратегия', 'r(i,1)', 'r(i,2)', 'r(i,3)', 'max риска',
                      'номер'])
    for st in strategies:
        row = rr + 2 + st['i'] - 1
        src = st['row']
        put(ws, row, 1, 'A%d' % st['i'], align='center', bold=True, box=True)
        for s in range(3):
            col = letter(4 + s)
            put(ws, row, 2 + s, '=MAX(%s$%d:%s$%d)-%s%d'
                % (col, r0 + 1, col, last, col, src), fmt='0.00', box=True)
        put(ws, row, 5, '=MAX(B%d:D%d)' % (row, row), fmt='0.00', box=True)
        put(ws, row, 6, st['i'], fmt='0', align='center', box=True)
    rend = rr + 1 + len(strategies)           # 37
    label(ws, rend + 1, 'R = min max r(i,j) — минимаксный риск (критерий Сэвиджа)',
          span=4)
    put(ws, rend + 1, 5, '=MIN(E%d:E%d)' % (rr + 2, rend), fmt='0.00', fill=GOLD,
        box=True)
    put(ws, rend + 1, 6, '=MATCH(MIN(E%d:E%d),E%d:E%d,0)' % (rr + 2, rend, rr + 2, rend),
        fmt='0', fill=GOLD, align='center', box=True)

    # ------------------------------------ разбор по видам продукции (3 матрицы)
    rp = rend + 3
    label(ws, rp, 'Раздельный анализ по видам продукции: для каждого вида — своя '
                  'матрица 3×3, свои значения критериев и свой объём выпуска',
          span=12, bold=True)
    blocks = {}
    rcur = rp + 2
    for k in range(3):
        pr = 5 + k
        head(ws, rcur, ['Стратегия', 'выпуск x', 'a(i,1)', 'a(i,2)', 'a(i,3)',
                        'min', 'max', 'среднее', 'Гурвич', 'r(i,1)', 'r(i,2)',
                        'r(i,3)', 'max риска'])
        r1, r3 = rcur + 1, rcur + 3
        for j in range(3):
            i = 3 * k + j
            r = rcur + 1 + j
            x = P6['vol'][LEVEL_KEY[j]][k]
            put(ws, r, 1, 'A%d' % (i + 1), align='center', bold=True, box=True)
            put(ws, r, 2, x, fmt='0', box=True)
            for q in range(3):
                dc = letter(5 + q)                    # столбец спроса в данных
                mn = 'MIN($B%d,%s$%d)' % (r, dc, pr)
                f = ('=$C${pr}*{mn}+$D${pr}*($B{r}-{mn})-$B${pr}*$B{r}'
                     ).format(pr=pr, mn=mn, r=r)
                put(ws, r, 3 + q, f, fmt='0.00', box=True)
            put(ws, r, 6, '=MIN(C%d:E%d)' % (r, r), fmt='0.00', box=True)
            put(ws, r, 7, '=MAX(C%d:E%d)' % (r, r), fmt='0.00', box=True)
            put(ws, r, 8, '=AVERAGE(C%d:E%d)' % (r, r), fmt='0.000', box=True)
            put(ws, r, 9, '=$K$9*F%d+(1-$K$9)*G%d' % (r, r), fmt='0.000', box=True)
            for q in range(3):                        # риски по каждому столбцу
                dc = letter(3 + q)
                put(ws, r, 10 + q, '=MAX(%s$%d:%s$%d)-%s%d'
                    % (dc, r1, dc, r3, dc, r), fmt='0.00', box=True)
            put(ws, r, 13, '=MAX(J%d:L%d)' % (r, r), fmt='0.00', box=True)
        res = rcur + 5
        for t, (cname, fname, direction) in enumerate([
                ('Вальд (максимин)', 'F', 'MAX'), ('Сэвидж (минимакс риска)', 'M', 'MIN'),
                ('Гурвич (α = 0,7)', 'I', 'MAX'), ('Лаплас (среднее)', 'H', 'MAX')]):
            r = res + t
            label(ws, r, 'П%d: %s' % (k + 1, cname), span=2)
            put(ws, r, 3, 'критерий', align='center')
            put(ws, r, 4, '=%s(%s$%d:%s$%d)' % (direction, fname, r1, fname, r3),
                fmt='0.000', box=True, fill=GOLD)
            put(ws, r, 5, 'объём', align='center')
            put(ws, r, 6, '=INDEX($B$%d:$B$%d,MATCH(%s(%s$%d:%s$%d),%s$%d:%s$%d,0))'
                % (r1, r3, direction, fname, r1, fname, r3, fname, r1, fname, r3),
                fmt='0', box=True, fill=GOLD)
            put(ws, r, 7, 'тыс. ед.', align='left')
        blocks[k + 1] = dict(head=rcur, r1=r1, r3=r3, res=res)
        rcur = res + 6
    label(ws, rcur - 1, 'По каждому виду выбирается объём выпуска, доставляющий '
                        'экстремум соответствующего критерия', span=12)

    ws.freeze_panes = 'A%d' % (r0 + 1)
    L['46'] = dict(d0=5, r0=r0, first=r0 + 1, last=last, cmax=cmax,
                   strategies=strategies, rc=rc, rr=rr, rend=rend,
                   risk_first=rr + 2, rp=rp, blocks=blocks, rlast46=rcur)
    return ws


# ------------------------------------------------------------------ лист 4.11 --
# данные: строка 5 — потребности b1..b4 (B..E), строка 6 — вероятности q (B..E),
# F7 — c1, F8 — c2, F9 — α; матрица: A стратегия, B запас, C..F затраты, G max,
# H min, I среднее, J Гурвич, K Байес
def sheet_411(wb):
    ws = wb.create_sheet('4.11')
    widths(ws, [24, 10, 10, 10, 10, 10, 10, 11, 11, 11, 11])
    label(ws, 1, 'Задача 4.11 (вариант в). Оптимальный уровень запаса сырья',
          span=7, bold=True)

    label(ws, 3, 'Исходные данные (табл. 4.7, вариант «в»)', span=5, bold=True)
    head(ws, 4, ['Состояние природы', 'b1', 'b2', 'b3', 'b4'])
    put(ws, 5, 1, 'потребление, ед.', align='left', box=True)
    for j, v in enumerate(P11['b']):
        put(ws, 5, 2 + j, v, fmt='0', align='center', box=True, fill=BLUE)
    put(ws, 6, 1, 'вероятность q(j)', align='left', box=True)
    for j, v in enumerate(P11['q']):
        put(ws, 6, 2 + j, v, fmt='0.00', align='center', box=True, fill=BLUE)
    put(ws, 6, 6, '=SUM(B6:E6)', fmt='0.00', box=True)
    put(ws, 6, 7, 'Σ q = 1', align='left')
    put(ws, 7, 1, 'дефицит c1, ден. ед./ед.', align='left', box=True)
    put(ws, 7, 6, P11['c1'], fmt='0', box=True, fill=BLUE)
    put(ws, 8, 1, 'хранение c2, ден. ед./ед.', align='left', box=True)
    put(ws, 8, 6, P11['c2'], fmt='0', box=True, fill=BLUE)
    put(ws, 9, 1, 'коэффициент пессимизма α', align='left', box=True)
    put(ws, 9, 6, P11['alpha'], fmt='0.0', box=True, fill=GOLD)

    r0 = 11
    label(ws, r0 - 1, 'Матрица суммарных затрат C(i,j), ден. ед.: столбцы — '
                      'состояния природы b1…b4', span=9, bold=True)
    head(ws, r0, ['Запас A(i)', 'запас x', 'b1', 'b2', 'b3', 'b4', 'max', 'min',
                  'Лаплас', 'Гурвич', 'Байес'])
    rows = []
    for i, bi in enumerate(P11['b']):
        r = r0 + 1 + i
        put(ws, r, 1, 'A%d' % (i + 1), align='center', bold=True, box=True)
        put(ws, r, 2, bi, fmt='0', box=True)
        for j in range(4):
            bj = letter(2 + j)               # столбец потребности в данных
            f = ('=$F$7*MAX(0,{b}$5-$B{r})+$F$8*MAX(0,$B{r}-{b}$5)'
                 .format(b=bj, r=r))
            put(ws, r, 3 + j, f, fmt='0', box=True)
        put(ws, r, 7, '=MAX(C%d:F%d)' % (r, r), fmt='0', box=True)
        put(ws, r, 8, '=MIN(C%d:F%d)' % (r, r), fmt='0', box=True)
        put(ws, r, 9, '=AVERAGE(C%d:F%d)' % (r, r), fmt='0.000', box=True)
        put(ws, r, 10, '=$F$9*G%d+(1-$F$9)*H%d' % (r, r), fmt='0.000', box=True)
        put(ws, r, 11, '=SUMPRODUCT(C%d:F%d,$B$6:$E$6)' % (r, r), fmt='0.000', box=True)
        rows.append(r)
    last = rows[-1]

    rv = last + 2                             # 17
    label(ws, rv, 'минимум по критерию (оптимальное значение)', span=6, bold=True)
    head(ws, rv, ['Вальд', 'min из min', 'Лаплас', 'Гурвич', 'Байес'], c0=7,
         fill=GRAY)
    for k, col in enumerate(['G', 'H', 'I', 'J', 'K']):
        put(ws, rv + 1, 7 + k, '=MIN(%s%d:%s%d)' % (col, r0 + 1, col, last),
            fmt='0.000', box=True, fill=GOLD)
    label(ws, rv + 2, 'номер оптимальной стратегии (критерий Байеса)', span=3)
    put(ws, rv + 2, 4, '=MATCH(MIN(K%d:K%d),K%d:K%d,0)' % (r0 + 1, last, r0 + 1, last),
        fmt='0', box=True, fill=GOLD, align='center')
    label(ws, rv + 3, 'оптимальный уровень запаса, ед.', span=3)
    put(ws, rv + 3, 4, '=INDEX($B$%d:$B$%d,MATCH(MIN(K%d:K%d),K%d:K%d,0))'
        % (r0 + 1, last, r0 + 1, last, r0 + 1, last), fmt='0', box=True, fill=GOLD,
        align='center')
    label(ws, rv + 4, 'минимальные ожидаемые затраты, ден. ед.', span=3)
    put(ws, rv + 4, 4, '=MIN(K%d:K%d)' % (r0 + 1, last), fmt='0.000', box=True,
        fill=GOLD, align='center')

    rr = rv + 6                               # 23
    label(ws, rr, 'Матрица рисков r(i,j) = C(i,j) − min по столбцу', span=6, bold=True)
    head(ws, rr + 1, ['Запас A(i)', 'запас x', 'b1', 'b2', 'b3', 'b4',
                      'max риска'])
    for k, bi in enumerate(P11['b']):
        r = rr + 2 + k
        src = rows[k]
        put(ws, r, 1, 'A%d' % (k + 1), align='center', bold=True, box=True)
        put(ws, r, 2, bi, fmt='0', box=True)
        for j in range(4):
            col = letter(3 + j)              # столбец затрат в матрице
            put(ws, r, 3 + j, '=%s%d-MIN(%s$%d:%s$%d)'
                % (col, src, col, r0 + 1, col, last), fmt='0', box=True)
        put(ws, r, 7, '=MAX(C%d:F%d)' % (r, r), fmt='0', box=True)
    rend = rr + 1 + len(P11['b'])             # 27
    label(ws, rend + 1, 'R = min max r(i,j) — критерий Сэвиджа', span=3)
    put(ws, rend + 1, 4, '=MIN(G%d:G%d)' % (rr + 2, rend), fmt='0', box=True,
        fill=GOLD, align='center')

    rn = rend + 3                             # 30
    label(ws, rn, 'Контроль правилом статьи: F(b) ≥ c1/(c1 + c2)', span=6, bold=True)
    head(ws, rn + 1, ['запас b(i)', 'F(b)', 'порог', 'превышение', 'принят'])
    for k, bi in enumerate(P11['b']):
        r = rn + 2 + k
        put(ws, r, 1, bi, fmt='0', align='center', box=True)
        put(ws, r, 2, '=SUM($B$6:%s$6)' % letter(2 + k), fmt='0.00', box=True)
        put(ws, r, 3, '=$F$7/($F$7+$F$8)', fmt='0.00', box=True)
        put(ws, r, 4, '=B%d-C%d' % (r, r), fmt='0.00', box=True)
        put(ws, r, 5, '=(B%d>=C%d)*1' % (r, r), fmt='0', align='center', box=True)
    rlast = rn + 1 + len(P11['b'])
    label(ws, rlast + 1, 'номер запаса по правилу статьи', span=3)
    put(ws, rlast + 1, 4, '=MATCH(1,E%d:E%d,0)' % (rn + 2, rlast), fmt='0',
        box=True, fill=GOLD, align='center')
    label(ws, rlast + 2, 'правило статьи: первый уровень запаса, для которого '
                         'F(b) ≥ c1/(c1 + c2)', span=5)

    ws.freeze_panes = 'A%d' % (r0 + 1)
    L['411'] = dict(r0=r0, rows=rows, last=last, rv=rv, rr=rr, rend=rend, rn=rn,
                    rlast=rlast)
    return ws


# --------------------------------------------------------------- лист «ПРОВЕРКА»
def sheet_check(wb):
    """Значения формул книги против независимого расчёта solve_game.py."""
    from xlcalc import SheetCalc
    ws = wb.create_sheet('ПРОВЕРКА')
    widths(ws, [46, 14, 14, 14])
    label(ws, 1, 'Контроль: формулы книги против независимого расчёта', span=4,
          bold=True)
    k6, k11 = L['46'], L['411']
    s6, s11 = SheetCalc(wb['4.6']), SheetCalc(wb['4.11'])
    head(ws, 3, ['величина', 'формула книги', 'расчёт', '|разность|'])
    st = k6['strategies']
    checks = [
        ('a(1,1): П1, выпуск 17, спрос a', s6.value(st[0]['row'], 4), G6['matrix'][0][0]),
        ('a(1,3): П1, выпуск 17, спрос c', s6.value(st[0]['row'], 6), G6['matrix'][0][2]),
        ('a(4,2): П2, выпуск 18, спрос b', s6.value(st[3]['row'], 5), G6['matrix'][3][1]),
        ('a(7,3): П3, выпуск 29, спрос c', s6.value(st[6]['row'], 6), G6['matrix'][6][2]),
        ('α = max min a(i,j)', s6.value(k6['rc'], 4), G6['saddle']['alpha']),
        ('β = min max a(i,j)', s6.value(k6['rc'] + 1, 4), G6['saddle']['beta']),
        ('номер стратегии максимина', s6.value(k6['rc'] + 3, 4),
         G6['crit']['wald_best'][0] + 1),
        ('R = min max r(i,j) (Сэвидж)', s6.value(k6['rend'] + 1, 5),
         min(G6['crit']['savage'])),
        ('номер стратегии Сэвиджа', s6.value(k6['rend'] + 1, 6),
         G6['crit']['savage_best'][0] + 1),
        ('Гурвич для A1', s6.value(st[0]['row'], 10), G6['crit']['hurwicz'][0]),
        ('C(1,4): запас 8, потребность 11', s11.value(k11['rows'][0], 6),
         G11['cost'][0][3]),
        ('C(4,1): запас 11, потребность 8', s11.value(k11['rows'][3], 3),
         G11['cost'][3][0]),
        ('Вальд (min из max затрат)', s11.value(k11['rv'] + 1, 7),
         min(G11['crit']['wald'])),
        ('Лаплас (min средних затрат)', s11.value(k11['rv'] + 1, 9),
         min(G11['crit']['laplace'])),
        ('Гурвич (min)', s11.value(k11['rv'] + 1, 10), min(G11['crit']['hurwicz'])),
        ('Байес (min ожидаемых затрат)', s11.value(k11['rv'] + 1, 11),
         min(G11['crit']['bayes'])),
        ('номер стратегии по Байесу', s11.value(k11['rv'] + 2, 4),
         G11['crit']['bayes_best'][0] + 1),
        ('оптимальный запас, ед.', s11.value(k11['rv'] + 3, 4),
         P11['b'][G11['crit']['bayes_best'][0]]),
        ('минимаксный риск Сэвиджа', s11.value(k11['rend'] + 1, 4),
         min(G11['crit']['savage'])),
        ('порог c1/(c1+c2)', s11.value(k11['rn'] + 2, 3), G11['ratio']),
        ('первый запас выше порога (правило статьи)', s11.value(k11['rlast'] + 1, 4),
         G11['newsvendor'] + 1),
    ]
    for t, (name, a, b) in enumerate(checks):
        r = 4 + t
        put(ws, r, 1, name, align='left', box=True)
        put(ws, r, 2, round(a, 6) if isinstance(a, (int, float)) else a,
            fmt='0.000000', box=True)
        put(ws, r, 3, round(b, 6), fmt='0.000000', box=True)
        put(ws, r, 4, '=ABS(B%d-C%d)' % (r, r), fmt='0.000000', box=True)
    rmax = 4 + len(checks) + 1
    label(ws, rmax, 'максимальное расхождение (должно быть 0)', span=3, bold=True)
    put(ws, rmax, 4, '=MAX(D4:D%d)' % (3 + len(checks)), fmt='0.000000', fill=GOLD,
        box=True)
    L['check'] = dict(first=4, last=3 + len(checks), rmax=rmax)
    return ws


def main():
    wb = Workbook()
    sheet_46(wb)
    sheet_411(wb)
    sheet_check(wb)
    for ws in wb:
        ws.sheet_view.showGridLines = False
    wb.properties.title = 'УСР тема 4 — модели теории игр (задания 4.6, 4.11)'
    wb.properties.creator = 'Пась А.М., 24ИТ-3'
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)

    # ------------------------------------------------------------ самоконтроль
    from xlcalc import SheetCalc
    ws = wb['ПРОВЕРКА']
    sc = SheetCalc(ws)
    bad = []
    for r in range(L['check']['first'], L['check']['last'] + 1):
        d = sc.value(r, 4)
        if d is None or abs(d) > 1e-6:
            bad.append((ws.cell(row=r, column=1).value, sc.value(r, 2),
                        sc.value(r, 3), d))
    print('saved', OUT)
    print('проверок:', L['check']['last'] - L['check']['first'] + 1,
          '| расхождений:', len(bad))
    for b in bad:
        print('  РАСХОЖДЕНИЕ', b)
    assert not bad, 'формулы книги не совпадают с расчётом'
    print('макс. расхождение:', sc.text(L['check']['rmax'], 4, 6))


if __name__ == '__main__':
    main()
