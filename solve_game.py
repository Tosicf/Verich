# -*- coding: utf-8 -*-
"""Расчёт УСР по теме 4 «Модели теории игр»: задачи 4.6 (вариант в) и 4.11.

Обе задачи — игры с природой (матрица выигрышей/затрат, вероятности состояний
природы заданы только в 4.11). Числа взяты из табл. 4.2 и 4.7 сборника
ЭиЭММиМ (с. 112 и 118), столбец «в»; проверка координатами строк/столбцов
таблиц — pdfplumber, сумма вероятностей q = 1.

Результат — /tmp/game_results.json (используют build_game_excel.py,
make_game_screenshots.py, make_game_charts.py, build_game_report.py).
"""
import json

# ----------------------------------------------------------------- исходные данные
# 4.6: вид продукции -> себестоимость d, цена p, цена после уценки q,
#      объёмы реализации при повышенном a / среднем b / пониженном c спросе (тыс. ед.)
P6 = dict(
    d=[2.2, 1.6, 3.4],
    p=[3.7, 2.4, 4.5],
    q=[3.2, 1.6, 3.2],
    vol={'a': [17.0, 18.0, 29.0], 'b': [12.0, 9.0, 17.0], 'c': [6.0, 4.0, 8.0]},
    states=['повышенный спрос', 'средний спрос', 'пониженный спрос'],
    alpha=0.7,                      # из табл. 4.7, тот же вариант «в»
)
# 4.11: уровни запаса сырья b1..b4 (ед.), доплата за дефицит c1, цена хранения c2,
#       вероятности состояний природы q1..q4
P11 = dict(
    b=[8.0, 9.0, 10.0, 11.0],
    c1=7.0, c2=3.0,
    q=[0.2, 0.25, 0.4, 0.15],
    alpha=0.7,
)


def money(x, nd=3):
    return round(x, nd)


# ------------------------------------------------------------------ 4.6: матрица
def profit(prod, volume, demand):
    """Прибыль (тыс. ден. ед.): часть ушла по цене p, остаток — по q, всё по d."""
    d, p, q = P6['d'][prod], P6['p'][prod], P6['q'][prod]
    sold = min(volume, demand)
    return p * sold + q * (volume - sold) - d * volume


def build_46():
    order = ['a', 'b', 'c']          # уровень выпуска = уровень спроса
    names, rows = [], []
    for prod in range(3):
        for k in order:
            vol = P6['vol'][k][prod]
            names.append(dict(prod=prod + 1, level=k, volume=vol))
            rows.append([profit(prod, vol, P6['vol'][s][prod]) for s in order])
    return names, rows


def criteria(rows, probs=None, alpha=0.7):
    """Критерии для матрицы выигрышей (максимизация)."""
    m, n = len(rows), len(rows[0])
    col_max = [max(rows[i][j] for i in range(m)) for j in range(n)]
    risk = [[col_max[j] - rows[i][j] for j in range(n)] for i in range(m)]
    out = dict(
        wald=[min(rows[i]) for i in range(m)],                      # максимин
        savage=[max(risk[i]) for i in range(m)],                    # минимакс риска
        hurwicz=[alpha * min(rows[i]) + (1 - alpha) * max(rows[i])  # Гурвич
                 for i in range(m)],
        laplace=[sum(rows[i]) / n for i in range(m)],               # равные вероятности
        bayes=[sum(rows[i][j] * probs[j] for j in range(n)) for i in range(m)]
        if probs else None,
        risk=risk,
    )
    for key, direction in (('wald', 'max'), ('savage', 'min'), ('hurwicz', 'max'),
                           ('laplace', 'max'), ('bayes', 'max')):
        v = out[key]
        if v is None:
            continue
        best = max(v) if direction == 'max' else min(v)
        out[key + '_best'] = [i for i, x in enumerate(v)
                              if abs(x - best) < 1e-9]
    return out


def solve_411():
    b, c1, c2, q = P11['b'], P11['c1'], P11['c2'], P11['q']
    m = len(b)
    cost = [[(c1 * (bj - bi) if bj > bi else c2 * (bi - bj)) for bj in b] for bi in b]
    # выигрыш = −затраты: критерии считаются для максимизации
    gain = [[-c for c in row] for row in cost]
    crit = criteria(gain, probs=q, alpha=P11['alpha'])
    # те же критерии, посчитанные прямо по затратам (их минимизируем):
    # при a = −C формула Гурвича превращается в α·max C + (1−α)·min C
    crit['wald'] = [max(row) for row in cost]                  # осторожность: худшие затраты
    crit['wald_best'] = argmin(crit['wald'])
    crit['savage'] = [max(r) for r in crit['risk']]            # risk уже для −затрат = регрет
    crit['savage_best'] = argmin(crit['savage'])
    crit['hurwicz'] = [P11['alpha'] * max(row) + (1 - P11['alpha']) * min(row)
                       for row in cost]
    crit['hurwicz_best'] = argmin(crit['hurwicz'])
    crit['laplace'] = [sum(row) / len(row) for row in cost]
    crit['laplace_best'] = argmin(crit['laplace'])
    crit['bayes'] = [sum(cost[i][j] * q[j] for j in range(m)) for i in range(m)]
    crit['bayes_best'] = argmin(crit['bayes'])
    # проверка «правилом статьи» (newsvendor): минимальный запас с F(b_i) ≥ c1/(c1+c2)
    crit_ratio = c1 / (c1 + c2)
    cum, newsvendor = 0.0, None
    for i in range(m):
        cum += q[i]
        if newsvendor is None and cum >= crit_ratio - 1e-12:
            newsvendor = i
    return dict(cost=cost, crit=crit, ratio=crit_ratio, newsvendor=newsvendor,
                cum=cumulative(q))


def argmin(v):
    best = min(v)
    return [i for i, x in enumerate(v) if abs(x - best) < 1e-9]


def cumulative(q):
    out, s = [], 0.0
    for x in q:
        s += x
        out.append(round(s, 6))
    return out


def saddle(rows):
    """Нижняя/верхняя чистые цены игры и седловая точка (если есть)."""
    m, n = len(rows), len(rows[0])
    alpha = max(min(r) for r in rows)                        # maxmin
    beta = min(max(rows[i][j] for i in range(m)) for j in range(n))   # minmax
    cell = None
    if abs(alpha - beta) < 1e-9:
        for i in range(m):
            for j in range(n):
                if abs(rows[i][j] - alpha) < 1e-9 and \
                        abs(min(rows[i]) - alpha) < 1e-9 and \
                        abs(max(rows[k][j] for k in range(m)) - alpha) < 1e-9:
                    cell = (i, j)
    return dict(alpha=alpha, beta=beta, cell=cell)


def per_product(names, rows):
    """Раздельный разбор каждого вида продукции (матрица 3×3)."""
    out = {}
    for prod in (1, 2, 3):
        idx = [i for i, nm in enumerate(names) if nm['prod'] == prod]
        sub = [rows[i] for i in idx]
        out[prod] = dict(index=idx, matrix=sub, crit=criteria(sub, alpha=P6['alpha']),
                         saddle=saddle(sub))
    return out


def main():
    names, rows = build_46()
    rows = [[money(v) for v in r] for r in rows]
    crit = criteria(rows, probs=None, alpha=P6['alpha'])
    t11 = solve_411()
    res = dict(
        t46=dict(data=P6, strategies=names, matrix=rows, crit=crit,
                 saddle=saddle(rows), per_product=per_product(names, rows)),
        t411=dict(data=P11, **t11),
    )
    with open('/tmp/game_results.json', 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False, indent=1)

    # ------------------------------------------------------------------ сводка
    print('=== 4.6 (в): матрица прибылей, тыс. ден. ед.')
    hdr = '%-22s %8s %8s %8s' % ('стратегия', 'пов.', 'сред.', 'пониж.')
    print(hdr)
    for nm, r in zip(names, rows):
        print('A%d  П%d, выпуск %4.0f  %8.2f %8.2f %8.2f' %
              (names.index(nm) + 1, nm['prod'], nm['volume'], r[0], r[1], r[2]))
    for key in ('wald', 'savage', 'hurwicz', 'laplace'):
        print('%-9s %s → %s' % (key, ['%.3f' % v for v in crit[key]],
                                ['A%d' % (i + 1) for i in crit[key + '_best']]))
    print('\n=== 4.11 (в): матрица затрат, ден. ед.')
    print('        ' + ' '.join('%6s' % ('b=%g' % x) for x in P11['b']))
    for i, row in enumerate(t11['cost']):
        print('запас %2.0f ' % P11['b'][i] + ' '.join('%6.1f' % v for v in row))
    for key in ('wald', 'savage', 'hurwicz', 'laplace', 'bayes'):
        print('%-9s %s → %s' % (key, ['%.3f' % v for v in t11['crit'][key]],
                                ['запас %.0f' % P11['b'][i] for i in t11['crit'][key + '_best']]))
    print('правило статьи: c1/(c1+c2) = %.2f, F = %s → %s' %
          (t11['ratio'], t11['cum'], 'запас %.0f' % P11['b'][t11['newsvendor']]))


if __name__ == '__main__':
    main()
