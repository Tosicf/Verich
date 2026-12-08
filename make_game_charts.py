# -*- coding: utf-8 -*-
"""Графики к отчёту УСР по теме 4 «Модели теории игр» (задания 4.6 и 4.11).

Данные — из /tmp/game_results.json (расчёт solve_game.py, сверен с формулами
книги build_game_excel.py). Стиль — как в make_invest_charts.py.
"""
import json
import os

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, 'report_assets')
D = json.load(open('/tmp/game_results.json'))
G6, G11 = D['t46'], D['t411']
P6, P11 = G6['data'], G11['data']
plt.rcParams['font.family'] = 'DejaVu Sans'
plt.rcParams['axes.unicode_minus'] = False

STATE_LAB = ['повышенный спрос', 'средний спрос', 'пониженный спрос']


def _style(ax):
    ax.grid(True, ls=':', lw=0.7, color='#9a9a9a', axis='y')
    for s in ('top', 'right'):
        ax.spines[s].set_visible(False)
    ax.tick_params(labelsize=9)


def chart_46():
    """Прибыль каждой стратегии при трёх уровнях спроса + нижняя цена игры α."""
    m = np.array(G6['matrix'], dtype=float)
    names = ['A%d\n(П%d, %g)' % (i + 1, st['prod'], st['volume'])
             for i, st in enumerate(G6['strategies'])]
    x = np.arange(len(names))
    w = 0.26
    fig, ax = plt.subplots(figsize=(8.6, 3.9), dpi=200)
    colors = ['#1f5c99', '#e67e22', '#2e7d32']
    for j in range(3):
        ax.bar(x + (j - 1) * w, m[:, j], width=w, color=colors[j],
               label=STATE_LAB[j], zorder=3)
    alpha = G6['saddle']['alpha']
    beta = G6['saddle']['beta']
    ax.axhline(alpha, color='#c0392b', lw=1.2, ls='--', zorder=4)
    ax.annotate('α = max min a(i,j) = %s тыс. ден. ед. (A1, критерий Вальда)' %
                ('%.1f' % alpha).replace('.', ','),
                (len(names) - 0.45, alpha), xytext=(0, 9), textcoords='offset points',
                ha='right', fontsize=8.5, color='#c0392b')
    ax.set_xticks(x)
    ax.set_xticklabels(names, fontsize=8.2)
    ax.set_ylabel('прибыль, тыс. ден. ед.', fontsize=9.5)
    ax.set_xlabel('стратегия (вид продукции, объём выпуска)', fontsize=9.5)
    ax.set_title('Задание 4.6: прибыль стратегий при разных состояниях природы',
                 fontsize=10.5)
    ax.legend(fontsize=8.5, ncol=3, frameon=False, loc='upper left')
    _style(ax)
    fig.tight_layout()
    path = os.path.join(OUT, 'game_46_profit.png')
    fig.savefig(path, dpi=200, facecolor='white')
    plt.close(fig)
    print('saved', os.path.basename(path))


def chart_46_savage():
    """Максимальный риск по Сэвиджу для каждой стратегии."""
    sav = np.array(G6['crit']['savage'], dtype=float)
    names = ['A%d' % (i + 1) for i in range(len(sav))]
    best = G6['crit']['savage_best']
    fig, ax = plt.subplots(figsize=(7.2, 3.1), dpi=200)
    cols = ['#c0392b' if i in best else '#7f9fc4' for i in range(len(sav))]
    ax.bar(names, sav, color=cols, zorder=3, width=0.62)
    for i, v in enumerate(sav):
        ax.text(i, v + 0.5, ('%.1f' % v).replace('.', ','), ha='center', fontsize=8)
    ax.set_ylabel('max риска r(i,j), тыс. ден. ед.', fontsize=9.5)
    ax.set_title('Задание 4.6: максимальный риск стратегий (критерий Сэвиджа)',
                 fontsize=10.5)
    ax.annotate('минимаксный риск R = %s → A%d' %
                (('%.1f' % sav.min()).replace('.', ','), best[0] + 1),
                (best[0], sav[best[0]]), xytext=(14, 22), textcoords='offset points',
                fontsize=8.5, color='#c0392b',
                arrowprops=dict(arrowstyle='->', color='#c0392b', lw=0.9))
    _style(ax)
    fig.tight_layout()
    path = os.path.join(OUT, 'game_46_savage.png')
    fig.savefig(path, dpi=200, facecolor='white')
    plt.close(fig)
    print('saved', os.path.basename(path))


def chart_411():
    """Два столбца: ожидаемые затраты (Байес) и накопленная вероятность с порогом."""
    bay = np.array(G11['crit']['bayes'], dtype=float)
    cum = np.array(G11['cum'], dtype=float)
    b = P11['b']
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 3.4), dpi=200)
    x = np.arange(len(b))
    best = G11['crit']['bayes_best'][0]
    ax1.bar(x, bay, color=['#c0392b' if i == best else '#7f9fc4' for i in x],
            zorder=3, width=0.6)
    for i, v in enumerate(bay):
        ax1.text(i, v + 0.15, ('%.2f' % v).replace('.', ','), ha='center', fontsize=8.3)
    ax1.set_xticks(x)
    ax1.set_xticklabels(['%g' % v for v in b])
    ax1.set_xlabel('уровень запаса сырья, ед.', fontsize=9.5)
    ax1.set_ylabel('ожидаемые затраты, ден. ед.', fontsize=9.5)
    ax1.set_title('Критерий Байеса: минимум ожидаемых затрат', fontsize=10)
    _style(ax1)

    ax2.step(np.append(b, b[-1] + 0.6), np.append(cum, 1.0), where='post',
             color='#1f5c99', lw=1.8, zorder=3)
    ax2.axhline(G11['ratio'], color='#c0392b', lw=1.2, ls='--', zorder=4)
    ax2.annotate('порог c1/(c1 + c2) = %s' % ('%.2f' % G11['ratio']).replace('.', ','),
                 xy=(0.98, G11['ratio']), xycoords=('axes fraction', 'data'),
                 ha='right', va='bottom', fontsize=8.3, color='#c0392b')
    ax2.plot([b[best]], [cum[best]], 'o', color='#2e7d32', ms=6, zorder=5)
    ax2.annotate('первое F(b) ≥ порога →\nзапас %g ед.' % b[best], (b[best], cum[best]),
                 xytext=(-14, 26), textcoords='offset points', fontsize=8.3,
                 color='#2e7d32', ha='right',
                 arrowprops=dict(arrowstyle='->', color='#2e7d32', lw=0.9))
    ax2.set_xlim(b[0] - 0.6, b[-1] + 0.6)
    ax2.set_ylim(0, 1.08)
    ax2.set_xticks(list(b))
    ax2.set_xlabel('уровень запаса сырья, ед.', fontsize=9.5)
    ax2.set_ylabel('F(b) = Σ q(j)', fontsize=9.5)
    ax2.set_title('Правило статьи: накопленная вероятность', fontsize=10)
    _style(ax2)
    fig.tight_layout()
    path = os.path.join(OUT, 'game_411_choice.png')
    fig.savefig(path, dpi=200, facecolor='white')
    plt.close(fig)
    print('saved', os.path.basename(path))


def main():
    os.makedirs(OUT, exist_ok=True)
    chart_46()
    chart_46_savage()
    chart_411()


if __name__ == '__main__':
    main()
