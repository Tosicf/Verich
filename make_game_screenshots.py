# -*- coding: utf-8 -*-
"""Скриншоты листов Excel-решения темы 4 (задания 4.6 и 4.11).

Кадр «как в Excel»: сетка ячеек выбранного диапазона, значения формул считает
xlcalc.SheetCalc, вывод форматируется по number_format ячейки (как в Excel).
Те же рендеры идут и по ходу РЕШЕНИЯ (узкие диапазоны), и в ПРИЛОЖЕНИЕ А
(полные листы).
"""
import os
import sys

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
from xlcalc import SheetCalc  # noqa: E402

XLSX = os.path.join(ROOT, 'outputs',
                    'Эконометрика УСР 4 (Пась А.М.) — задания 4.6, 4.11.xlsx')
OUT = os.path.join(ROOT, 'report_assets')
DPI = 300          # плотность «скриншота»; в отчёте картинки вставляются 1:1
OPS = {'<=': '≤', '>=': '≥'}


def cell_text(sc, ws, r, c):
    """Текст ячейки так, как его показывает Excel (с учётом формата)."""
    cell = ws.cell(row=r, column=c)
    v = sc.value(r, c)
    if v is None or v == '':
        return ''
    nf = cell.number_format or ''
    if '%' in nf and isinstance(v, (int, float)):
        seg = nf.split('.')[1].split('%')[0] if '.' in nf else ''
        dec = seg.count('0') + seg.count('#')
        return f'{100 * float(v):.{max(dec, 0)}f}%'.replace('.', ',')
    if isinstance(v, float):
        return sc.text(r, c, nd=4)
    return OPS.get(str(v).strip(), str(v).strip())


def render(ws, r1, r2, c1, c2, fname, widths_map=None, zoom=1.0):
    sc = SheetCalc(ws)
    ncols = c2 - c1 + 1
    nrow = r2 - r1 + 1
    widths_map = widths_map or {}
    widths = []
    for c in range(c1, c2 + 1):
        w = widths_map.get(get_column_letter(c)) or 9.5
        widths.append(max(w, 3.2))
    total = sum(widths)
    fig_w = total * 7.2 / 72.0 * zoom
    fig_h = (nrow * 16.0 + 4) / 72.0 * zoom
    fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=DPI)
    ax.set_ylim(0, nrow + 0.05)
    ax.axis('off')
    fig.subplots_adjust(left=0.004, right=0.996, top=0.996, bottom=0.004)
    xs = [0.0]
    for w in widths:
        xs.append(xs[-1] + w)
    ax.set_xlim(xs[0], xs[ncols])
    for i, r in enumerate(range(r1, r2 + 1)):
        ytop = nrow - i
        for j, c in enumerate(range(c1, c2 + 1)):
            ax.add_patch(Rectangle((xs[j], ytop - 0.95), xs[j + 1] - xs[j], 0.95,
                                   facecolor='white', edgecolor='#d0d0d0', lw=0.45))
            txt = cell_text(sc, ws, r, c)
            if not txt:
                continue
            x0, x1 = xs[j], xs[j + 1]
            try:
                float(txt.replace(',', '').replace('%', ''))
                is_num = True
            except ValueError:
                is_num = False
            if is_num:
                ax.text(x1 - 0.45, ytop - 0.47, txt, ha='right', va='center',
                        fontsize=7.4)
            elif len(txt) <= 5:
                ax.text((x0 + x1) / 2, ytop - 0.47, txt, ha='center', va='center',
                        fontsize=7.2)
            else:
                # подпись: Excel льёт её вправо по пустым ячейкам — рисуем так же
                span = 1
                need = len(txt) * 1.15 + 0.8
                while (xs[j + span] - x0 < need and j + span < ncols
                       and not cell_text(sc, ws, r, c + span)):
                    ax.add_patch(Rectangle((xs[j + span], ytop - 0.95),
                                           xs[j + span + 1] - xs[j + span], 0.95,
                                           facecolor='white', edgecolor='none', lw=0))
                    span += 1
                ax.text(x0 + 0.4, ytop - 0.47, txt, ha='left', va='center',
                        fontsize=7.0, clip_on=True,
                        bbox=dict(facecolor='white', edgecolor='none', pad=0.2))
                ax.set_xlim(xs[0], xs[ncols])
    os.makedirs(OUT, exist_ok=True)
    path = os.path.join(OUT, fname)
    fig.savefig(path, dpi=DPI, facecolor='white', bbox_inches='tight', pad_inches=0.02)
    plt.close(fig)
    return path


# (лист, r1, r2, c1, c2, имя файла) — кадры по ходу РЕШЕНИЯ
INTEXT = [
    ('4.6', 1, 8, 1, 7, 'game_46_data.png'),
    ('4.6', 9, 20, 1, 11, 'game_46_matrix.png'),
    ('4.6', 22, 26, 1, 4, 'game_46_price.png'),
    ('4.6', 28, 39, 1, 6, 'game_46_risk.png'),
    ('4.6', 43, 51, 1, 9, 'game_46_p1.png'),
    ('4.6', 54, 62, 1, 9, 'game_46_p2.png'),
    ('4.6', 65, 73, 1, 9, 'game_46_p3.png'),
    ('4.11', 1, 9, 1, 7, 'game_411_data.png'),
    ('4.11', 10, 15, 1, 11, 'game_411_matrix.png'),
    ('4.11', 17, 21, 1, 11, 'game_411_crit.png'),
    ('4.11', 23, 29, 1, 7, 'game_411_risk.png'),
    ('4.11', 31, 37, 1, 7, 'game_411_service.png'),
]
# полные листы — в ПРИЛОЖЕНИЕ А
FULL = [('4.6', 1, 41, 11, 'game_full_46a.png'), ('4.6', 42, 75, 13, 'game_full_46b.png'),
        ('4.11', 1, 37, 11, 'game_full_411.png'),
        ('ПРОВЕРКА', 1, 26, 4, 'game_full_check.png')]


def main():
    wb = load_workbook(XLSX)
    made = []
    for name, r1, r2, c1, c2, fname in INTEXT:
        ws = wb[name]
        widths_map = {k: (d.width or 9.5) for k, d in ws.column_dimensions.items()}
        made.append(render(ws, r1, r2, c1, c2, fname, widths_map))
    for name, r1, r2, cols, fname in FULL:
        ws = wb[name]
        widths_map = {k: (d.width or 9.5) for k, d in ws.column_dimensions.items()}
        last = max(cell.row for row in ws.iter_rows() for cell in row
                   if cell.value not in (None, ''))
        made.append(render(ws, r1, min(r2, last), 1, cols, fname, widths_map))
    from PIL import Image
    for p in made:
        with Image.open(p) as im:
            print('saved %-24s %d×%d px' % (os.path.basename(p), im.size[0],
                                            im.size[1]))


if __name__ == '__main__':
    main()
