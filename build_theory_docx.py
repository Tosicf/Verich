# -*- coding: utf-8 -*-
"""Сборка Word-версии конспекта «Теория игр — ответы на вопросы 26-35».

Источник — markdown-файл «Теория игр — ответы на вопросы 26-35.md» в корне
репозитория. Правки вносятся в markdown и/или в этот скрипт, а не в .docx.

Запуск:  python build_theory_docx.py
Результат: outputs/Теория игр — ответы на вопросы 26-35.docx
"""

import re
import os

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

MD_PATH = 'Теория игр — ответы на вопросы 26-35.md'
OUT_PATH = os.path.join('outputs', 'Теория игр — ответы на вопросы 26-35.docx')

FONT = 'Times New Roman'
STAR = '\x00'  # заполнитель для литеральной «*» (экранированной в md)

# Unicode-индексы -> обычные символы (в Word делаются настоящими над/подстрочными)
SUBMAP = {
    '₀': '0', '₁': '1', '₂': '2', '₃': '3', '₄': '4',
    '₅': '5', '₆': '6', '₇': '7', '₈': '8', '₉': '9',
    'ₐ': 'a', 'ₑ': 'e', 'ₕ': 'h', 'ᵢ': 'i', 'ⱼ': 'j',
    'ₖ': 'k', 'ₗ': 'l', 'ₘ': 'm', 'ₙ': 'n', 'ₒ': 'o',
    'ₚ': 'p', 'ᵣ': 'r', 'ₛ': 's', 'ₜ': 't', 'ᵤ': 'u',
    'ᵥ': 'v', 'ₓ': 'x', '₌': '=', '₊': '+', '₋': '-',
}
SUPMAP = {
    '⁰': '0', '¹': '1', '²': '2', '³': '3', '⁴': '4',
    '⁵': '5', '⁶': '6', '⁷': '7', '⁸': '8', '⁹': '9',
    '⁺': '+', '⁻': '-', 'ⁿ': 'n', 'ᵏ': 'k', 'ᵐ': 'm',
    'ʳ': 'r', 'ᵀ': 'T',
}


def split_subsup(text):
    """Разбивает текст на сегменты (text, kind) с группировкой над/подстрочных."""
    segs = []
    cur, kind = [], 'norm'
    for ch in text:
        if ch in SUBMAP:
            k, out = 'sub', SUBMAP[ch]
        elif ch in SUPMAP:
            k, out = 'sup', SUPMAP[ch]
        else:
            k, out = 'norm', ch
        if k != kind and cur:
            segs.append((''.join(cur), kind))
            cur = []
        kind, _ = k, cur.append(out)
    if cur:
        segs.append((''.join(cur), kind))
    return segs


def emit_runs(paragraph, text, bold=False, italic=False, size=None):
    """Добавляет в абзац run-ы с разбором **жирного**, *курсива*, `кода`,
    экранированной «*» и unicode над/подстрочных индексов."""
    text = text.replace('\\*', STAR)
    # code spans — как обычный текст (шрифт единый)
    for part in re.split(r'(`[^`]+`)', text):
        if len(part) >= 2 and part.startswith('`') and part.endswith('`'):
            part = part[1:-1]
        # bold
        for bpart in re.split(r'(\*\*.+?\*\*)', part):
            if len(bpart) >= 4 and bpart.startswith('**') and bpart.endswith('**'):
                b_text, b_bold = bpart[2:-2], True
            else:
                b_text, b_bold = bpart, bold
            # italic (в источнике практически не используется, но поддержим)
            for ipart in re.split(r'(\*[^*]+\*)', b_text):
                if len(ipart) >= 2 and ipart.startswith('*') and ipart.endswith('*'):
                    i_text, i_italic = ipart[1:-1], True
                else:
                    i_text, i_italic = ipart, italic
                for seg, kind in split_subsup(i_text.replace(STAR, '*')):
                    if not seg:
                        continue
                    run = paragraph.add_run(seg)
                    run.font.name = FONT
                    if b_bold:
                        run.bold = True
                    if i_italic:
                        run.italic = True
                    if size:
                        run.font.size = size
                    if kind == 'sub':
                        run.font.subscript = True
                    elif kind == 'sup':
                        run.font.superscript = True


def set_normal_style(doc):
    st = doc.styles['Normal']
    st.font.name = FONT
    st.font.size = Pt(12)
    pf = st.paragraph_format
    pf.line_spacing = 1.15
    pf.space_after = Pt(6)


def setup_page(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)  # A4
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    sec.left_margin, sec.right_margin = Cm(2.5), Cm(1.5)


def add_heading(doc, text, level):
    p = doc.add_heading('', level=level)
    emit_runs(p, text)
    sizes = {0: 16, 1: 14, 2: 13, 3: 12}
    align = WD_ALIGN_PARAGRAPH.CENTER if level == 0 else WD_ALIGN_PARAGRAPH.LEFT
    p.alignment = align
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(14 if level <= 1 else 10)
    p.paragraph_format.space_after = Pt(6)
    for run in p.runs:
        run.font.name = FONT
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.size = Pt(sizes.get(level, 12))
        run.bold = True
        if level == 0:
            run.font.size = Pt(16)
    return p


def add_body(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.25)
    emit_runs(p, text)
    return p


def add_list_item(doc, text, ordered=False, number=None, level=0):
    if ordered:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.1)
        p.paragraph_format.first_line_indent = Cm(-0.6)
        emit_runs(p, f'{number}.\u2002')
        emit_runs(p, text)
    else:
        style = 'List Bullet' if level == 0 else 'List Bullet 2'
        p = doc.add_paragraph(style=style)
        p.paragraph_format.left_indent = Cm(0.75 if level == 0 else 1.5)
        emit_runs(p, text)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(2)
    return p


def add_quote(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.space_before = Pt(4)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '18')
    left.set(qn('w:space'), '8')
    left.set(qn('w:color'), '808080')
    pBdr.append(left)
    pPr.append(pBdr)
    emit_runs(p, text)
    return p


def add_table(doc, rows):
    ncols = max(len(r) for r in rows)
    rows = [r + [''] * (ncols - len(r)) for r in rows]
    t = doc.add_table(rows=len(rows), cols=ncols)
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), '5000')
    tblW.set(qn('w:type'), 'pct')
    tblPr.append(tblW)
    size = Pt(10.5)
    for ri, row in enumerate(rows):
        for ci, cell_text in enumerate(row):
            cell = t.cell(ri, ci)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            emit_runs(p, cell_text, bold=(ri == 0), size=size)
            if ri == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                shd = OxmlElement('w:shd')
                shd.set(qn('w:val'), 'clear')
                shd.set(qn('w:fill'), 'E7E6E6')
                cell._tc.get_or_add_tcPr().append(shd)
    # повтор шапки на каждой странице
    trPr = t.rows[0]._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)
    # небольшой отступ после таблицы
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    for run in sp.runs:
        run.font.size = Pt(4)
    return t


def parse_table_line(line):
    cells = [c.strip() for c in line.strip().strip('|').split('|')]
    return cells


def is_separator_row(cells):
    return all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c != '') and any(cells)


def build():
    with open(MD_PATH, encoding='utf-8') as f:
        lines = f.read().splitlines()

    doc = Document()
    setup_page(doc)
    set_normal_style(doc)

    i, n = 0, len(lines)
    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped or stripped == '---':
            i += 1
            continue

        if stripped.startswith('#'):
            m = re.match(r'(#+)\s*(.*)', stripped)
            level = min(len(m.group(1)), 3)
            if level == 1:
                level = 0  # заголовок документа
            add_heading(doc, m.group(2), level)
            i += 1
            continue

        if stripped.startswith('>'):
            quote_lines = []
            while i < n and lines[i].strip().startswith('>'):
                quote_lines.append(lines[i].strip()[1:].strip())
                i += 1
            # пустые строки цитаты (>) разбивают её на абзацы
            paragraphs, cur = [], []
            for q in quote_lines:
                if q == '':
                    if cur:
                        paragraphs.append(' '.join(cur))
                        cur = []
                else:
                    cur.append(q)
            if cur:
                paragraphs.append(' '.join(cur))
            for para in paragraphs:
                add_quote(doc, para)
            continue

        if stripped.startswith('|'):
            rows = []
            while i < n and lines[i].strip().startswith('|'):
                rows.append(parse_table_line(lines[i]))
                i += 1
            rows = [r for r in rows if not is_separator_row(r)]
            add_table(doc, rows)
            continue

        m = re.match(r'^(\s*)-\s+(.*)', line)
        if m:
            indent = len(m.group(1))
            level = 0 if indent < 2 else 1
            add_list_item(doc, m.group(2), ordered=False, level=level)
            i += 1
            continue

        m = re.match(r'^(\d+)\.\s+(.*)', stripped)
        if m:
            add_list_item(doc, m.group(2), ordered=True, number=m.group(1))
            i += 1
            continue

        add_body(doc, stripped)
        i += 1

    os.makedirs('outputs', exist_ok=True)
    doc.save(OUT_PATH)
    print('OK:', OUT_PATH)


if __name__ == '__main__':
    build()
