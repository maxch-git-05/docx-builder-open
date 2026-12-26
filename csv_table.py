#!/usr/bin/env python3
"""csv_table.py — чтение CSV и вставка таблицы в .docx."""

import csv
from pathlib import Path

from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


ALIGN_MAP = {
    "left":    WD_ALIGN_PARAGRAPH.LEFT,
    "center":  WD_ALIGN_PARAGRAPH.CENTER,
    "right":   WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def read_csv(csv_path):
    """Читает CSV. Автоопределение разделителя (',', ';', tab)."""
    path = Path(csv_path)
    if not path.is_file():
        raise FileNotFoundError(f"CSV не найден: {path}")
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        sample = f.read(4096)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(f, dialect))
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        raise ValueError(f"CSV пуст: {path}")
    return rows


def _set_row_cant_split(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is not None:
        return
    cantSplit = OxmlElement("w:cantSplit")
    trPr.append(cantSplit)


def create_table(doc, csv_path, style, caption=None, caption_font_size=None):
    """Возвращает (table, caption_para|None)."""
    rows = read_csv(csv_path)
    n_rows = len(rows)
    n_cols = max(len(r) for r in rows)

    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    if style.get("borders", True):
        try:
            table.style = "Table Grid"
        except (KeyError, ValueError):
            pass

    font = style.get("font", "Times New Roman")
    font_size = style.get("font_size", 12)
    alignment = ALIGN_MAP.get(style.get("alignment", "center"),
                              WD_ALIGN_PARAGRAPH.CENTER)
    header_bold = style.get("header_bold", True)

    for i, row in enumerate(rows):
        for j in range(n_cols):
            cell = table.cell(i, j)
            text = row[j] if j < len(row) else ""
            para = cell.paragraphs[0]
            para.alignment = alignment
            for r in list(para.runs):
                r._r.getparent().remove(r._r)
            run = para.add_run(text)
            run.font.name = font
            run.font.size = Pt(font_size)
            if i == 0 and header_bold:
                run.bold = True

    for row in table.rows:
        _set_row_cant_split(row)

    caption_para = None
    if caption:
        caption_para = doc.add_paragraph()
        caption_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_fs = caption_font_size if caption_font_size else max(8, font_size - 2)
        cap_run = caption_para.add_run(caption)
        cap_run.font.name = font
        cap_run.font.size = Pt(cap_fs)
        caption_para.paragraph_format.space_before = Pt(3)
        last_row = table.rows[-1]
        for cell in last_row.cells:
            for para in cell.paragraphs:
                para.paragraph_format.keep_with_next = True

    return table, caption_para