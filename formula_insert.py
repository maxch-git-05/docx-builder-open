#!/usr/bin/env python3
"""formula_insert.py — вставка формул как OMML (нативные Word-уравнения)."""

from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

ALIGN_MAP = {
    "left":    WD_ALIGN_PARAGRAPH.LEFT,
    "center":  WD_ALIGN_PARAGRAPH.CENTER,
    "right":   WD_ALIGN_PARAGRAPH.RIGHT,
}


def _latex_to_mathml(latex):
    from latex2mathml.converter import convert as latex2mathml
    try:
        return latex2mathml(latex)
    except TypeError:
        return latex2mathml(latex, display="block")


def _mathml_to_omml(mathml):
    from mathml2omml import convert as mathml2omml
    return mathml2omml(mathml)


def _wrap_omml(omml):
    """Приводит OMML к виду <m:oMathPara ...><m:oMath>…</m:oMath></m:oMathPara>."""
    omml = (omml or "").strip()
    if not omml:
        raise ValueError("mathml2omml вернул пустой результат")
    ns = nsdecls("m", "w")

    if omml.startswith("<m:oMathPara"):
        if "xmlns:m" not in omml[:200]:
            omml = omml.replace("<m:oMathPara", f"<m:oMathPara {ns}", 1)
        return omml
    if omml.startswith("<m:oMath>"):
        return f'<m:oMathPara {ns}>{omml}</m:oMathPara>'
    if omml.startswith("<m:oMath "):
        return f'<m:oMathPara {ns}>{omml}</m:oMathPara>'
    return f'<m:oMathPara {ns}><m:oMath>{omml}</m:oMath></m:oMathPara>'


def _latex_to_omml_element(latex):
    """LaTeX → строка готового XML для вставки в <w:p>."""
    return _wrap_omml(_mathml_to_omml(_latex_to_mathml(latex)))


def _split_formulas(latex):
    parts = [p.strip() for p in (latex or "").split("\n\n") if p.strip()]
    return parts or ([latex.strip()] if latex and latex.strip() else [])


def _insert_one_formula(doc, latex, alignment, fallback_text_style=None):
    p = doc.add_paragraph()
    p.alignment = ALIGN_MAP.get(alignment, WD_ALIGN_PARAGRAPH.CENTER)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)

    try:
        para_elem = parse_xml(_latex_to_omml_element(latex))
        p._p.append(para_elem)
        return p, None
    except Exception as e:
        print(f"[!] формула не сконвертирована в OMML: {e}\n    LaTeX: {latex[:120]}")
        run = p.add_run(f"[Формула: {latex}]")
        run.font.name = "Consolas"
        run.font.size = Pt(10)
        run.italic = True
        return p, str(e)


def add_formula(doc, latex, alignment="center", caption="",
                caption_font_size=None, doc_font="Times New Roman"):
    """
    Вставляет одну или несколько формул (разделённых пустой строкой).
    Возвращает (first_para, caption_para|None).

    Каждая формула конвертируется в OMML (нативное уравнение Word).
    Если конвертация падает — вставляется видимая метка '[Формула: …]',
    чтобы пользователь сразу видел проблему (а не молчаливую подмену).
    """
    formulas = _split_formulas(latex)
    if not formulas:
        return None, None

    first_para = None
    last_para = None
    for f_latex in formulas:
        p, err = _insert_one_formula(doc, f_latex, alignment)
        if first_para is None:
            first_para = p
        last_para = p

    caption_para = None
    if caption:
        caption_para = doc.add_paragraph()
        caption_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_fs = caption_font_size if caption_font_size else 12
        cap_run = caption_para.add_run(caption)
        cap_run.font.name = doc_font
        cap_run.font.size = Pt(cap_fs)
        caption_para.paragraph_format.space_before = Pt(3)
        if last_para is not None:
            last_para.paragraph_format.keep_with_next = True

    return first_para, caption_para