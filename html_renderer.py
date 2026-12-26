#!/usr/bin/env python3
"""html_renderer.py — docx → HTML."""

import base64, re
from html import escape

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

from layout_config import paragraph_hash

ALIGN_MAP = {
    WD_ALIGN_PARAGRAPH.LEFT: "left", WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right", WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
}

TEXT_OVERRIDE_KEYS = ("bold", "italic", "underline", "strikethrough",
                      "color", "highlight")


def _detect_heading_level(para):
    sname = ""
    try:
        st = para.style
        if st is not None: sname = (st.name or "").lower()
    except Exception: pass
    for pat in ("heading", "заголовок"):
        if pat in sname:
            m = re.search(r'\d+', sname)
            if m:
                try: return max(1, min(int(m.group()), 6))
                except ValueError: pass
            return 2
    try:
        pPr = para._p.find(qn('w:pPr'))
        if pPr is not None:
            ol = pPr.find(qn('w:outlineLvl'))
            if ol is not None:
                v = ol.get(qn('w:val'))
                if v is not None:
                    try: return max(1, min(int(v) + 1, 6))
                    except ValueError: pass
    except Exception: pass
    try:
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            text = para.text.strip()
            if not text or len(text) > 250: return 0
            has_bold = any(r.bold for r in para.runs if r.text)
            max_size = 0.0
            for r in para.runs:
                if r.font.size:
                    try: max_size = max(max_size, float(r.font.size.pt))
                    except Exception: pass
            if has_bold:
                if max_size >= 15: return 1
                if max_size >= 13: return 2
                return 2
    except Exception: pass
    return 0


def render_docx_to_html(docx_path, style=None, layout=None):
    doc = Document(str(docx_path))
    formula_seq = []
    if layout is not None:
        formula_seq = sorted(layout.data.get("formula_insertions", []),
                             key=lambda x: x.get("_seq", 0))
    state = {"formula_i": 0, "table_i": 0}
    parts = []
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}p'):
            para = Paragraph(child, doc)
            html = _render_para(para, formula_seq, state, layout)
            if html: parts.append(html)
        elif child.tag.endswith('}tbl'):
            table = Table(child, doc)
            parts.append(_render_table(table, state, layout))
    return "".join(parts)


def _render_para(para, formula_seq, state, layout=None):
    if para._element.findall('.//' + qn('m:oMath')):
        idx = state["formula_i"]; state["formula_i"] += 1
        if idx < len(formula_seq):
            latex = formula_seq[idx].get("latex", "").strip()
            if latex:
                caption = formula_seq[idx].get("caption", "") or ""
                html = f'<p class="formula">$${escape(latex)}$$</p>'
                if caption: html += f'<p class="caption">{escape(caption)}</p>'
                return html
        return '<p class="formula-error">[Formula]</p>'

    if para._element.findall('.//' + qn('w:drawing')):
        return _render_image_para(para)

    has_break = any(
        br.get(qn('w:type')) == 'page'
        for br in para._element.findall('.//' + qn('w:br'))
    )

    text = para.text
    if not text.strip():
        if has_break:
            return '<p style="page-break-before:always"></p>'
        return ""

    level = _detect_heading_level(para)
    tag = f"h{level}" if level > 0 else "p"
    align = ALIGN_MAP.get(para.alignment, "") if para.alignment else ""

    para_override = {}
    char_overrides = []
    if layout is not None:
        h = paragraph_hash(text)
        if h:
            para_override = layout.get_paragraph_override(h) or {}
            char_overrides = layout.data.get("char_overrides", {}).get(h, []) or []

    inner = _render_runs_with_overrides(para, para_override, char_overrides)
    if not inner: return ""

    style_parts = []
    if align: style_parts.append(f"text-align:{align}")
    try:
        sb = para.paragraph_format.space_before
        if sb is not None and sb.pt > 0:
            style_parts.append(f"padding-top:{sb.pt}pt")
    except Exception: pass
    try:
        sa = para.paragraph_format.space_after
        if sa is not None and sa.pt > 0:
            style_parts.append(f"padding-bottom:{sa.pt}pt")
    except Exception: pass
    try:
        ls = para.paragraph_format.line_spacing
        if ls:
            if isinstance(ls, (int, float)):
                style_parts.append(f"line-height:{float(ls)}")
            else:
                style_parts.append(f"line-height:{ls.pt}pt")
    except Exception: pass
    if not tag.startswith("h"):
        try:
            if para.paragraph_format.first_line_indent:
                indent_cm = para.paragraph_format.first_line_indent.cm
                if indent_cm: style_parts.append(f"text-indent:{indent_cm}cm")
        except Exception: pass
    if has_break: style_parts.append("page-break-before:always")

    key = f"p:{paragraph_hash(text)}"
    key_attr = f' data-key="{key}"'
    style_attr = f' style="{";".join(style_parts)}"' if style_parts else ""
    return f'<{tag}{key_attr}{style_attr}>{inner}</{tag}>'


def _run_base_css(run):
    css = []
    try:
        if run.font.name:
            fn = run.font.name.replace('"', '')
            css.append(f"font-family:'{fn}'")
    except Exception: pass
    try:
        if run.font.size:
            css.append(f"font-size:{float(run.font.size.pt)}pt")
    except Exception: pass
    if run.bold: css.append("font-weight:bold")
    if run.italic: css.append("font-style:italic")
    if run.underline: css.append("text-decoration:underline")
    return css


def _apply_override_css(css, styles, is_para_level=False):
    if styles.get("bold"):
        css = [c for c in css if not c.startswith("font-weight:")] + ["font-weight:bold"]
    if styles.get("italic"):
        css = [c for c in css if not c.startswith("font-style:")] + ["font-style:italic"]
    if styles.get("underline"):
        css = [c for c in css if not c.startswith("text-decoration:")]
        css.append("text-decoration:underline")
    if styles.get("strikethrough"):
        css = [c for c in css if not c.startswith("text-decoration:")]
        css.append("text-decoration:line-through")
    if styles.get("color"):
        css.append(f"color:#{styles['color']}")
    if styles.get("highlight"):
        css.append(f"background:#{styles['highlight']}")
    return css


def _render_run(run):
    if not run.text: return ""
    text = escape(run.text)
    css = _run_base_css(run)
    if css:
        return f'<span style="{";".join(css)}">{text}</span>'
    return text


def _render_runs_with_overrides(para, para_override, char_overrides):
    if not para.runs:
        return ""
    para_level = {k: para_override.get(k) for k in TEXT_OVERRIDE_KEYS
                  if para_override.get(k)}
    if not para_level and not char_overrides:
        return "".join(_render_run(r) for r in para.runs)

    def styles_at(abs_pos):
        st = {}
        if para_level:
            st.update(para_level)
        for rng in char_overrides:
            if rng.get("start", 0) <= abs_pos < rng.get("end", 0):
                for k in TEXT_OVERRIDE_KEYS:
                    if rng.get(k): st[k] = rng[k]
        return st

    out = []
    pos = 0
    for run in para.runs:
        text = run.text or ""
        if not text:
            continue
        seg_chars = []
        seg_styles = None
        for i, ch in enumerate(text):
            st = styles_at(pos + i)
            if seg_styles is None or st != seg_styles:
                if seg_chars:
                    out.append(_emit_segment(run, "".join(seg_chars), seg_styles))
                seg_chars = [ch]
                seg_styles = st
            else:
                seg_chars.append(ch)
        if seg_chars:
            out.append(_emit_segment(run, "".join(seg_chars), seg_styles))
        pos += len(text)
    return "".join(out)


def _emit_segment(run, text, styles):
    css = _run_base_css(run)
    if styles:
        css = _apply_override_css(css, styles)
    if css:
        return f'<span style="{";".join(css)}">{escape(text)}</span>'
    return escape(text)


def _render_image_para(para):
    images = []
    for drawing in para._element.findall('.//' + qn('w:drawing')):
        for blip in drawing.findall('.//' + qn('a:blip')):
            r_embed = blip.get(qn('r:embed'))
            if r_embed:
                try:
                    part = para.part.related_parts[r_embed]
                    b64 = base64.b64encode(part.blob).decode()
                    images.append(b64)
                except Exception as e: print(f"[!] image: {e}")
    if not images: return ""
    align = ALIGN_MAP.get(para.alignment, "") if para.alignment else ""
    style_attr = f' style="text-align:{align}"' if align else ""
    imgs = "".join(f'<img src="data:image/png;base64,{b}">' for b in images)
    return f'<p{style_attr}>{imgs}</p>'


def _render_table(table, state, layout=None):
    tid = state["table_i"]; state["table_i"] += 1
    parts = ['<table>']
    for ridx, row in enumerate(table.rows):
        parts.append('<tr>'); seen = set()
        for cidx, cell in enumerate(row.cells):
            tc_id = id(cell._tc)
            if tc_id in seen: parts.append('<td></td>'); continue
            seen.add(tc_id)
            inner = ""
            for p in cell.paragraphs:
                h = paragraph_hash(p.text)
                po = layout.get_paragraph_override(h) if (layout and h) else {}
                co = layout.data.get("char_overrides", {}).get(h, []) if (layout and h) else []
                inner += _render_runs_with_overrides(p, po or {}, co or [])
            key = f"c:{tid}:{ridx}:{cidx}"
            parts.append(f'<td data-key="{key}">{inner}</td>')
        parts.append('</tr>')
    parts.append('</table>')
    return "".join(parts)