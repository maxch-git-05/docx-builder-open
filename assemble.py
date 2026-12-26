#!/usr/bin/env python3
"""assemble.py — ядро сборки .docx."""

import argparse, ast, os, re, zipfile
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from layout_config import LayoutConfig, paragraph_hash
from csv_table import create_table, ALIGN_MAP
from image_insert import create_image
from formula_insert import add_formula

OUTPUT_DOCX = Path("assembled.docx")

META = {
    "title": "Разработка прототипа…", "author": "Иванов И.И.",
    "subject": "Курсовая работа", "keywords": "МОБ, Леонтьев",
    "comments": "", "category": "",
    "last_modified_by": "Иванов И.И.",
    "created": datetime(2025, 1, 10, 10, 0, 0),
    "modified": datetime(2025, 2, 20, 18, 30, 0),
    "total_time_min": 180, "revision": 1,
}

SOURCES = [
    ("src/00_annotation.md", "md", "Аннотация"),
    ("src/01_intro.md", "md", "Введение"),
    ("src/02_problem.md", "md", "1. Постановка проблемы"),
    ("src/03_model.md", "md", "2. Математическая модель"),
    ("src/04_requirements.md", "md", "3. Требования"),
    ("src/05_architecture.md", "md", "4. Архитектура"),
    ("src/06_example.md", "md", "5. Пример расчёта"),
    ("src/07_conclusion.md", "md", "Заключение"),
    ("src/08_bibliography.md", "md", "Список источников"),
]

STYLE = {
    "top": 2.0, "bottom": 2.0, "left": 2.5, "right": 1.5,
    "font": "Times New Roman", "font_size": 14,
    "line_spacing": 1.0,
    "page_numbers": True, "title_page": False,
    "title_numbered": False, "title_file": "",
}

_RE_CODE_FENCE = re.compile(r"^\s*```")
_RE_HEADING = re.compile(r"^(#{1,6})\s+(.*)$")
_RE_BULLET = re.compile(r"^\s*[-*+]\s+(.*)$")
_RE_NUMBERED = re.compile(r"^\s*(\d+)\.\s+(.*)$")
_RE_INLINE = re.compile(r"(\*\*[^*\n]+\*\*|\*[^*\n]+\*|`[^`\n]+`)")

TEXT_STYLE_KEYS = ("bold", "italic", "underline", "strikethrough",
                   "color", "highlight")


def _add_inline(paragraph, text, style):
    font = style["font"]; fs = style["font_size"]; pos = 0
    for m in _RE_INLINE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = font; r.font.size = Pt(fs)
        tok = m.group(0)
        if tok.startswith("**"):
            r = paragraph.add_run(tok[2:-2]); r.bold = True
            r.font.name = font; r.font.size = Pt(fs)
        elif tok.startswith("*"):
            r = paragraph.add_run(tok[1:-1]); r.italic = True
            r.font.name = font; r.font.size = Pt(fs)
        else:
            r = paragraph.add_run(tok[1:-1])
            r.font.name = "Consolas"; r.font.size = Pt(max(10, fs - 2))
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = font; r.font.size = Pt(fs)


def _add_heading_para(doc, text, style, level=1):
    try:
        p = doc.add_paragraph(style=f"Heading {level}")
    except KeyError:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
    try:
        pPr = p._p.get_or_add_pPr()
        existing = pPr.find(qn('w:outlineLvl'))
        if existing is not None: pPr.remove(existing)
        ol = OxmlElement('w:outlineLvl')
        ol.set(qn('w:val'), str(max(0, level - 1)))
        pPr.append(ol)
    except Exception: pass
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(style["font_size"])
    return p


def _add_body_para(doc, text, style):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.25)
    _add_inline(p, text, style)


def _add_numbered_para(doc, num, text, style):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(f"{num}. ")
    r.font.name = style["font"]; r.font.size = Pt(style["font_size"])
    _add_inline(p, text, style)


def append_markdown(doc, path, style):
    lines = Path(path).read_text(encoding="utf-8").splitlines()
    i, in_code, buf = 0, False, []
    while i < len(lines):
        line = lines[i]
        if _RE_CODE_FENCE.match(line):
            if in_code:
                p = doc.add_paragraph()
                r = p.add_run("\n".join(buf))
                r.font.name = "Consolas"
                r.font.size = Pt(max(10, style["font_size"] - 2))
                buf, in_code = [], False
            else: in_code = True
            i += 1; continue
        if in_code: buf.append(line); i += 1; continue
        m = _RE_HEADING.match(line)
        if m:
            _add_heading_para(doc, m.group(2).strip(), style,
                              level=min(len(m.group(1)), 2))
            i += 1; continue
        m = _RE_BULLET.match(line)
        if m: _add_body_para(doc, "• " + m.group(1), style); i += 1; continue
        m = _RE_NUMBERED.match(line)
        if m: _add_numbered_para(doc, m.group(1), m.group(2), style); i += 1; continue
        if not line.strip(): i += 1; continue
        para = [line]; i += 1
        while (i < len(lines) and lines[i].strip()
               and not _RE_HEADING.match(lines[i])
               and not _RE_BULLET.match(lines[i])
               and not _RE_NUMBERED.match(lines[i])
               and not _RE_CODE_FENCE.match(lines[i])):
            para.append(lines[i]); i += 1
        _add_body_para(doc, " ".join(para), style)


def append_text(doc, path, style):
    for chunk in re.split(r"\n\s*\n", Path(path).read_text(encoding="utf-8")):
        if chunk.strip(): _add_body_para(doc, chunk.strip(), style)


def append_python(doc, path, style):
    try: tree = ast.parse(Path(path).read_text(encoding="utf-8"))
    except SyntaxError: append_text(doc, path, style); return
    mod_doc = ast.get_docstring(tree)
    if mod_doc:
        for chunk in re.split(r"\n\s*\n", mod_doc):
            if chunk.strip(): _add_body_para(doc, chunk.strip(), style)
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            ds = ast.get_docstring(node)
            if ds:
                _add_heading_para(doc, node.name, style, level=2)
                for chunk in re.split(r"\n\s*\n", ds):
                    if chunk.strip(): _add_body_para(doc, chunk.strip(), style)


PARSERS = {"md": append_markdown, "text": append_text, "py": append_python}


def setup_style(doc, style):
    st = doc.styles["Normal"]
    st.font.name = style["font"]
    st.font.size = Pt(style["font_size"])
    rpr = st.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts"); rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), style["font"])
    rfonts.set(qn("w:hAnsi"), style["font"])
    rfonts.set(qn("w:cs"), style["font"])

    for level in range(1, 6):
        try: hs = doc.styles[f"Heading {level}"]
        except KeyError: continue
        hs.font.name = style["font"]
        hs.font.size = Pt(style["font_size"])
        hs.font.bold = True
        try: hs.font.color.rgb = RGBColor(0, 0, 0)
        except Exception: pass
        hs.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hs.paragraph_format.space_before = Pt(12)
        hs.paragraph_format.space_after = Pt(6)
        hs.paragraph_format.keep_with_next = True
        hrpr = hs.element.get_or_add_rPr()
        hrfonts = hrpr.find(qn("w:rFonts"))
        if hrfonts is None:
            hrfonts = OxmlElement("w:rFonts"); hrpr.append(hrfonts)
        hrfonts.set(qn("w:ascii"), style["font"])
        hrfonts.set(qn("w:hAnsi"), style["font"])
        hrfonts.set(qn("w:cs"), style["font"])

    for section in doc.sections:
        section.top_margin = Cm(style["top"])
        section.bottom_margin = Cm(style["bottom"])
        section.left_margin = Cm(style["left"])
        section.right_margin = Cm(style["right"])


def setup_page_numbers(doc, mode):
    if mode == "none": return
    for section in doc.sections:
        if mode == "skip_first":
            section.different_first_page_header_footer = True
        footer = section.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in list(p.runs): r._r.getparent().remove(r._r)
        run = p.add_run()
        for tag, attr, txt in [
            ("w:fldChar", ("w:fldCharType", "begin"), None),
            ("w:instrText", ("xml:space", "preserve"), " PAGE "),
            ("w:fldChar", ("w:fldCharType", "separate"), None),
            ("w:fldChar", ("w:fldCharType", "end"), None)]:
            el = OxmlElement(tag)
            if attr:
                if attr[0].startswith("w:"): el.set(qn(attr[0]), attr[1])
                else: el.set("{http://www.w3.org/XML/1998/namespace}space", attr[1])
            if txt: el.text = txt
            run._r.append(el)
        run.font.name = "Times New Roman"; run.font.size = Pt(12)


def insert_docx_content(target_doc, source_path):
    if not Path(source_path).exists():
        print(f"[!] титульный файл не найден: {source_path}"); return
    source = Document(source_path)
    for para in source.paragraphs:
        p = target_doc.add_paragraph()
        if para.alignment is not None: p.alignment = para.alignment
        for run in para.runs:
            nr = p.add_run(run.text)
            if run.bold: nr.bold = True
            if run.italic: nr.italic = True
            if run.underline: nr.underline = True
            if run.font.name: nr.font.name = run.font.name
            if run.font.size: nr.font.size = run.font.size
        pf, npf = para.paragraph_format, p.paragraph_format
        npf.first_line_indent = pf.first_line_indent
        npf.left_indent = pf.left_indent
        npf.right_indent = pf.right_indent
        npf.space_before = pf.space_before
        npf.space_after = pf.space_after


def set_core_properties(doc, meta):
    cp = doc.core_properties
    cp.title = meta.get("title", "")
    cp.author = meta.get("author", "")
    cp.subject = meta.get("subject", "")
    cp.keywords = meta.get("keywords", "")
    cp.comments = meta.get("comments", "")
    cp.category = meta.get("category", "")
    cp.last_modified_by = meta.get("last_modified_by", "")
    if meta.get("created"): cp.created = meta["created"]
    if meta.get("modified"): cp.modified = meta["modified"]
    if meta.get("revision") is not None: cp.revision = int(meta["revision"])


def set_total_time(docx_path, minutes):
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
    tmp = str(docx_path) + ".tmp"
    with zipfile.ZipFile(docx_path, "r") as zin, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/app.xml":
                tree = etree.fromstring(data)
                el = tree.find(f"{{{ns}}}TotalTime")
                if el is None:
                    el = etree.SubElement(tree, f"{{{ns}}}TotalTime")
                el.text = str(int(minutes))
                data = etree.tostring(tree, xml_declaration=True,
                                      encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    os.replace(tmp, docx_path)


def _iter_all_paragraphs(doc):
    for p in doc.paragraphs: yield p
    for table in doc.tables:
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if id(cell._tc) in seen: continue
                seen.add(id(cell._tc))
                for p in cell.paragraphs: yield p


def _find_paragraph_by_hash(doc, h):
    for para in _iter_all_paragraphs(doc):
        if paragraph_hash(para.text) == h: return para
    return None


def _apply_strikethrough(run):
    rPr = run._r.get_or_add_rPr()
    if rPr.find(qn("w:strike")) is None:
        rPr.append(OxmlElement("w:strike"))


def _apply_highlight(run, color_hex):
    rPr = run._r.get_or_add_rPr()
    for old in rPr.findall(qn("w:shd")):
        rPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex.lstrip("#").upper())
    rPr.append(shd)


def _apply_paragraph_override(para, override, style=None):
    if "alignment" in override:
        para.alignment = ALIGN_MAP.get(override["alignment"])
    if "font" in override or "font_size" in override:
        for run in para.runs:
            if "font" in override: run.font.name = override["font"]
            if "font_size" in override: run.font.size = Pt(int(override["font_size"]))

    text_ov = {k: override.get(k) for k in TEXT_STYLE_KEYS if override.get(k) is not None}
    if text_ov:
        for run in para.runs:
            if text_ov.get("bold") is not None:
                run.bold = bool(text_ov["bold"])
            if text_ov.get("italic") is not None:
                run.italic = bool(text_ov["italic"])
            if text_ov.get("underline") is not None:
                run.underline = bool(text_ov["underline"])
            if text_ov.get("strikethrough"):
                _apply_strikethrough(run)
            if text_ov.get("color"):
                try:
                    run.font.color.rgb = RGBColor.from_string(
                        text_ov["color"].lstrip("#"))
                except Exception: pass
            if text_ov.get("highlight"):
                _apply_highlight(run, text_ov["highlight"])

    if "first_line_indent_cm" in override:
        try: para.paragraph_format.first_line_indent = Cm(float(override["first_line_indent_cm"]))
        except (ValueError, TypeError): pass
    if "line_spacing" in override:
        try: para.paragraph_format.line_spacing = float(override["line_spacing"])
        except (ValueError, TypeError): pass
    fs = style["font_size"] if style else 14
    ls_global = (style.get("line_spacing") if style else 1.0) or 1.0
    ls_para = override.get("line_spacing") or ls_global
    if "space_before_lines" in override:
        try:
            pt = float(override["space_before_lines"]) * fs * ls_para
            para.paragraph_format.space_before = Pt(pt)
        except (ValueError, TypeError): pass
    elif "space_before_pt" in override:
        try: para.paragraph_format.space_before = Pt(float(override["space_before_pt"]))
        except (ValueError, TypeError): pass
    if "space_after_lines" in override:
        try:
            pt = float(override["space_after_lines"]) * fs * ls_para
            para.paragraph_format.space_after = Pt(pt)
        except (ValueError, TypeError): pass
    elif "space_after_pt" in override:
        try: para.paragraph_format.space_after = Pt(float(override["space_after_pt"]))
        except (ValueError, TypeError): pass


def _apply_cell_override(cell, override):
    for para in cell.paragraphs:
        if "alignment" in override:
            para.alignment = ALIGN_MAP.get(override["alignment"])
        if "font" in override or "font_size" in override:
            for run in para.runs:
                if "font" in override: run.font.name = override["font"]
                if "font_size" in override: run.font.size = Pt(int(override["font_size"]))


def _apply_char_overrides(para, ranges):
    """Разбивает runs параграфа по диапазонам char_overrides и применяет стили."""
    if not ranges or not para.runs:
        return

    def styles_at(abs_pos):
        st = {}
        for rng in ranges:
            if rng.get("start", 0) <= abs_pos < rng.get("end", 0):
                for k in TEXT_STYLE_KEYS:
                    if rng.get(k): st[k] = rng[k]
        return st

    segments = []  # (seg_text, base_run, styles)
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
                    segments.append(("".join(seg_chars), run, seg_styles))
                seg_chars = [ch]
                seg_styles = st
            else:
                seg_chars.append(ch)
        if seg_chars:
            segments.append(("".join(seg_chars), run, seg_styles))
        pos += len(text)

    if not segments:
        return

    for run in list(para.runs):
        run._r.getparent().remove(run._r)

    for seg_text, base_run, seg_styles in segments:
        new_run = para.add_run(seg_text)
        if base_run.font.name: new_run.font.name = base_run.font.name
        if base_run.font.size: new_run.font.size = base_run.font.size
        if base_run.bold is not None: new_run.bold = base_run.bold
        if base_run.italic is not None: new_run.italic = base_run.italic
        if base_run.underline is not None: new_run.underline = base_run.underline
        if seg_styles:
            if seg_styles.get("bold"): new_run.bold = True
            if seg_styles.get("italic"): new_run.italic = True
            if seg_styles.get("underline"): new_run.underline = True
            if seg_styles.get("strikethrough"): _apply_strikethrough(new_run)
            if seg_styles.get("color"):
                try:
                    new_run.font.color.rgb = RGBColor.from_string(
                        seg_styles["color"].lstrip("#"))
                except Exception: pass
            if seg_styles.get("highlight"):
                _apply_highlight(new_run, seg_styles["highlight"])


def apply_layout(doc, layout, style=None):
    if layout is None: return
    doc_font = style["font"] if style else "Times New Roman"
    doc_font_size = style["font_size"] if style else 14
    caption_fs = max(8, doc_font_size - 2)

    last_el_per_anchor = {}
    for ins_type, ins in layout.get_all_insertions_sorted():
        anchor_para = _find_paragraph_by_hash(doc, ins["after_hash"])
        if anchor_para is None:
            print(f"[!] якорь не найден: {ins['after_hash'][:12]}"); continue
        anchor_el = last_el_per_anchor.get(ins["after_hash"], anchor_para._element)
        position = ins.get("position", "after")
        last_el = None

        if ins_type == "table":
            csv_p = Path(ins["csv"])
            if not csv_p.is_absolute():
                alt = Path(__file__).resolve().parent / csv_p
                if alt.exists(): csv_p = alt
            if not csv_p.is_file():
                print(f"[!] CSV не найден: {csv_p}"); continue
            tbl_style = layout.get_table_style(ins["csv"])
            caption = ins.get("caption") or ""
            try:
                table, cap_para = create_table(doc, csv_p, tbl_style,
                    caption=caption if caption else None, caption_font_size=caption_fs)
            except Exception as e:
                print(f"[!] table error: {e}"); continue
            tbl_el = table._tbl; p0 = tbl_el.getparent()
            if p0 is not None: p0.remove(tbl_el)
            (anchor_el.addnext if position == "after" else anchor_el.addprevious)(tbl_el)
            last_el = tbl_el
            if cap_para is not None:
                cap_el = cap_para._element; p1 = cap_el.getparent()
                if p1 is not None: p1.remove(cap_el)
                tbl_el.addnext(cap_el); last_el = cap_el

        elif ins_type == "image":
            img_p = Path(ins["image"])
            if not img_p.is_absolute():
                alt = Path(__file__).resolve().parent / img_p
                if alt.exists(): img_p = alt
            if not img_p.is_file():
                print(f"[!] image не найден: {img_p}"); continue
            caption = ins.get("caption") or ""
            try:
                img_para, cap_para = create_image(doc, img_p,
                    width_cm=ins.get("width_cm"), alignment=ins.get("alignment", "center"),
                    caption=caption if caption else "", caption_font_size=caption_fs,
                    doc_font=doc_font)
            except Exception as e:
                print(f"[!] image error: {e}"); continue
            img_el = img_para._element; p0 = img_el.getparent()
            if p0 is not None: p0.remove(img_el)
            (anchor_el.addnext if position == "after" else anchor_el.addprevious)(img_el)
            last_el = img_el
            if cap_para is not None:
                cap_el = cap_para._element; p1 = cap_el.getparent()
                if p1 is not None: p1.remove(cap_el)
                img_el.addnext(cap_el); last_el = cap_el

        elif ins_type == "formula":
            latex = (ins.get("latex") or "").strip()
            if not latex: continue
            caption = ins.get("caption") or ""
            try:
                f_para, cap_para = add_formula(doc, latex,
                    alignment=ins.get("alignment", "center"),
                    caption=caption if caption else "", caption_font_size=caption_fs,
                    doc_font=doc_font)
            except Exception as e:
                print(f"[!] formula error: {e}"); continue
            if f_para is None: continue
            f_el = f_para._element; p0 = f_el.getparent()
            if p0 is not None: p0.remove(f_el)
            (anchor_el.addnext if position == "after" else anchor_el.addprevious)(f_el)
            last_el = f_el
            if cap_para is not None:
                cap_el = cap_para._element; p1 = cap_el.getparent()
                if p1 is not None: p1.remove(cap_el)
                f_el.addnext(cap_el); last_el = cap_el

        if last_el is not None: last_el_per_anchor[ins["after_hash"]] = last_el

    cell_text_ov = layout.data.get("cell_text_overrides", {})
    if cell_text_ov:
        for key, text in cell_text_ov.items():
            parts = key.split(":")
            if len(parts) != 3: continue
            try: ti, ri, ci = int(parts[0]), int(parts[1]), int(parts[2])
            except ValueError: continue
            if ti >= len(doc.tables): continue
            table = doc.tables[ti]
            if ri >= len(table.rows): continue
            row = table.rows[ri]
            if ci >= len(row.cells): continue
            cell = row.cells[ci]; para = cell.paragraphs[0]
            if para.runs:
                para.runs[0].text = text
                for r in para.runs[1:]: r._r.getparent().remove(r._r)
            else:
                run = para.add_run(text)
                run.font.name = doc_font; run.font.size = Pt(doc_font_size)

    cell_ov = layout.data.get("cell_overrides", {})
    if cell_ov:
        for idx, table in enumerate(doc.tables):
            for r_idx, row in enumerate(table.rows):
                for c_idx, cell in enumerate(row.cells):
                    key = f"{idx}:{r_idx}:{c_idx}"
                    override = cell_ov.get(key)
                    if override: _apply_cell_override(cell, override)

    for para in doc.paragraphs:
        h = paragraph_hash(para.text)
        if not h: continue
        override = layout.get_paragraph_override(h)
        if not override: continue
        if override.get("deleted"):
            el = para._element
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
            continue
        _apply_paragraph_override(para, override, style=style)

    char_ov = layout.data.get("char_overrides", {})
    if char_ov:
        for para in doc.paragraphs:
            h = paragraph_hash(para.text)
            if not h: continue
            ranges = char_ov.get(h)
            if ranges:
                _apply_char_overrides(para, ranges)


def apply_paragraph_order(doc, layout):
    """Переставляет top-level абзацы согласно layout.paragraph_order."""
    if layout is None: return
    order = layout.data.get("paragraph_order") or []
    if not order: return

    from docx.text.paragraph import Paragraph
    body = doc.element.body

    paras = []
    for child in list(body.iterchildren()):
        if child.tag.endswith("}p"):
            p = Paragraph(child, doc)
            h = paragraph_hash(p.text)
            paras.append((h, child))
    if not paras: return

    by_hash = {}
    for h, el in paras:
        by_hash.setdefault(h, []).append(el)

    new_paras = []
    used = set()
    for h in order:
        if h in by_hash:
            for el in by_hash[h]:
                if id(el) not in used:
                    new_paras.append(el)
                    used.add(id(el))
                    break
    for h, el in paras:
        if id(el) not in used:
            new_paras.append(el)

    non_paras = [c for c in body.iterchildren() if not c.tag.endswith("}p")]
    first_non = non_paras[0] if non_paras else None

    for _, el in paras:
        body.remove(el)
    for el in new_paras:
        if first_non is not None:
            first_non.addprevious(el)
        else:
            body.append(el)


def assemble(output_path, sources=None, meta=None, style=None, layout=None):
    src = sources if sources is not None else SOURCES
    m = meta if meta is not None else META
    st = style if style is not None else STYLE
    doc = Document(); setup_style(doc, st)

    if st.get("title_page"):
        tf = st.get("title_file") or ""
        if tf: insert_docx_content(doc, tf)
        doc.add_page_break()

    for path, kind, title in src:
        p = Path(path)
        if not p.exists():
            print(f"[!] пропущен: {path}"); continue
        if title: _add_heading_para(doc, title, st, level=1)
        PARSERS[kind](doc, p, st)

    if layout is not None:
        apply_paragraph_order(doc, layout)
        apply_layout(doc, layout, style=st)

    if st.get("line_spacing"):
        ls = float(st["line_spacing"])
        for para in doc.paragraphs:
            if layout is not None:
                h = paragraph_hash(para.text)
                if h:
                    ov = layout.get_paragraph_override(h)
                    if "line_spacing" in ov: continue
            try: para.paragraph_format.line_spacing = ls
            except (ValueError, TypeError): pass

    if st.get("page_numbers"):
        if st.get("title_page") and not st.get("title_numbered"):
            setup_page_numbers(doc, "skip_first")
        else: setup_page_numbers(doc, "all")

    set_core_properties(doc, m)
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    set_total_time(output_path, m["total_time_min"])
    print(f"[+] собрано: {output_path}")


def update_meta_only(path, overrides):
    if not Path(path).exists(): print(f"[!] не найден: {path}"); return
    doc = Document(path); cp = doc.core_properties
    if overrides.get("created"): cp.created = overrides["created"]
    if overrides.get("modified"): cp.modified = overrides["modified"]
    if overrides.get("revision") is not None: cp.revision = int(overrides["revision"])
    if overrides.get("title") is not None: cp.title = overrides["title"]
    if overrides.get("author") is not None: cp.author = overrides["author"]
    if overrides.get("last_modified_by") is not None:
        cp.last_modified_by = overrides["last_modified_by"]
    doc.save(path)
    if overrides.get("total_time_min") is not None:
        set_total_time(path, overrides["total_time_min"])
    print(f"[+] метаданные: {path}")


def verify(path):
    doc = Document(path); cp = doc.core_properties
    for label, val in [("Title", cp.title), ("Author", cp.author),
                       ("LastModifiedBy", cp.last_modified_by),
                       ("Created", cp.created), ("Modified", cp.modified),
                       ("Revision", cp.revision)]:
        print(f"{label:14}: {val}")
    with zipfile.ZipFile(path) as z:
        if "docProps/app.xml" in z.namelist():
            ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            tree = etree.fromstring(z.read("docProps/app.xml"))
            el = tree.find(f"{{{ns}}}TotalTime")
            print(f"TotalTime     : {el.text if el is not None else '—'}")


def _dt(s): return datetime.strptime(s, "%Y-%m-%d %H:%M:%S") if s else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--meta-only", action="store_true")
    ap.add_argument("--verify", metavar="FILE")
    ap.add_argument("--file", default=str(OUTPUT_DOCX))
    ap.add_argument("--created", type=_dt); ap.add_argument("--modified", type=_dt)
    ap.add_argument("--total-time", type=int); ap.add_argument("--revision", type=int)
    ap.add_argument("--title"); ap.add_argument("--author")
    ap.add_argument("--last-modified-by"); ap.add_argument("--layout")
    args = ap.parse_args()
    if args.verify: verify(args.verify); return
    overrides = {"created": args.created, "modified": args.modified,
                 "total_time_min": args.total_time, "revision": args.revision,
                 "title": args.title, "author": args.author,
                 "last_modified_by": args.last_modified_by}
    if args.meta_only: update_meta_only(args.file, overrides)
    else:
        for k, v in overrides.items():
            if v is not None: META[k] = v
        layout_obj = LayoutConfig.load(Path(args.layout)) if args.layout else None
        assemble(args.file, layout=layout_obj)


if __name__ == "__main__":
    main()