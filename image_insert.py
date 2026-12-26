#!/usr/bin/env python3
"""image_insert.py — вставка изображений в .docx."""

from pathlib import Path

from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


ALIGN_MAP = {
    "left":    WD_ALIGN_PARAGRAPH.LEFT,
    "center":  WD_ALIGN_PARAGRAPH.CENTER,
    "right":   WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

SUPPORTED_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tiff", ".tif"}


def is_supported(path):
    return Path(path).suffix.lower() in SUPPORTED_EXT


def create_image(doc, image_path, width_cm=None, alignment="center",
                 caption="", caption_font_size=None, doc_font="Times New Roman"):
    """
    Создаёт изображение в конце документа, опционально с подписью.
    Возвращает (image_para, caption_para or None).
    """
    path = Path(image_path)
    if not path.is_file():
        raise FileNotFoundError(f"Изображение не найдено: {path}")

    p = doc.add_paragraph()
    p.alignment = ALIGN_MAP.get(alignment, WD_ALIGN_PARAGRAPH.CENTER)
    run = p.add_run()
    kwargs = {}
    if width_cm is not None and float(width_cm) > 0:
        kwargs["width"] = Cm(float(width_cm))
    run.add_picture(str(path), **kwargs)

    caption_para = None
    if caption:
        caption_para = doc.add_paragraph()
        caption_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_fs = caption_font_size if caption_font_size else 12
        cap_run = caption_para.add_run(caption)
        cap_run.font.name = doc_font
        cap_run.font.size = Pt(cap_fs)
        caption_para.paragraph_format.space_before = Pt(3)
        # Изображение держится с подписью
        p.paragraph_format.keep_with_next = True

    return p, caption_para