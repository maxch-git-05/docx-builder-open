#!/usr/bin/env python3
"""layout_config.py — переопределения, таблицы, изображения, формулы, ячейки."""

import hashlib
import json
from pathlib import Path


def paragraph_hash(text):
    if not text:
        return ""
    norm = text.lower()
    norm = norm.replace("\u00a0", " ")
    norm = norm.replace("\ufb01", "fi").replace("\ufb02", "fl")
    norm = " ".join(norm.split())
    if not norm:
        return ""
    return hashlib.sha1(norm.encode("utf-8")).hexdigest()[:16]


def default_table_style():
    return {
        "font": "Times New Roman",
        "font_size": 12,
        "alignment": "center",
        "borders": True,
        "header_bold": True,
    }


class LayoutConfig:
    def __init__(self, path=None):
        self.path = Path(path) if path else None
        self.data = {
            "table_styles": {},
            "table_insertions": [],
            "image_insertions": [],
            "formula_insertions": [],
            "paragraph_overrides": {},
            "cell_overrides": {},
            "cell_text_overrides": {},
            "imported_csvs": {},
            "imported_images": {},
            "_seq": 0,
        }

    @classmethod
    def load(cls, path):
        cfg = cls(path)
        if cfg.path and cfg.path.exists():
            try:
                with open(cfg.path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    for k in cfg.data:
                        if k in loaded:
                            cfg.data[k] = loaded[k]
            except (json.JSONDecodeError, OSError) as e:
                print(f"[!] layout load error: {e}")

        # Миграция
        if "cell_overrides" not in cfg.data:
            cfg.data["cell_overrides"] = {}
        if "cell_text_overrides" not in cfg.data:
            cfg.data["cell_text_overrides"] = {}
        if "formula_insertions" not in cfg.data:
            cfg.data["formula_insertions"] = []
        max_seq = cfg.data.get("_seq", 0)
        for key in ("table_insertions", "image_insertions", "formula_insertions"):
            for ins in cfg.data.get(key, []):
                if "_seq" not in ins:
                    max_seq += 1
                    ins["_seq"] = max_seq
                if "caption" not in ins:
                    ins["caption"] = ""
        cfg.data["_seq"] = max_seq
        return cfg

    def save(self):
        if not self.path:
            return
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with open(self.path, "w", encoding="utf-8") as f:
            json.dump(self.data, f, indent=2, ensure_ascii=False)

    @staticmethod
    def default_table_style():
        return default_table_style()

    # ---------- tables ----------

    def get_table_style(self, csv_path):
        return self.data["table_styles"].get(str(csv_path), default_table_style())

    def set_table_style(self, csv_path, style):
        self.data["table_styles"][str(csv_path)] = style

    def add_table_insertion(self, csv_path, after_hash, position="after", caption=""):
        self.data["_seq"] = self.data.get("_seq", 0) + 1
        self.data["table_insertions"].append({
            "csv": str(csv_path), "after_hash": after_hash,
            "position": position, "caption": caption,
            "_seq": self.data["_seq"],
        })

    def remove_table_insertion(self, index):
        if 0 <= index < len(self.data["table_insertions"]):
            del self.data["table_insertions"][index]

    def set_table_insertion_caption(self, index, caption):
        if 0 <= index < len(self.data["table_insertions"]):
            self.data["table_insertions"][index]["caption"] = caption

    # ---------- images ----------

    def add_image_insertion(self, image_path, after_hash, position="after",
                            caption="", width_cm=None, alignment="center"):
        self.data["_seq"] = self.data.get("_seq", 0) + 1
        self.data["image_insertions"].append({
            "image": str(image_path), "after_hash": after_hash,
            "position": position, "caption": caption,
            "width_cm": width_cm, "alignment": alignment,
            "_seq": self.data["_seq"],
        })

    def remove_image_insertion(self, index):
        if 0 <= index < len(self.data["image_insertions"]):
            del self.data["image_insertions"][index]

    def set_image_insertion_props(self, index, caption=None, width_cm=None, alignment=None):
        if 0 <= index < len(self.data["image_insertions"]):
            ins = self.data["image_insertions"][index]
            if caption is not None: ins["caption"] = caption
            if width_cm is not None: ins["width_cm"] = width_cm
            if alignment is not None: ins["alignment"] = alignment

    # ---------- formulas ----------

    def add_formula_insertion(self, latex, after_hash, position="after",
                              caption="", alignment="center"):
        self.data["_seq"] = self.data.get("_seq", 0) + 1
        self.data["formula_insertions"].append({
            "latex": latex, "after_hash": after_hash,
            "position": position, "caption": caption,
            "alignment": alignment, "_seq": self.data["_seq"],
        })

    def remove_formula_insertion(self, index):
        if 0 <= index < len(self.data["formula_insertions"]):
            del self.data["formula_insertions"][index]

    # ---------- unified ----------

    def get_all_insertions_sorted(self):
        all_ins = []
        for ins in self.data.get("table_insertions", []):
            all_ins.append(("table", ins))
        for ins in self.data.get("image_insertions", []):
            all_ins.append(("image", ins))
        for ins in self.data.get("formula_insertions", []):
            all_ins.append(("formula", ins))
        all_ins.sort(key=lambda x: x[1].get("_seq", 0))
        return all_ins

    # ---------- paragraph overrides ----------

    def get_paragraph_override(self, text_hash):
        return self.data["paragraph_overrides"].get(text_hash, {})

    def set_paragraph_override(self, text_hash, override):
        if override:
            self.data["paragraph_overrides"][text_hash] = override
        else:
            self.data["paragraph_overrides"].pop(text_hash, None)

    # ---------- cell overrides (position-based) ----------

    def get_cell_override(self, key):
        return self.data.get("cell_overrides", {}).get(key, {})

    def set_cell_override(self, key, override):
        if override:
            self.data.setdefault("cell_overrides", {})[key] = override
        else:
            self.data.setdefault("cell_overrides", {}).pop(key, None)

    # ---------- cell text overrides ----------

    def set_cell_text_override(self, key, text):
        self.data.setdefault("cell_text_overrides", {})[key] = text

    def get_cell_text_override(self, key):
        return self.data.get("cell_text_overrides", {}).get(key)

    # ---------- imports ----------

    def import_csv(self, csv_path, n_rows, n_cols):
        key = str(csv_path)
        self.data.setdefault("imported_csvs", {})[key] = {
            "n_rows": n_rows, "n_cols": n_cols,
        }
        if key not in self.data["table_styles"]:
            self.data["table_styles"][key] = default_table_style()

    def remove_imported_csv(self, csv_path):
        key = str(csv_path)
        self.data.get("imported_csvs", {}).pop(key, None)
        self.data["table_insertions"] = [
            ins for ins in self.data.get("table_insertions", [])
            if ins.get("csv") != key
        ]

    def get_imported_csvs(self):
        return self.data.get("imported_csvs", {})

    def import_image(self, image_path):
        self.data.setdefault("imported_images", {})[str(image_path)] = {"imported": True}

    def remove_imported_image(self, image_path):
        key = str(image_path)
        self.data.get("imported_images", {}).pop(key, None)
        self.data["image_insertions"] = [
            ins for ins in self.data.get("image_insertions", [])
            if ins.get("image") != key
        ]

    def get_imported_images(self):
        return self.data.get("imported_images", {})