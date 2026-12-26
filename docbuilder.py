#!/usr/bin/env python3
"""docbuilder.py — GUI для сборки .docx (v16)."""
import io, os, sys, re, json, time, uuid, tempfile, traceback
from pathlib import Path
from datetime import datetime
from layout_config import LayoutConfig, paragraph_hash
from csv_table import read_csv
from image_insert import is_supported as image_supported
try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
except ImportError:
    print("ОШИБКА: tkinter недоступен."); sys.exit(1)

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

try:
    import assemble
    from docx import Document
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    from docx.oxml.ns import qn as _qn
except ImportError as e:
    _r = tk.Tk(); _r.withdraw()
    messagebox.showerror("Ошибка запуска", str(e)); sys.exit(1)

try:
    from tkwry import WebView
except ImportError:
    _r = tk.Tk(); _r.withdraw()
    messagebox.showerror("Ошибка запуска", "Не установлен tkwry.\npip install tkwry")
    sys.exit(1)

try:
    from html_renderer import render_docx_to_html
except ImportError as e:
    _r = tk.Tk(); _r.withdraw()
    messagebox.showerror("Ошибка запуска", f"html_renderer: {e}"); sys.exit(1)

FONTS = ["Times New Roman", "Arial", "Calibri", "Cambria", "Georgia",
         "Verdana", "Tahoma", "Courier New", "Consolas", "Liberation Serif"]
AUTO_REFRESH_DELAY_MS = 200
PREVIEW_HTML = _HERE / "_preview.html"
MATHJAX_REL = "mathjax/es5/tex-mml-chtml.js"
POLL_INTERVAL_MS = 250
CLICK_DEDUP_SEC = 1.5
CLICK_PREFIX = "__CLICK__:"
TEXT_COLORS = ["", "#000000", "#404040", "#808080", "#C00000",
               "#FF0000", "#FF6600", "#FFC000", "#FFFF00", "#00B050",
               "#00B0F0", "#0070C0", "#7030A0"]
HIGHLIGHT_COLORS = ["", "#FFFF00", "#00FF00", "#00FFFF", "#FF00FF",
                    "#FFC0CB", "#FFA500", "#FFFFFF", "#C0C0C0",
                    "#90EE90", "#ADD8E6", "#FFD700"]

def ext_to_kind(p):
    return {".md": "md", ".txt": "text", ".py": "py"}.get(Path(p).suffix.lower())

def filename_to_title(name):
    stem = Path(name).stem
    stem = re.sub(r"^\d+[_\-\s.]*", "", stem)
    stem = stem.replace("_", " ").replace("-", " ").strip()
    return stem.capitalize() if stem else Path(name).stem

def str_to_dt(s):
    if not s or not s.strip(): return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try: return datetime.strptime(s.strip(), fmt)
        except ValueError: continue
    raise ValueError(f"Неверный формат даты: {s!r}")

def extract_docx_paragraphs(doc):
    """Обход body в порядке документа: абзацы, таблицы, формулы."""
    paras = []
    table_idx = 0
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}p'):
            para = Paragraph(child, doc)
            is_formula = bool(child.findall('.//' + _qn('m:oMath')))
            t = para.text
            if is_formula:
                paras.append({"hash": f"formula:{len(paras)}",
                              "text": "[формула]", "text_norm": "[формула]",
                              "is_cell": False, "is_formula": True,
                              "table_idx": None, "row": None, "col": None})
            elif t.strip():
                paras.append({"hash": paragraph_hash(t), "text": t,
                              "text_norm": " ".join(t.lower().split()),
                              "is_cell": False, "is_formula": False,
                              "table_idx": None, "row": None, "col": None})
        elif child.tag.endswith('}tbl'):
            table = Table(child, doc)
            for ridx, row in enumerate(table.rows):
                seen = set()
                for cidx, cell in enumerate(row.cells):
                    tc_id = id(cell._tc)
                    if tc_id in seen: continue
                    seen.add(tc_id)
                    for para in cell.paragraphs:
                        t = para.text
                        if t.strip():
                            paras.append({"hash": paragraph_hash(t), "text": t,
                                          "text_norm": " ".join(t.lower().split()),
                                          "is_cell": True, "is_formula": False,
                                          "table_idx": table_idx, "row": ridx, "col": cidx})
            table_idx += 1
    return paras

class FindReplaceDialog(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent); self.app = app
        self.title("Найти и заменить"); self.geometry("460x290")
        frm = ttk.Frame(self, padding=10); frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="Найти:").pack(anchor=tk.W)
        self.v_find = tk.StringVar(); ttk.Entry(frm, textvariable=self.v_find).pack(fill=tk.X)
        ttk.Label(frm, text="Заменить на:").pack(anchor=tk.W, pady=(8, 0))
        self.v_replace = tk.StringVar(); ttk.Entry(frm, textvariable=self.v_replace).pack(fill=tk.X)
        self.v_case = tk.BooleanVar(value=False)
        ttk.Checkbutton(frm, text="Учитывать регистр", variable=self.v_case).pack(anchor=tk.W, pady=(8, 0))
        btns = ttk.Frame(frm); btns.pack(fill=tk.X, pady=(12, 0))
        ttk.Button(btns, text="Найти", command=self.do_find).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Заменить всё", command=self.do_replace_all).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT, padx=2)
        self.v_result = tk.StringVar()
        ttk.Label(frm, textvariable=self.v_result, foreground="#555").pack(anchor=tk.W, pady=(8, 0))

    def _find_in_sources(self, search, case_sensitive=False):
        results = []
        for path, kind, title in self.app._collect_sources():
            if kind not in ("md", "text"): continue
            fp = Path(path)
            if not fp.is_file(): continue
            content = fp.read_text(encoding="utf-8")
            c = content.count(search) if case_sensitive else content.lower().count(search.lower())
            if c: results.append((fp, c))
        return results

    def do_find(self):
        search = self.v_find.get()
        if not search: return
        results = self._find_in_sources(search, self.v_case.get())
        total = sum(c for _, c in results)
        self.v_result.set(f"Найдено {total} в {len(results)} файлах" if total else "Не найдено")

    def do_replace_all(self):
        search = self.v_find.get(); replace = self.v_replace.get()
        if not search: return
        total = 0
        for path, kind, title in self.app._collect_sources():
            if kind not in ("md", "text"): continue
            fp = Path(path)
            if not fp.is_file(): continue
            content = fp.read_text(encoding="utf-8")
            if self.v_case.get():
                cnt = content.count(search); new_content = content.replace(search, replace)
            else:
                pat = re.compile(re.escape(search), re.IGNORECASE)
                cnt = len(pat.findall(content)); new_content = pat.sub(replace, content)
            if cnt: fp.write_text(new_content, encoding="utf-8"); total += cnt
        self.v_result.set(f"Заменено: {total}")
        if total: self.app._schedule_auto_refresh()

class RestoreDialog(tk.Toplevel):
    """Диалог восстановления удалённых абзацев с мультивыбором."""
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Восстановить удалённые абзацы")
        self.geometry("720x480")
        deleted = []
        for h, ov in (app._layout.data.get("paragraph_overrides", {}) or {}).items():
            if ov.get("deleted"):
                txt = ov.get("deleted_text") or "(текст не сохранён)"
                deleted.append((h, txt, ov))
        frm = ttk.Frame(self, padding=10); frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm,
                  text="Ctrl/Shift+клик — мультивыбор. Восстановленные абзацы встанут "
                       "на прежние места с сохранённым оформлением.",
                  wraplength=680, foreground="#555").pack(anchor=tk.W)
        tf = ttk.Frame(frm); tf.pack(fill=tk.BOTH, expand=True, pady=(6, 6))
        self.tree = ttk.Treeview(tf, columns=("idx", "text"),
                                 show="headings", selectmode="extended", height=15)
        self.tree.heading("idx", text="#")
        self.tree.heading("text", text="Текст удалённого абзаца")
        self.tree.column("idx", width=40, anchor=tk.CENTER)
        self.tree.column("text", width=610)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb = ttk.Scrollbar(tf, orient=tk.VERTICAL, command=self.tree.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.configure(yscrollcommand=sb.set)
        if not deleted:
            ttk.Label(frm, text="Удалённых абзацев нет.",
                      foreground="#900").pack(anchor=tk.W, pady=6)
        for i, (h, txt, _ov) in enumerate(deleted, 1):
            preview = (txt[:150] + "…") if len(txt) > 150 else txt
            preview = preview.replace("\n", " ")
            self.tree.insert("", "end", iid=h, values=(i, preview or "(пусто)"))
        btns = ttk.Frame(frm); btns.pack(fill=tk.X)
        ttk.Button(btns, text="↩ Восстановить выбранное",
                   command=self.restore_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Восстановить всё",
                   command=self.restore_all).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Закрыть",
                   command=self.destroy).pack(side=tk.RIGHT, padx=2)

    def restore_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите абзацы"); return
        n = self.app._restore_deleted_by_hashes(list(sel))
        if n: self.destroy()

    def restore_all(self):
        hashes = list(self.tree.get_children())
        if not hashes: return
        n = self.app._restore_deleted_by_hashes(hashes)
        if n: self.destroy()

class DocBuilderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DOCX Builder")
        self.root.geometry("1300x850")
        self.root.minsize(1000, 650)
        self._webview = None
        self._placeholder_label = None
        self._preview_frame = None
        self._structure_items = []
        self._selected_paragraphs = []
        self._preview_ready = False
        self._rendering = False
        self._edit_hash = None
        self._edit_is_cell = False
        self._edit_original_text = ""
        self._edit_original_cell_text = ""
        self._layout = None
        self._docx_paragraphs = []
        self._auto_refresh_timer = None
        self._refresh_pending = False
        self._dirty_anchor_hash = None
        self._pending_overrides = {}
        self._suppress_field_trace = False
        self._drag_item = None
        self._drag_start_y = 0
        self._dragging = False
        self._drag_last_target = None
        self._palette_refreshers = []
        self._last_click_key = None
        self._last_click_time = 0.0
        self._last_title_seen = None
        self._last_url_seen = None
        self._last_struct_sel_idx = None
        self._edit_multi_select_var = None
        self._init_vars()
        self._build_ui()
        self._bind_keys()
        self._install_edit_traces()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _init_vars(self):
        self.v_src_type = tk.StringVar(value="file")
        self.v_src_path = tk.StringVar(value=str(_HERE / "article.md"))
        self.v_output = tk.StringVar(value="output.docx")
        self.v_top = tk.DoubleVar(value=2.0); self.v_bottom = tk.DoubleVar(value=2.0)
        self.v_left = tk.DoubleVar(value=2.5); self.v_right = tk.DoubleVar(value=1.5)
        self.v_font = tk.StringVar(value="Times New Roman")
        self.v_font_size = tk.IntVar(value=14)
        self.v_line_spacing = tk.DoubleVar(value=1.0)
        self.v_page_numbers = tk.BooleanVar(value=True)
        self.v_title_page = tk.BooleanVar(value=False)
        self.v_title_numbered = tk.BooleanVar(value=False)
        self.v_title_file = tk.StringVar(value="")
        self.v_meta_title = tk.StringVar(value=""); self.v_meta_author = tk.StringVar(value="")
        self.v_meta_subject = tk.StringVar(value=""); self.v_meta_keywords = tk.StringVar(value="")
        self.v_meta_created = tk.StringVar(value="2025-01-10 10:00:00")
        self.v_meta_modified = tk.StringVar(value="2025-02-20 18:30:00")
        self.v_meta_revision = tk.IntVar(value=1); self.v_meta_time = tk.IntVar(value=180)
        self.v_auto_refresh = tk.BooleanVar(value=True)
        self.v_status = tk.StringVar(value="Готово")

    def _install_edit_traces(self):
        """Вешаем trace на поля редактирования — чтобы копить pending и обновлять канву."""
        for var in (self._edit_align_var, self._edit_font_var, self._edit_size_var,
                    self._edit_weight_var, self._edit_italic_var, self._edit_deco_var,
                    self._edit_color_var, self._edit_hl_var,
                    self._edit_line_spacing_var, self._edit_space_before_var,
                    self._edit_space_after_var):
            try:
                var.trace_add("write", self._on_edit_field_change)
            except Exception:
                pass

    def _build_ui(self):
        self._build_menu()
        main = ttk.Frame(self.root, padding=6); main.pack(fill=tk.BOTH, expand=True)
        paned = ttk.PanedWindow(main, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)
        left = ttk.Frame(paned, padding=(0, 0, 6, 0)); paned.add(left, weight=1)
        self._build_settings(left)
        right = ttk.Frame(paned); paned.add(right, weight=2)
        self._build_preview(right)
        bottom = ttk.Frame(main); bottom.pack(fill=tk.X, pady=(6, 0))
        self._build_bottom(bottom)
        self._ensure_layout_loaded()
        self._refresh_tables_tree(); self._refresh_images_tree()
        self._refresh_formulas_tree(); self._refresh_imported_tree()
        self._refresh_imported_images_tree()

    def _build_menu(self):
        menu = tk.Menu(self.root); self.root.config(menu=menu)
        m = tk.Menu(menu, tearoff=0)
        m.add_command(label="Загрузить конфигурацию...", command=self.load_preset)
        m.add_command(label="Сохранить конфигурацию...", command=self.save_preset)
        m.add_separator(); m.add_command(label="Выход", command=self._on_close)
        menu.add_cascade(label="Файл", menu=m)
        m2 = tk.Menu(menu, tearoff=0)
        m2.add_command(label="Обновить предпросмотр (F5)", command=self.do_preview)
        m2.add_command(label="Построить (Ctrl+S)", command=self.do_build)
        m2.add_separator()
        m2.add_command(label="Найти и заменить (Ctrl+F)", command=self._open_find_replace)
        menu.add_cascade(label="Правка", menu=m2)
        m3 = tk.Menu(menu, tearoff=0)
        m3.add_command(label="О программе", command=self.show_about)
        menu.add_cascade(label="Справка", menu=m3)

    def _build_settings(self, parent):
        nb = ttk.Notebook(parent); nb.pack(fill=tk.BOTH, expand=True)
        for title, fn in [("Источник", self._tab_source), ("Оформление", self._tab_layout),
                          ("Титульный", self._tab_title), ("Метаданные", self._tab_meta),
                          ("Таблицы", self._tab_tables), ("Изображения", self._tab_images),
                          ("Формулы", self._tab_formulas), ("Структура", self._tab_structure),
                          ("Редактирование", self._tab_edit)]:
            f = ttk.Frame(nb, padding=10); nb.add(f, text=title); fn(f)

    def _tab_source(self, parent):
        ttk.Label(parent, text="Источник:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        f1 = ttk.Frame(parent); f1.pack(fill=tk.X, pady=(4, 8))
        ttk.Radiobutton(f1, text="Один файл", variable=self.v_src_type, value="file",
                        command=self._on_settings_changed).pack(anchor=tk.W)
        ttk.Radiobutton(f1, text="Папка с файлами", variable=self.v_src_type, value="folder",
                        command=self._on_settings_changed).pack(anchor=tk.W)
        ttk.Label(parent, text="Путь:").pack(anchor=tk.W, pady=(8, 2))
        f2 = ttk.Frame(parent); f2.pack(fill=tk.X)
        e2 = ttk.Entry(f2, textvariable=self.v_src_path)
        e2.pack(side=tk.LEFT, fill=tk.X, expand=True)
        e2.bind("<FocusOut>", lambda _: self._on_settings_changed())
        ttk.Button(f2, text="...", width=3, command=self.browse_source).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Separator(parent).pack(fill=tk.X, pady=12)
        ttk.Label(parent, text="Итоговый файл:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        f3 = ttk.Frame(parent); f3.pack(fill=tk.X, pady=(4, 0))
        ttk.Entry(f3, textvariable=self.v_output).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(f3, text="...", width=3, command=self.browse_output).pack(side=tk.LEFT, padx=(4, 0))

    def _tab_layout(self, parent):
        ttk.Label(parent, text="Отступы страницы (см):", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        gf = ttk.Frame(parent); gf.pack(fill=tk.X, pady=(6, 12))
        for row, (label, var) in enumerate([("Сверху:", self.v_top), ("Снизу:", self.v_bottom),
                                            ("Слева:", self.v_left), ("Справа:", self.v_right)]):
            ttk.Label(gf, text=label).grid(row=row, column=0, sticky=tk.W, pady=2, padx=(0, 6))
            sp = ttk.Spinbox(gf, from_=0, to=10, increment=0.25, textvariable=var, width=8)
            sp.grid(row=row, column=1, sticky=tk.W, pady=2)
            sp.bind("<FocusOut>", lambda _: self._on_settings_changed())
        ttk.Separator(parent).pack(fill=tk.X, pady=6)
        ttk.Label(parent, text="Шрифт:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        ff = ttk.Frame(parent); ff.pack(fill=tk.X, pady=(6, 12))
        ttk.Label(ff, text="Гарнитура:").grid(row=0, column=0, sticky=tk.W, pady=2)
        cb = ttk.Combobox(ff, textvariable=self.v_font, values=FONTS, width=22, state="readonly")
        cb.grid(row=0, column=1, padx=(6, 0), pady=2)
        cb.bind("<<ComboboxSelected>>", lambda _: self._on_settings_changed())
        ttk.Label(ff, text="Кегль:").grid(row=1, column=0, sticky=tk.W, pady=2)
        sp2 = ttk.Spinbox(ff, from_=6, to=72, increment=1, textvariable=self.v_font_size, width=6)
        sp2.grid(row=1, column=1, sticky=tk.W, padx=(6, 0), pady=2)
        sp2.bind("<FocusOut>", lambda _: self._on_settings_changed())
        ttk.Separator(parent).pack(fill=tk.X, pady=6)
        ttk.Label(parent, text="Межстрочный (весь док, кроме таблиц):",
                  font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        row = ttk.Frame(parent); row.pack(fill=tk.X, pady=4)
        ttk.Label(row, text="Множитель:").pack(side=tk.LEFT)
        ttk.Spinbox(row, from_=0.8, to=3.0, increment=0.1,
                    textvariable=self.v_line_spacing, width=6).pack(side=tk.LEFT, padx=4)
        ttk.Separator(parent).pack(fill=tk.X, pady=6)
        ttk.Checkbutton(parent, text="Нумеровать страницы", variable=self.v_page_numbers,
                        command=self._on_settings_changed).pack(anchor=tk.W)
        ttk.Separator(parent).pack(fill=tk.X, pady=8)
        ttk.Checkbutton(parent, text="Авто-обновление предпросмотра",
                        variable=self.v_auto_refresh).pack(anchor=tk.W)

    def _tab_title(self, parent):
        ttk.Checkbutton(parent, text="Создавать титульный лист", variable=self.v_title_page,
                        command=self._toggle_title).pack(anchor=tk.W)
        self._title_frame = ttk.Frame(parent); self._title_frame.pack(fill=tk.X, pady=(12, 0))
        ttk.Checkbutton(self._title_frame, text="Нумеровать титульный",
                        variable=self.v_title_numbered).pack(anchor=tk.W)
        ttk.Label(self._title_frame, text="Файл .docx:").pack(anchor=tk.W, pady=(12, 2))
        f = ttk.Frame(self._title_frame); f.pack(fill=tk.X)
        e_title = ttk.Entry(f, textvariable=self.v_title_file)
        e_title.pack(side=tk.LEFT, fill=tk.X, expand=True)
        e_title.bind("<FocusOut>", lambda _: self._on_settings_changed())
        ttk.Button(f, text="...", width=3,
                   command=self.browse_title_file).pack(side=tk.LEFT, padx=(4, 0))
        self._toggle_title()

    def _toggle_title(self):
        state = "normal" if self.v_title_page.get() else "disabled"
        for c in self._title_frame.winfo_children(): self._set_state(c, state)
        self._on_settings_changed()

    def _set_state(self, w, state):
        try: w.config(state=state)
        except tk.TclError: pass
        for c in w.winfo_children(): self._set_state(c, state)

    def _tab_meta(self, parent):
        ttk.Label(parent, text="Метаданные", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        for label, var in [("Заголовок", self.v_meta_title), ("Автор", self.v_meta_author),
                           ("Тема", self.v_meta_subject), ("Ключевые слова", self.v_meta_keywords)]:
            ttk.Label(parent, text=label).pack(anchor=tk.W, pady=(8, 2))
            e = ttk.Entry(parent, textvariable=var); e.pack(fill=tk.X)
            e.bind("<FocusOut>", lambda _: self._on_settings_changed())
        ttk.Label(parent, text="Дата создания").pack(anchor=tk.W, pady=(8, 2))
        e1 = ttk.Entry(parent, textvariable=self.v_meta_created); e1.pack(fill=tk.X)
        e1.bind("<FocusOut>", lambda _: self._on_settings_changed())
        ttk.Label(parent, text="Дата изменения").pack(anchor=tk.W, pady=(8, 2))
        e2 = ttk.Entry(parent, textvariable=self.v_meta_modified); e2.pack(fill=tk.X)
        e2.bind("<FocusOut>", lambda _: self._on_settings_changed())
        row = ttk.Frame(parent); row.pack(fill=tk.X, pady=(8, 0))
        lf = ttk.Frame(row); lf.pack(side=tk.LEFT, padx=(0, 16))
        ttk.Label(lf, text="Число правок").pack(anchor=tk.W)
        ttk.Spinbox(lf, from_=0, to=10000, increment=1,
                    textvariable=self.v_meta_revision, width=8).pack(anchor=tk.W, pady=(2, 0))
        rf = ttk.Frame(row); rf.pack(side=tk.LEFT)
        ttk.Label(rf, text="Время (мин)").pack(anchor=tk.W)
        ttk.Spinbox(rf, from_=0, to=100000, increment=10,
                    textvariable=self.v_meta_time, width=10).pack(anchor=tk.W, pady=(2, 0))

    def _bind_tree_toggle(self, tree):
        def handler(event):
            item = tree.identify_row(event.y)
            if not item:
                try: tree.selection_remove(*tree.selection())
                except Exception: pass
                return
            if item in tree.selection():
                tree.selection_remove(item)
                return "break"
        tree.bind("<Button-1>", handler, add="+")

    def _tab_tables(self, parent):
        imp_frame = ttk.Frame(parent); imp_frame.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(imp_frame, text="📂 Импортировать CSV...", command=self._import_csv).pack(side=tk.LEFT, padx=2)
        ttk.Label(parent, text="Импортированные CSV:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W, pady=(8, 2))
        itf = ttk.Frame(parent); itf.pack(fill=tk.X, pady=(0, 8))
        self._imported_tree = ttk.Treeview(itf, columns=("csv", "size"), show="headings", height=4)
        self._imported_tree.heading("csv", text="Файл"); self._imported_tree.heading("size", text="Размер")
        self._imported_tree.column("csv", width=180); self._imported_tree.column("size", width=70, anchor=tk.CENTER)
        self._imported_tree.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._bind_tree_toggle(self._imported_tree)
        ib = ttk.Frame(parent); ib.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(ib, text="Вставить после абзаца", command=self._insert_imported_csv).pack(side=tk.LEFT, padx=2)
        ttk.Button(ib, text="Удалить", command=self._remove_imported_csv).pack(side=tk.LEFT, padx=2)
        ttk.Label(parent, text="Вставки:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W, pady=(8, 2))
        frame = ttk.Frame(parent); frame.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        self._tables_tree = ttk.Treeview(frame, columns=("csv", "anchor", "caption"), show="headings", height=5)
        for col, txt, w in [("csv", "CSV", 110), ("anchor", "Якорь", 70), ("caption", "Подпись", 140)]:
            self._tables_tree.heading(col, text=txt); self._tables_tree.column(col, width=w)
        self._tables_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._tables_tree.bind("<<TreeviewSelect>>", self._on_table_select)
        self._bind_tree_toggle(self._tables_tree)
        btns = ttk.Frame(parent); btns.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(btns, text="Удалить вставку", command=self._remove_table).pack(side=tk.LEFT, padx=2)
        sf = ttk.LabelFrame(parent, text="Стиль и подпись", padding=8); sf.pack(fill=tk.X, pady=(8, 0))
        hdr = ttk.Frame(sf); hdr.pack(fill=tk.X)
        ttk.Label(hdr, text="Стиль и подпись", font=("TkDefaultFont", 9, "bold")).pack(side=tk.LEFT)
        ttk.Button(hdr, text="Сбросить", width=10, command=self._reset_table_style).pack(side=tk.RIGHT)
        row = ttk.Frame(sf); row.pack(fill=tk.X, pady=2)
        ttk.Label(row, text="Шрифт", width=10).pack(side=tk.LEFT)
        self._tbl_font_var = tk.StringVar(value="Times New Roman")
        ttk.Combobox(row, textvariable=self._tbl_font_var, values=FONTS, state="readonly", width=18).pack(side=tk.LEFT)
        row = ttk.Frame(sf); row.pack(fill=tk.X, pady=2)
        ttk.Label(row, text="Кегль", width=10).pack(side=tk.LEFT)
        self._tbl_size_var = tk.IntVar(value=12)
        ttk.Spinbox(row, from_=6, to=48, textvariable=self._tbl_size_var, width=6).pack(side=tk.LEFT)
        row = ttk.Frame(sf); row.pack(fill=tk.X, pady=2)
        ttk.Label(row, text="Выравн.", width=10).pack(side=tk.LEFT)
        self._tbl_align_var = tk.StringVar(value="center")
        ttk.Combobox(row, textvariable=self._tbl_align_var, values=["left", "center", "right", "justify"],
                     state="readonly", width=10).pack(side=tk.LEFT)
        self._tbl_borders_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(sf, text="Границы", variable=self._tbl_borders_var).pack(anchor=tk.W, pady=2)
        self._tbl_header_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(sf, text="Первая строка жирная", variable=self._tbl_header_var).pack(anchor=tk.W, pady=2)
        ttk.Label(sf, text="Подпись под таблицей:").pack(anchor=tk.W, pady=(6, 2))
        self._tbl_caption_var = tk.StringVar(value="")
        ttk.Entry(sf, textvariable=self._tbl_caption_var).pack(fill=tk.X)
        ttk.Button(sf, text="Применить", command=self._apply_table_style).pack(anchor=tk.W, pady=(6, 0))

    def _tab_images(self, parent):
        imp_frame = ttk.Frame(parent); imp_frame.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(imp_frame, text="📷 Импортировать изображения...", command=self._import_images).pack(side=tk.LEFT, padx=2)
        ttk.Label(parent, text="Импортированные изображения:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W, pady=(8, 2))
        itf = ttk.Frame(parent); itf.pack(fill=tk.X, pady=(0, 8))
        self._imported_images_tree = ttk.Treeview(itf, columns=("name",), show="headings", height=4)
        self._imported_images_tree.heading("name", text="Файл"); self._imported_images_tree.column("name", width=250)
        self._imported_images_tree.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._bind_tree_toggle(self._imported_images_tree)
        ib = ttk.Frame(parent); ib.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(ib, text="Вставить после абзаца", command=self._insert_imported_image).pack(side=tk.LEFT, padx=2)
        ttk.Button(ib, text="Удалить", command=self._remove_imported_image).pack(side=tk.LEFT, padx=2)
        ttk.Label(parent, text="Вставки:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W, pady=(8, 2))
        frame = ttk.Frame(parent); frame.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        self._images_tree = ttk.Treeview(frame, columns=("img", "anchor", "caption"), show="headings", height=5)
        for col, txt, w in [("img", "Файл", 110), ("anchor", "Якорь", 70), ("caption", "Подпись", 140)]:
            self._images_tree.heading(col, text=txt); self._images_tree.column(col, width=w)
        self._images_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._images_tree.bind("<<TreeviewSelect>>", self._on_image_select)
        self._bind_tree_toggle(self._images_tree)
        btns = ttk.Frame(parent); btns.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(btns, text="Удалить вставку", command=self._remove_image).pack(side=tk.LEFT, padx=2)
        sf = ttk.LabelFrame(parent, text="Параметры вставки", padding=8); sf.pack(fill=tk.X, pady=(8, 0))
        hdr = ttk.Frame(sf); hdr.pack(fill=tk.X)
        ttk.Label(hdr, text="Параметры вставки", font=("TkDefaultFont", 9, "bold")).pack(side=tk.LEFT)
        ttk.Button(hdr, text="Сбросить", width=10, command=self._reset_image_props).pack(side=tk.RIGHT)
        row = ttk.Frame(sf); row.pack(fill=tk.X, pady=2)
        ttk.Label(row, text="Ширина, см", width=12).pack(side=tk.LEFT)
        self._img_width_var = tk.StringVar(value="")
        ttk.Entry(row, textvariable=self._img_width_var, width=8).pack(side=tk.LEFT)
        row = ttk.Frame(sf); row.pack(fill=tk.X, pady=2)
        ttk.Label(row, text="Выравнивание", width=12).pack(side=tk.LEFT)
        self._img_align_var = tk.StringVar(value="center")
        ttk.Combobox(row, textvariable=self._img_align_var, values=["left", "center", "right"],
                     state="readonly", width=10).pack(side=tk.LEFT)
        ttk.Label(sf, text="Подпись под изображением:").pack(anchor=tk.W, pady=(6, 2))
        self._img_caption_var = tk.StringVar(value="")
        ttk.Entry(sf, textvariable=self._img_caption_var).pack(fill=tk.X)
        ttk.Button(sf, text="Применить", command=self._apply_image_props).pack(anchor=tk.W, pady=(6, 0))

    def _tab_formulas(self, parent):
        ttk.Label(parent, text="Формулы (LaTeX)", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        ttk.Label(parent, text="LaTeX (несколько формул — через пустую строку):").pack(anchor=tk.W, pady=(8, 2))
        self._formula_latex_text = tk.Text(parent, height=5, wrap=tk.WORD)
        self._formula_latex_text.pack(fill=tk.X)
        self._bind_text_widget(self._formula_latex_text)
        ttk.Label(parent, text="Пример: X = A \\cdot X + Y", foreground="gray").pack(anchor=tk.W)
        
        align_frame = ttk.Frame(parent); align_frame.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(align_frame, text="Выравнивание:").pack(side=tk.LEFT)
        self._formula_align_var = tk.StringVar(value="center")
        ttk.Combobox(align_frame, textvariable=self._formula_align_var, values=["left", "center", "right"],
                     state="readonly", width=12).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(align_frame, text="Сбросить", width=8, command=self._reset_formula_align).pack(side=tk.RIGHT)
        
        caption_frame = ttk.Frame(parent); caption_frame.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(caption_frame, text="Подпись (к последней формуле):").pack(side=tk.LEFT)
        self._formula_caption_var = tk.StringVar()
        ttk.Entry(caption_frame, textvariable=self._formula_caption_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(6, 0))
        ttk.Button(caption_frame, text="Сбросить", width=8, command=self._reset_formula_caption).pack(side=tk.RIGHT)
        
        ttk.Button(parent, text="Вставить после абзаца", command=self._insert_formula).pack(anchor=tk.W, pady=(8, 0))
        ttk.Separator(parent).pack(fill=tk.X, pady=8)
        ttk.Label(parent, text="Вставленные формулы:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        frame = ttk.Frame(parent); frame.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        self._formulas_tree = ttk.Treeview(frame, columns=("latex", "caption"), show="headings", height=6)
        self._formulas_tree.heading("latex", text="LaTeX"); self._formulas_tree.heading("caption", text="Подпись")
        self._formulas_tree.column("latex", width=200); self._formulas_tree.column("caption", width=120)
        self._formulas_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._formulas_tree.bind("<<TreeviewSelect>>", self._on_formula_select)
        self._bind_tree_toggle(self._formulas_tree)
        btns = ttk.Frame(parent); btns.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(btns, text="Применить", command=self._apply_formula_props).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Удалить", command=self._remove_formula).pack(side=tk.LEFT, padx=2)

    def _tab_structure(self, parent):
        ttk.Label(parent, text="Структура документа (в порядке файла)",
                  font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        ttk.Label(parent, text="Поиск:").pack(anchor=tk.W, pady=(8, 2))
        self._struct_filter_var = tk.StringVar()
        self._struct_filter_var.trace_add("write", lambda *_: self._filter_structure())
        ttk.Entry(parent, textvariable=self._struct_filter_var).pack(fill=tk.X)
        ttk.Label(parent,
                  text="Клик — выбрать; Ctrl/Shift+клик — мультивыбор; "
                       "перетаскивание абзаца — изменить порядок",
                  foreground="gray", wraplength=340).pack(anchor=tk.W, pady=(4, 2))
        frame = ttk.Frame(parent); frame.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        self._structure_tree = ttk.Treeview(frame, columns=("type", "text"),
                                            show="headings", height=15,
                                            selectmode="extended")
        self._structure_tree.heading("type", text="Тип"); self._structure_tree.heading("text", text="Текст")
        self._structure_tree.column("type", width=70, anchor=tk.CENTER)
        self._structure_tree.column("text", width=290)
        self._structure_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=self._structure_tree.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self._structure_tree.configure(yscrollcommand=sb.set)
        self._structure_tree.bind("<<TreeviewSelect>>", self._on_structure_select)
        self._structure_tree.bind("<Double-1>", self._on_structure_dblclick)
        self._structure_tree.bind("<Button-1>", self._on_structure_click, add="+")
        self._structure_tree.bind("<ButtonPress-1>", self._on_struct_drag_start, add="+")
        self._structure_tree.bind("<B1-Motion>", self._on_struct_drag_motion, add="+")
        self._structure_tree.bind("<ButtonRelease-1>", self._on_struct_drag_drop, add="+")
        self._structure_tree.tag_configure("drop_target", background="#a0c0ff")
        self._structure_tree.tag_configure("drop_insert_after", background="#c0ffc0")
                # Кнопка режима мультивыбора
        multi_frame = ttk.Frame(parent)
        multi_frame.pack(fill=tk.X, pady=(8, 0))
        # Один BooleanVar на оба чекбокса
        self._multi_select_var = tk.BooleanVar(value=False)
        self._multi_select_btn = ttk.Checkbutton(
            multi_frame,
            text="🔀 Режим мультивыбора (клик = добавлять, не заменять)",
            variable=self._multi_select_var,
            command=self._on_multi_select_toggle
        )
        self._multi_select_btn.pack(anchor=tk.W)
        ttk.Label(multi_frame, 
                  text="В этом режиме: клик — добавить абзац, Shift+клик — диапазон, клик по выбранному — убрать",
                  foreground="#666", wraplength=340).pack(anchor=tk.W, pady=(2, 0))

    def _on_multi_select_toggle(self):
        """Переключает режим мультивыбора (вызывается из обоих чекбоксов)."""
        is_on = self._multi_select_var.get()
        # Синхронизируем JS
        try:
            self._eval_js(f"window.__multiSelectMode = {'true' if is_on else 'false'};")
        except Exception:
            pass
        self.v_status.set("Режим мультивыбора " + ("ВКЛЮЧЁН" if is_on else "ВЫКЛЮЧЕН"))
        if not is_on and len(self._selected_paragraphs) > 1:
            self._selected_paragraphs = self._selected_paragraphs[:1]
            self._edit_from_docx_paragraph(self._selected_paragraphs[0], scroll_to=False, highlight=False)
            self._sync_structure_selection()

    def _tab_edit(self, parent):
        canvas = tk.Canvas(parent, highlightthickness=0)
        sb = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable = ttk.Frame(canvas)
        scrollable.bind("<Configure>",
                        lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        def _on_mousewheel_linux(event):
            canvas.yview_scroll(-1 if event.num == 4 else 1, "units")
        
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        canvas.bind_all("<Button-4>", _on_mousewheel_linux)
        canvas.bind_all("<Button-5>", _on_mousewheel_linux)
        scrollable.bind_all("<MouseWheel>", _on_mousewheel)
        scrollable.bind_all("<Button-4>", _on_mousewheel_linux)
        scrollable.bind_all("<Button-5>", _on_mousewheel_linux)
        
        parent = scrollable
        ttk.Label(parent, text="Выбранный элемент:", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W)
        multi_frame = ttk.Frame(parent)
        multi_frame.pack(fill=tk.X, pady=(4, 6))
        ttk.Checkbutton(
            multi_frame,
            text="🔀 Режим мультивыбора (клик = добавлять, не заменять)",
            variable=self._multi_select_var,
            command=self._on_multi_select_toggle
        ).pack(anchor=tk.W)
        self._edit_text_var = tk.StringVar(value="Выберите в «Структуре» или кликните в предпросмотре")
        ttk.Label(parent, textvariable=self._edit_text_var, wraplength=320, foreground="#555").pack(anchor=tk.W, pady=(2, 8))
        
        fmt_frame = ttk.LabelFrame(parent, text="Форматирование фрагмента", padding=4)
        fmt_frame.pack(fill=tk.X, pady=(0, 6))
        fmt_row = ttk.Frame(fmt_frame); fmt_row.pack(fill=tk.X)
        ttk.Button(fmt_row, text="Ж", width=3,
                   command=lambda: self._apply_char_bold()).pack(side=tk.LEFT, padx=1)
        ttk.Button(fmt_row, text="К", width=3,
                   command=lambda: self._apply_char_italic()).pack(side=tk.LEFT, padx=1)
        ttk.Button(fmt_row, text="Ч", width=3,
                   command=lambda: self._apply_char_underline()).pack(side=tk.LEFT, padx=1)
        ttk.Button(fmt_row, text="З", width=3,
                   command=lambda: self._apply_char_strikethrough()).pack(side=tk.LEFT, padx=1)
        ttk.Label(fmt_row, text="Цвет:").pack(side=tk.LEFT, padx=(8, 2))
        self._char_color_var = tk.StringVar(value="")
        r3 = self._make_color_palette(fmt_row, self._char_color_var, TEXT_COLORS,
                                      apply_callback=lambda: self._apply_char_color())
        self._palette_refreshers.append(r3)
        ttk.Label(fmt_row, text="Выдел.:").pack(side=tk.LEFT, padx=(8, 2))
        self._char_hl_var = tk.StringVar(value="")
        r4 = self._make_color_palette(fmt_row, self._char_hl_var, HIGHLIGHT_COLORS,
                                      apply_callback=lambda: self._apply_char_highlight())
        self._palette_refreshers.append(r4)
        
        ttk.Label(parent, text="Текст (абзац или ячейка):").pack(anchor=tk.W, pady=(4, 2))
        self._edit_content_text = tk.Text(parent, height=6, wrap=tk.WORD)
        self._edit_content_text.pack(fill=tk.X)
        self._bind_text_widget(self._edit_content_text)
        self._edit_content_text.bind("<FocusIn>", self._check_multi_select_lock)
        self._edit_content_text.tag_configure("co_bold",
                                              font=("Times New Roman", 14, "bold"))
        self._edit_content_text.tag_configure("co_italic",
                                              font=("Times New Roman", 14, "italic"))
        self._edit_content_text.tag_configure("co_underline", underline=True)
        self._edit_content_text.tag_configure("co_strike", overstrike=True)
        ttk.Button(parent, text="Обновить текст", command=self._update_md_text).pack(anchor=tk.W, pady=(4, 8))
        
        ttk.Separator(parent).pack(fill=tk.X, pady=6)
        para_hdr = ttk.Frame(parent); para_hdr.pack(fill=tk.X)
        ttk.Label(para_hdr, text="Параметры абзаца:",
                  font=("TkDefaultFont", 10, "bold")).pack(side=tk.LEFT)
        ttk.Button(para_hdr, text="Сбросить", width=10, command=self._reset_para_override).pack(side=tk.RIGHT)
        
        ttk.Label(parent, text="Выравнивание:").pack(anchor=tk.W, pady=(4, 2))
        self._edit_align_var = tk.StringVar(value="")
        ttk.Combobox(parent, textvariable=self._edit_align_var,
                     values=["", "left", "center", "right", "justify"],
                     state="readonly").pack(fill=tk.X)
        ttk.Label(parent, text="Шрифт:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_font_var = tk.StringVar(value="")
        ttk.Combobox(parent, textvariable=self._edit_font_var,
                     values=[""] + FONTS, state="readonly").pack(fill=tk.X)
        ttk.Label(parent, text="Кегль:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_size_var = tk.StringVar(value="")
        ttk.Spinbox(parent, from_=0, to=72, increment=1,
                    textvariable=self._edit_size_var, width=6).pack(anchor=tk.W)
        ttk.Label(parent, text="Полужирный:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_weight_var = tk.StringVar(value="")
        ttk.Combobox(parent, textvariable=self._edit_weight_var,
                     values=["", "полужирный", "жирный"],
                     state="readonly").pack(fill=tk.X)
        self._edit_italic_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(parent, text="Курсив",
                        variable=self._edit_italic_var).pack(anchor=tk.W, pady=(4, 0))
        ttk.Label(parent, text="Подчёркивание:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_deco_var = tk.StringVar(value="")
        ttk.Combobox(parent, textvariable=self._edit_deco_var,
                     values=["", "подчеркивание", "зачеркивание"],
                     state="readonly").pack(fill=tk.X)
        ttk.Label(parent, text="Цвет текста:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_color_var = tk.StringVar(value="")
        r1 = self._make_color_palette(parent, self._edit_color_var, TEXT_COLORS)
        self._palette_refreshers.append(r1)
        ttk.Label(parent, text="Выделение:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_hl_var = tk.StringVar(value="")
        r2 = self._make_color_palette(parent, self._edit_hl_var, HIGHLIGHT_COLORS)
        self._palette_refreshers.append(r2)
        ttk.Label(parent, text="Межстрочный:").pack(anchor=tk.W, pady=(8, 2))
        self._edit_line_spacing_var = tk.StringVar(value="")
        ttk.Spinbox(parent, from_=0.8, to=3.0, increment=0.1,
                    textvariable=self._edit_line_spacing_var, width=6).pack(anchor=tk.W)
        ttk.Label(parent, text="До абзаца (строк):").pack(anchor=tk.W, pady=(8, 2))
        self._edit_space_before_var = tk.StringVar(value="")
        ttk.Spinbox(parent, from_=0, to=5, increment=0.1,
                    textvariable=self._edit_space_before_var, width=6).pack(anchor=tk.W)
        ttk.Label(parent, text="После абзаца (строк):").pack(anchor=tk.W, pady=(8, 2))
        self._edit_space_after_var = tk.StringVar(value="")
        ttk.Spinbox(parent, from_=0, to=5, increment=0.1,
                    textvariable=self._edit_space_after_var, width=6).pack(anchor=tk.W)
        ttk.Separator(parent).pack(fill=tk.X, pady=12)
        ttk.Button(parent, text="✔ Применить все изменения к оформлению",
                   command=self._apply_edit_changes).pack(anchor=tk.W)
        ttk.Button(parent, text="Сбросить текущее оформление",
                   command=self._reset_override).pack(anchor=tk.W, pady=(4, 0))
        ttk.Separator(parent).pack(fill=tk.X, pady=12)
        ttk.Button(parent, text="🗑 Удалить выбранные абзацы",
                   command=self._delete_selected).pack(anchor=tk.W)
        ttk.Button(parent, text="↩ Восстановить выбранное",
                   command=self._restore_deleted).pack(anchor=tk.W, pady=(4, 0))

    def _make_color_palette(self, parent, var, colors, apply_callback=None):
        frame = ttk.Frame(parent); frame.pack(anchor=tk.W, pady=(2, 0))
        buttons = {}
        def refresh():
            cur = var.get()
            for c, btn in buttons.items():
                try:
                    btn.config(relief="sunken" if c == cur else "raised")
                except Exception:
                    pass
        for c in colors:
            if not c:
                btn = tk.Button(frame, text="×", width=2, height=1, bd=1,
                                command=lambda: (var.set(""), refresh()))
            else:
                btn = tk.Button(frame, bg=c, width=2, height=1, bd=1,
                                activebackground=c,
                                command=lambda col=c: (var.set(col), refresh()))
            if apply_callback is not None:
                btn.bind("<ButtonRelease-1>",
                         lambda e, cb=apply_callback: cb(), add="+")
            btn.pack(side=tk.LEFT, padx=1)
            buttons[c] = btn
        return refresh

    def _build_preview(self, parent):
        self._preview_frame = tk.Frame(parent); self._preview_frame.pack(fill=tk.BOTH, expand=True)
        self._placeholder_label = ttk.Label(self._preview_frame, text="Нажмите «Предпросмотр» (F5)",
                                            foreground="#888", font=("Segoe UI", 14))
        self._placeholder_label.pack(expand=True)

    def _build_bottom(self, parent):
        bf = ttk.Frame(parent); bf.pack(side=tk.LEFT)
        self._btn_preview = ttk.Button(bf, text="▶ Предпросмотр (F5)", command=self.do_preview)
        self._btn_preview.pack(side=tk.LEFT, padx=2)
        ttk.Button(bf, text="💾 Собрать (Ctrl+S)", command=self.do_build).pack(side=tk.LEFT, padx=2)
        ttk.Button(bf, text="📁 Сохранить как...", command=self.do_save_as).pack(side=tk.LEFT, padx=2)
        ttk.Label(parent, textvariable=self.v_status, relief=tk.SUNKEN,
                  anchor=tk.W, padding=(6, 4)).pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(12, 0))

    def _bind_keys(self):
        self.root.bind("<F5>", lambda _: self.do_preview())
        self.root.bind("<Control-s>", lambda _: self.do_build())
        self.root.bind("<Control-f>", lambda _: self._open_find_replace())

    def _bind_text_widget(self, widget):
        def handler(event):
            kc = event.keycode
            if kc == 86: return self._text_paste(widget)
            if kc == 67: return self._text_copy(widget)
            if kc == 88: return self._text_cut(widget)
            if kc == 65: return self._text_select_all(widget)
            return None
        widget.bind("<Control-KeyPress>", handler)

    def _text_paste(self, widget):
        try: widget.insert(tk.INSERT, self.root.clipboard_get())
        except tk.TclError: pass
        return "break"

    def _text_copy(self, widget):
        try:
            text = widget.get(tk.SEL_FIRST, tk.SEL_LAST)
            self.root.clipboard_clear(); self.root.clipboard_append(text)
        except tk.TclError: pass
        return "break"

    def _text_cut(self, widget):
        try:
            text = widget.get(tk.SEL_FIRST, tk.SEL_LAST)
            self.root.clipboard_clear(); self.root.clipboard_append(text)
            widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
        except tk.TclError: pass
        return "break"

    def _text_select_all(self, widget):
        widget.tag_add(tk.SEL, "1.0", tk.END); return "break"

    def browse_source(self):
        if self.v_src_type.get() == "file":
            p = filedialog.askopenfilename(title="Файл-источник", initialdir=str(_HERE),
                                           filetypes=[("Markdown", "*.md"), ("Text", "*.txt"),
                                                      ("Python", "*.py"), ("Все файлы", "*.*")])
        else:
            p = filedialog.askdirectory(title="Папка с исходниками", initialdir=str(_HERE))
        if p: self.v_src_path.set(p); self._on_settings_changed()

    def browse_output(self):
        p = filedialog.asksaveasfilename(title="Итоговый файл", initialdir=str(_HERE),
                                         defaultextension=".docx", filetypes=[("Word", "*.docx")])
        if p: self.v_output.set(p)

    def browse_title_file(self):
        p = filedialog.askopenfilename(title="Титульный лист", initialdir=str(_HERE),
                                       filetypes=[("Word", "*.docx"), ("Все файлы", "*.*")])
        if p: self.v_title_file.set(p); self._on_settings_changed()

    def _open_find_replace(self):
        FindReplaceDialog(self.root, self)

    def _ensure_webview(self):
        if self._webview is not None: return
        if self._placeholder_label is not None:
            try: self._placeholder_label.destroy()
            except Exception: pass
            self._placeholder_label = None
        self._webview = WebView(self._preview_frame)
        try: self._webview.when_failed(self._on_webview_failed)
        except Exception as e: print(f"[!] when_failed: {e}")
        for attr in ("on_message", "when_message", "message_callback",
                     "on_web_message", "on_message_received"):
            if hasattr(self._webview, attr):
                try:
                    obj = getattr(self._webview, attr)
                    if callable(obj): obj(self._on_js_message)
                    else: setattr(self._webview, attr, self._on_js_message)
                    print(f"[i] callback: {attr}"); break
                except Exception as e: print(f"[!] callback {attr}: {e}")
        self._start_click_poll()

    def _on_webview_failed(self, exc):
        print(f"[!] WebView failed: {exc}")
        self.v_status.set(f"WebView ошибка: {exc}")

    def _on_js_message(self, message):
        try:
            if isinstance(message, bytes): message = message.decode("utf-8", errors="replace")
            data = json.loads(message) if isinstance(message, str) else message
            if isinstance(data, dict) and data.get("type") == "click":
                keys = data.get("keys", [])
                if keys:
                    self._handle_multiple_click_keys(keys)
                else:
                    self._handle_click_key("", deselect=True)
        except Exception as e: print(f"[!] js message: {e}")

    def _eval_js(self, code):
        if self._webview is None: return None
        for method in ("eval_js", "evaluate_js", "run_javascript", "run_js",
                       "execute_js", "execute_script", "execute_javascript",
                       "eval", "do_js", "call_js", "js_eval", "exec_js"):
            if hasattr(self._webview, method):
                try:
                    result = getattr(self._webview, method)(code)
                    if hasattr(result, 'result') and callable(result.result):
                        try: result = result.result(timeout=1)
                        except Exception: return result
                    return result
                except Exception as e: print(f"[!] {method}: {e}")
        return None

    def _get_webview_title(self):
        if self._webview is None: return None
        for attr in ("title", "get_title", "page_title", "document_title"):
            try:
                val = getattr(self._webview, attr, None)
                if val is None: continue
                result = val() if callable(val) else val
                if result: return str(result)
            except Exception: continue
        return None

    def _get_webview_url(self):
        if self._webview is None: return None
        for attr in ("url", "get_url", "current_url", "page_url",
                     "source", "location", "get_location"):
            try:
                val = getattr(self._webview, attr, None)
                if val is None: continue
                result = val() if callable(val) else val
                if result: return str(result)
            except Exception: continue
        return None

    def _start_click_poll(self): self._poll_click()

    def _poll_click(self):
        if self._webview is None:
            self.root.after(POLL_INTERVAL_MS, self._poll_click)
            return
        
        clicked_keys = None
        
        # 1. Пытаемся получить через postMessage (самый надежный способ)
        try:
            result = self._eval_js("window.__lastClick ? JSON.stringify(window.__lastClick) : ''")
            if result and isinstance(result, str) and result not in ('""', ''):
                try: 
                    data = json.loads(result)
                except Exception: 
                    data = None
                if isinstance(data, dict) and "keys" in data:
                    clicked_keys = data["keys"]
                    self._eval_js("window.__lastClick = null")
        except Exception: 
            pass
        
        # 2. Если не вышло, пробуем fallback-механизмы (title, hash, clipboard)
        if clicked_keys is None:
            fallback_str = None
            
            # Проверяем title
            try:
                title = self._get_webview_title()
                if title and title.startswith("CLICK:"):
                    fallback_str = title[len("CLICK:"):]
                    self._last_title_seen = fallback_str
                    self._eval_js("try{document.title='';}catch(e){}")
            except Exception: 
                pass
            
            # Проверяем hash
            if not fallback_str:
                try:
                    url = self._get_webview_url()
                    if url and "#click/" in url:
                        fallback_str = url.split("#click/", 1)[1]
                        self._last_url_seen = fallback_str
                        self._eval_js("try{window.location.hash='';}catch(e){}")
                except Exception: 
                    pass
                    
            # Проверяем clipboard
            if not fallback_str:
                try:
                    clip = self.root.clipboard_get()
                    if clip and isinstance(clip, str) and clip.startswith(CLICK_PREFIX):
                        fallback_str = clip[len(CLICK_PREFIX):]
                        try: 
                            self.root.clipboard_clear()
                        except Exception: 
                            pass
                except tk.TclError: 
                    pass
                except Exception: 
                    pass

            # Если нашли fallback-строку, парсим её как список ключей (через запятую)
            if fallback_str:
                clicked_keys = [k.strip() for k in fallback_str.split(",") if k.strip()]

        # 3. Обработка результатов
        if clicked_keys is not None:
            if len(clicked_keys) == 0:
                # Сброс выделения (клик вне абзаца)
                self._handle_click_key("", deselect=True)
            else:
                # Один или несколько абзацев
                self._handle_multiple_click_keys(clicked_keys)
            
        self.root.after(POLL_INTERVAL_MS, self._poll_click)

    def _handle_click_key(self, key, deselect=False):
        now = time.time()
        if key == self._last_click_key and now - self._last_click_time < CLICK_DEDUP_SEC:
            return
        self._last_click_key = key; self._last_click_time = now
        print(f"[i] click: {key} deselect={deselect}")
        if deselect:
            self._edit_hash = None
            self._edit_is_cell = False
            self._edit_original_text = ""
            self._edit_original_cell_text = ""
            self._selected_paragraphs = []
            self.v_status.set("Выбор сброшен")
            return
        try:
            if key.startswith("p:"): self._select_paragraph_by_hash(key[2:])
            elif key.startswith("c:"):
                t, r, c = map(int, key[2:].split(":"))
                self._select_cell(t, r, c)
        except Exception as e: print(f"[!] click key: {e}")

    def _handle_multiple_click_keys(self, keys):
        """Обрабатывает массив ключей, выбранных в WebView (Shift/Ctrl)."""
        # Синхронизируем режим мультивыбора с JavaScript
        is_multi = getattr(self, '_multi_select_var', None)
        if is_multi:
            try:
                self._eval_js(f"window.__multiSelectMode = {'true' if is_multi.get() else 'false'};")
            except Exception:
                pass

        self._selected_paragraphs = []
        for key in keys:
            if key.startswith("p:"):
                h = key[2:]
                for p in self._docx_paragraphs:
                    if p.get("hash") == h and not p.get("is_cell"):
                        self._selected_paragraphs.append(p)
                        break
            elif key.startswith("c:"):
                t, r, c = map(int, key[2:].split(":"))
                for p in self._docx_paragraphs:
                    if p.get("is_cell") and p["table_idx"] == t and p["row"] == r and p["col"] == c:
                        self._selected_paragraphs.append(p)
                        break

        if self._selected_paragraphs:
            self._sync_structure_selection()
            first = self._selected_paragraphs[0]
            # Устанавливаем hash первого выбранного абзаца
            if first.get("is_cell"):
                self._edit_is_cell = True
                self._edit_hash = f"cell:{first['table_idx']}:{first['row']}:{first['col']}"
            else:
                self._edit_is_cell = False
                self._edit_hash = first.get("hash")

            # ВАЖНО: highlight=False, чтобы не сбросить мультивыбор подсветкой одного
            self._edit_from_docx_paragraph(first, scroll_to=False, highlight=False)

            if len(self._selected_paragraphs) > 1:
                self._edit_text_var.set(f"<выбрано {len(self._selected_paragraphs)} · показано состояние первого>")
                self.v_status.set(f"Выбрано абзацев: {len(self._selected_paragraphs)}")
        else:
            self._edit_hash = None
            self._edit_is_cell = False
            self._edit_original_text = ""
            self._edit_original_cell_text = ""
            self.v_status.set("Выбор сброшен")

    def _highlight_all_selected_in_html(self):
        """Подсвечивает все выбранные абзацы в HTML."""
        if not self._selected_paragraphs:
            return
        keys = []
        for p in self._selected_paragraphs:
            k = self._key_for_paragraph(p)
            if k and k not in keys:
                keys.append(k)
        if not keys:
            return
        keys_js = json.dumps(keys)
        js = f"""(function(){{
    try {{
    document.querySelectorAll('.selected').forEach(function(el){{
    el.classList.remove('selected');
    }});
    var keys = {keys_js};
    keys.forEach(function(k) {{
    document.querySelectorAll('[data-key="' + k + '"]').forEach(function(el) {{
    el.classList.add('selected');
    }});
    }});
    }} catch(e) {{ console.error('highlight_all:', e); }}
    }})();"""
        try:
            self._eval_js(js)
        except Exception:
            pass

    def _paragraph_to_key(self, p):
        if p.get("is_cell"):
            return f"cell:{p['table_idx']}:{p['row']}:{p['col']}"
        if p.get("hash"):
            return f"p:{p['hash']}"
        return None

    def _key_for_paragraph(self, p):
        if p.get("is_cell"):
            return f"c:{p['table_idx']}:{p['row']}:{p['col']}"
        if p.get("hash"):
            return f"p:{p['hash']}"
        return ""

    def _highlight_in_html(self, key, scroll_to=False):
        keys = []
        if key: keys.append(key)
        for p in (self._selected_paragraphs or []):
            k = self._key_for_paragraph(p)
            if k and k not in keys: keys.append(k)
        if not keys: return
        keys_js = json.dumps(keys)
        scroll_js = "true" if scroll_to else "false"
        js = f"""(function(){{
try {{
document.querySelectorAll('.selected').forEach(function(el){{
el.classList.remove('selected');
}});
var keys = {keys_js};
keys.forEach(function(k) {{
document.querySelectorAll('[data-key="' + k + '"]').forEach(function(el) {{
el.classList.add('selected');
}});
}});
if ({scroll_js}) {{
var first = document.querySelector('[data-key="' + keys[0] + '"]');
if (first) {{
var page = first.closest('.doc-page');
if (page && typeof __pages !== 'undefined') {{
var idx = __pages.indexOf(page);
if (idx >= 0 && typeof showPage === 'function') showPage(idx);
}}
try {{ first.scrollIntoView({{block: 'center', behavior: 'smooth'}}); }} catch(e) {{}}
}}
}}
}} catch(e) {{ console.error('highlight:', e); }}
}})();"""
        try: self._eval_js(js)
        except Exception: pass

    def _load_html_via_file(self, html_str, reset_state=False):
        try:
            PREVIEW_HTML.write_text(html_str, encoding="utf-8")
            params = [f"t={uuid.uuid4().hex[:8]}"]
            if not reset_state:
                try:
                    cur_page = self._eval_js("typeof __current !== 'undefined' ? String(__current) : '0'")
                    if cur_page and str(cur_page).strip().isdigit():
                        params.append(f"page={str(cur_page).strip()}")
                except Exception: pass
                try:
                    cur_zoom = self._eval_js("document.getElementById('zoom') ? document.getElementById('zoom').value : '100'")
                    if cur_zoom and str(cur_zoom).strip().isdigit():
                        params.append(f"zoom={str(cur_zoom).strip()}")
                except Exception: pass
            query = "&".join(params)
            url = PREVIEW_HTML.as_uri() + "?" + query
            self._webview.load_url(url)
        except Exception as e:
            print(f"[!] _load_html_via_file: {e}")
            self.v_status.set(f"Ошибка загрузки HTML: {e}")
            return

    def _resolve(self, p):
        p = Path(str(p).strip().strip('"').strip("'"))
        return p if p.is_absolute() else (_HERE / p)

    def _collect_sources(self):
        src_type = self.v_src_type.get(); path = self._resolve(self.v_src_path.get())
        if src_type == "file":
            if not path.is_file(): raise FileNotFoundError(f"Файл не найден: {path}")
            return [(str(path), ext_to_kind(path) or "md", None)]
        if not path.is_dir(): raise FileNotFoundError(f"Папка не найдена: {path}")
        files = sorted(f for f in path.iterdir() if f.is_file() and ext_to_kind(f))
        if not files: raise ValueError(f"В папке нет .md/.txt/.py: {path}")
        return [(str(f), ext_to_kind(f), filename_to_title(f.name)) for f in files]

    def _collect_style(self):
        return {"top": self.v_top.get(), "bottom": self.v_bottom.get(),
                "left": self.v_left.get(), "right": self.v_right.get(),
                "font": self.v_font.get(), "font_size": self.v_font_size.get(),
                "line_spacing": self.v_line_spacing.get(),
                "page_numbers": self.v_page_numbers.get(),
                "title_page": self.v_title_page.get(),
                "title_numbered": self.v_title_numbered.get(),
                "title_file": self.v_title_file.get()}

    def _collect_meta(self):
        created = str_to_dt(self.v_meta_created.get()) or datetime.now()
        modified = str_to_dt(self.v_meta_modified.get()) or datetime.now()
        return {"title": self.v_meta_title.get(), "author": self.v_meta_author.get(),
                "subject": self.v_meta_subject.get(), "keywords": self.v_meta_keywords.get(),
                "comments": "", "category": "",
                "last_modified_by": self.v_meta_author.get(),
                "created": created, "modified": modified,
                "total_time_min": self.v_meta_time.get(),
                "revision": self.v_meta_revision.get()}

    def _build_to(self, output_path, sources=None, meta=None, style=None, layout=None):
        sources = sources if sources is not None else self._collect_sources()
        style = style if style is not None else self._collect_style()
        meta = meta if meta is not None else self._collect_meta()
        if layout is None:
            self._ensure_layout_loaded(); layout = self._layout
        try: layout.save()
        except Exception: pass
        output_path = Path(output_path)
        if not output_path.is_absolute(): output_path = _HERE / output_path
        output_path.parent.mkdir(parents=True, exist_ok=True)
        assemble.assemble(output_path, sources=sources, meta=meta, style=style, layout=layout)
        return output_path

    def _get_layout_path(self):
        output = self.v_output.get().strip() or "output.docx"
        output_path = self._resolve(output)
        new_path = output_path.parent / f"{output_path.stem}.layout.json"
        old_path = _HERE / f"{output_path.stem}.layout.json"
        if not new_path.exists() and old_path.exists() and new_path != old_path:
            try:
                import shutil as _sh; _sh.copy2(old_path, new_path)
            except Exception: pass
        return new_path

    def _ensure_layout_loaded(self):
        path = self._get_layout_path()
        if self._layout is None or self._layout.path != path:
            self._layout = LayoutConfig.load(path)

    def _schedule_auto_refresh(self, anchor_hash=None):
        if not self.v_auto_refresh.get() or not self._preview_ready: return
        if anchor_hash: self._dirty_anchor_hash = anchor_hash
        if self._auto_refresh_timer:
            try: self.root.after_cancel(self._auto_refresh_timer)
            except Exception: pass
        self._auto_refresh_timer = self.root.after(AUTO_REFRESH_DELAY_MS, self._do_auto_refresh)
        self.v_status.set("Изменено — обновление...")

    def _do_auto_refresh(self):
        self._auto_refresh_timer = None
        if self._rendering:
            self._refresh_pending = True; return
        if not self._preview_ready: return
        try:
            fw = self.root.focus_get()
            if fw is not None:
                try: cls = fw.winfo_class()
                except Exception: cls = ""
                if cls in ("Entry", "TEntry", "Text", "TSpinbox", "Spinbox"):
                    self._auto_refresh_timer = self.root.after(
                        AUTO_REFRESH_DELAY_MS, self._do_auto_refresh)
                    return
        except Exception:
            pass
        anchor = self._dirty_anchor_hash; self._dirty_anchor_hash = None
        self.do_preview(anchor_hash=anchor)

    def _render_now(self, anchor_hash=None):
        try:
            self.do_preview(anchor_hash=anchor_hash)
        except Exception:
            self._schedule_auto_refresh(anchor_hash=anchor_hash)

    def _on_settings_changed(self):
        self._ensure_layout_loaded()
        self._refresh_tables_tree(); self._refresh_images_tree()
        self._refresh_formulas_tree(); self._refresh_imported_tree()
        self._refresh_imported_images_tree()
        if self._preview_ready: self._schedule_auto_refresh()
        else: self.v_status.set("Готово")

    def _build_full_html(self, fragment, style):
        mathjax_rel = MATHJAX_REL
        font = style["font"]; fs = style["font_size"]
        ls = style["line_spacing"] or 1.0
        left = style["left"]; right = style["right"]
        top = style["top"]; bottom = style["bottom"]
        css = f"""
<style>
html, body {{ margin: 0; padding: 0; height: 100%; background: #d0d0d0; overflow: hidden; }}
body {{ font-family: '{font}', serif; font-size: {fs}pt; color: #000;
display: flex; flex-direction: column; }}
#toolbar {{ background: #eee; padding: 6px 12px; display: flex;
align-items: center; gap: 10px; border-bottom: 1px solid #ccc;
font-family: 'Segoe UI', sans-serif; font-size: 12px; }}
#toolbar button {{ padding: 4px 10px; cursor: pointer; }}
#viewer {{ flex: 1; overflow: auto; background: #d0d0d0; padding: 20px;
text-align: center; }}
#pages-box {{ display: inline-block; }}
#doc-content {{ display: none; }}
.doc-page {{ background: white; box-shadow: 0 3px 10px rgba(0,0,0,0.15);
padding: {top}cm {right}cm {bottom}cm {left}cm;
box-sizing: border-box; position: relative;
text-align: left; margin: 0 auto; }}
.doc-page:not(.active) {{ display: none; }}
h1, h2, h3, h4, h5, h6 {{
text-align: center; font-weight: bold;
margin: 12pt 0 6pt; line-height: 1.2; text-indent: 0;
}}
h1 {{ font-size: {fs}pt; }}
h2 {{ font-size: {fs}pt; }}
h3 {{ font-size: {fs}pt; }}
p {{ margin: 0; padding: 3pt 0; line-height: {ls}; }}
p.formula {{ text-align: center; margin: 10pt 0; text-indent: 0; padding: 0; }}
p.caption {{ text-align: center; font-size: {max(8, fs - 2)}pt;
margin: 3pt 0 10pt; text-indent: 0; padding: 0; }}
table {{ border-collapse: collapse; width: 100%; margin: 8pt 0;
page-break-inside: avoid; }}
td, th {{ border: 1px solid #333; padding: 4pt;
vertical-align: top; text-align: center; }}
img {{ max-width: 100%; height: auto; }}
[data-key] {{ cursor: pointer; }}
[data-key]:hover {{ background: rgba(37, 99, 235, 0.08); }}
.selected {{ background-color: #dbeafe !important;
outline: 2px solid #2563eb !important; }}
</style>
"""
        mathjax_script = f"""
<script>
window.MathJax = {{
tex: {{ inlineMath: [['$', '$']], displayMath: [['$$', '$$']] }},
svg: {{ fontCache: 'local' }}
}};
</script>
<script src="{mathjax_rel}"></script>
"""
        js = r"""
<script>
var __pages = [];
var __current = 0;
document.addEventListener("click", function(e) {
    var el = e.target.closest("[data-key]");
    if (!el) {
        // Клик вне абзаца: сброс выделения (только если НЕ в режиме мультивыбора)
        if (!window.__multiSelectMode) {
            document.querySelectorAll('.selected').forEach(function(x) { x.classList.remove('selected'); });
            window.__lastClickedKey = null;
            var finalSelected = [];
            try {
                if (window.chrome && window.chrome.webview && window.chrome.webview.postMessage) {
                    window.chrome.webview.postMessage(JSON.stringify({ type: "click", keys: finalSelected }));
                }
            } catch(err) {}
            window.__lastClick = { keys: finalSelected, ts: Date.now() };
            try { document.title = "CLICK:"; } catch(err) {}
            try { window.location.hash = "click/"; } catch(err) {}
        }
        return;
    }
    
    e.preventDefault();
    var key = el.getAttribute("data-key");
    var isMultiMode = window.__multiSelectMode || false;
    
    if (e.shiftKey && window.__lastClickedKey) {
        // Shift: выбор диапазона (работает всегда)
        var allKeys = Array.from(document.querySelectorAll('[data-key]')).map(x => x.getAttribute('data-key'));
        var startIdx = allKeys.indexOf(window.__lastClickedKey);
        var endIdx = allKeys.indexOf(key);
        if (startIdx !== -1 && endIdx !== -1) {
            var min = Math.min(startIdx, endIdx);
            var max = Math.max(startIdx, endIdx);
            if (!isMultiMode) {
                document.querySelectorAll('.selected').forEach(function(x) { x.classList.remove('selected'); });
            }
            for (var i = min; i <= max; i++) {
                var target = document.querySelector('[data-key="' + allKeys[i] + '"]');
                if (target) target.classList.add('selected');
            }
        }
    } else if (e.ctrlKey || e.metaKey || isMultiMode) {
        // Ctrl или режим мультивыбора: переключение одного элемента
        if (el.classList.contains('selected')) {
            el.classList.remove('selected');
        } else {
            el.classList.add('selected');
        }
    } else {
        // Обычный клик: только один элемент (если НЕ в режиме мультивыбора)
        document.querySelectorAll('.selected').forEach(function(x) { x.classList.remove('selected'); });
        el.classList.add('selected');
    }
    
    window.__lastClickedKey = key;
    var finalSelected = Array.from(document.querySelectorAll('.selected')).map(x => x.getAttribute('data-key'));
    
    try {
        if (window.chrome && window.chrome.webview && window.chrome.webview.postMessage) {
            window.chrome.webview.postMessage(JSON.stringify({ type: "click", keys: finalSelected }));
        }
    } catch(err) {}
    
    window.__lastClick = { keys: finalSelected, ts: Date.now() };
    try { document.title = "CLICK:" + finalSelected.join(","); } catch(err) {}
    try { window.location.hash = "click/" + key; } catch(err) {}
    try {
        var ta = document.createElement('textarea');
        ta.value = "__CLICK__:" + finalSelected.join(",");
        ta.style.position = 'fixed'; ta.style.left = '-9999px';
        document.body.appendChild(ta); ta.select();
        document.execCommand('copy');
        document.body.removeChild(ta);
    } catch(err) {}
});
function __saveState() {
try {
localStorage.setItem("docbuilder_page", String(__current));
var z = document.getElementById('zoom');
if (z) localStorage.setItem("docbuilder_zoom", z.value);
} catch(e) {}
}
function paginate() {
if (window.__paginated) return;
window.__paginated = true;
var savedPage = 0, savedZoom = 100;
try {
var qs = new URLSearchParams(window.location.search);
var p = qs.get("page");
if (p !== null) savedPage = parseInt(p) || 0;
else { var lp = localStorage.getItem("docbuilder_page"); if (lp) savedPage = parseInt(lp) || 0; }
var z = qs.get("zoom");
if (z !== null) savedZoom = parseInt(z) || 100;
else { var lz = localStorage.getItem("docbuilder_zoom"); if (lz) savedZoom = parseInt(lz) || 100; }
} catch(e) {}
var CM = 37.795;
var A4_H = 29.7 * CM;
var A4_W = 21 * CM;
var M_TOP = __TOP__ * CM;
var M_BOTTOM = __BOTTOM__ * CM;
var M_LEFT = __LEFT__ * CM;
var M_RIGHT = __RIGHT__ * CM;
var CONTENT_H = A4_H - M_TOP - M_BOTTOM;
var CONTENT_W = A4_W - M_LEFT - M_RIGHT;
var content = document.getElementById('doc-content');
if (!content) return;
var children = Array.from(content.children);
if (!children.length) return;
var pagesBox = document.getElementById('pages-box');
var measure = document.createElement('div');
measure.style.cssText =
'position: absolute; top: 0; left: -99999px; ' +
'width: ' + CONTENT_W + 'px; visibility: hidden;';
document.body.appendChild(measure);
var currentContent = null;
var used = 0;
var pageNum = 1;
function makePage() {
var page = document.createElement('div');
page.className = 'doc-page';
page.style.cssText =
'width: ' + A4_W + 'px; ' +
'min-height: ' + A4_H + 'px; ' +
'padding: ' + M_TOP + 'px ' + M_RIGHT + 'px ' + M_BOTTOM + 'px ' + M_LEFT + 'px; ' +
'box-sizing: border-box; background: white; ' +
'margin: 0 auto 15px; position: relative; ' +
'box-shadow: 0 3px 10px rgba(0,0,0,0.15);';
currentContent = document.createElement('div');
currentContent.style.cssText = 'width: ' + CONTENT_W + 'px;';
page.appendChild(currentContent);
var num = document.createElement('div');
num.style.cssText =
'position: absolute; bottom: ' + (M_BOTTOM * 0.3) + 'px; ' +
'left: 0; right: 0; text-align: center; ' +
'font-size: 11pt; color: #333; ' +
'font-family: "Times New Roman", serif;';
num.textContent = pageNum;
page.appendChild(num);
pageNum++;
pagesBox.appendChild(page);
__pages.push(page);
used = 0;
}
makePage();
for (var i = 0; i < children.length; i++) {
var child = children[i];
var cs = window.getComputedStyle(child);
var forceBreak = cs.pageBreakBefore === 'always';
measure.innerHTML = '';
var mClone = child.cloneNode(true);
measure.appendChild(mClone);
var elH = mClone.getBoundingClientRect().height;
var mt = parseFloat(cs.marginTop) || 0;
var mb = parseFloat(cs.marginBottom) || 0;
var totalH = elH + mt + mb;
if (forceBreak && currentContent.children.length > 0) {
makePage();
} else if (used + totalH > CONTENT_H && currentContent.children.length > 0) {
makePage();
}
currentContent.appendChild(child);
used += totalH;
}
document.body.removeChild(measure);
if (__pages.length > 0) __pages[0].classList.add('active');
if (savedZoom !== 100) {
var z = document.getElementById('zoom');
if (z) { z.value = savedZoom; setZoom(savedZoom / 100); }
}
if (savedPage > 0 && savedPage < __pages.length) showPage(savedPage);
else updateNav();
}
function showPage(i) {
if (i < 0 || i >= __pages.length) return;
if (__pages[__current]) __pages[__current].classList.remove('active');
__current = i;
__pages[__current].classList.add('active');
updateNav();
var v = document.getElementById('viewer');
if (v) { v.scrollTop = 0; v.scrollLeft = 0; }
__saveState();
}
function updateNav() {
var info = document.getElementById('page-info');
if (info) info.textContent = (__current + 1) + ' / ' + __pages.length;
}
function setZoom(z) {
var pb = document.getElementById('pages-box');
if (pb) pb.style.zoom = z;
var lbl = document.getElementById('zoom-label');
if (lbl) lbl.textContent = Math.round(z * 100) + '%';
__saveState();
}
document.addEventListener('DOMContentLoaded', function() {
var prev = document.getElementById('prev');
var next = document.getElementById('next');
var zoom = document.getElementById('zoom');
if (prev) prev.onclick = function() { showPage(__current - 1); };
if (next) next.onclick = function() { showPage(__current + 1); };
if (zoom) zoom.oninput = function() { setZoom(this.value / 100); };
});
document.addEventListener('keydown', function(e) {
if (e.key === 'ArrowLeft') showPage(__current - 1);
if (e.key === 'ArrowRight') showPage(__current + 1);
});
if (window.MathJax && window.MathJax.startup && window.MathJax.startup.promise) {
window.MathJax.startup.promise.then(function() {
setTimeout(paginate, 100);
}).catch(function() { setTimeout(paginate, 500); });
} else {
window.addEventListener('load', function() { setTimeout(paginate, 800); });
}
</script>
"""
        js = (js.replace("__TOP__", str(top)).replace("__BOTTOM__", str(bottom))
              .replace("__LEFT__", str(left)).replace("__RIGHT__", str(right)))
        return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">{css}{mathjax_script}</head>
<body>
<div id="toolbar">
<button id="prev" title="Предыдущая (←)">◀</button>
<span id="page-info">1 / 1</span>
<button id="next" title="Следующая (→)">▶</button>
<span style="width:20px"></span>
<label>Масштаб:</label>
<input type="range" id="zoom" min="40" max="150" value="100" step="5" style="width:120px;">
<span id="zoom-label">100%</span>
</div>
<div id="viewer">
<div id="pages-box">
<div id="doc-content">{fragment}</div>
</div>
</div>
{js}
</body></html>"""

    def do_preview(self, anchor_hash=None):
        if self._auto_refresh_timer:
            try: self.root.after_cancel(self._auto_refresh_timer)
            except Exception: pass
            self._auto_refresh_timer = None
        if self._rendering: return
        self._rendering = True; self._refresh_pending = False
        self._btn_preview.state(["disabled"])
        self.root.config(cursor="watch")
        self.v_status.set("Рендер HTML...")
        self.root.update_idletasks()
        try: sources = self._collect_sources()
        except Exception as e:
            self._rendering = False
            self._btn_preview.state(["!disabled"])
            self.root.config(cursor="")
            self.v_status.set(f"Ошибка источника: {e}")
            messagebox.showerror("Ошибка источника", str(e)); return
        style = self._collect_style(); meta = self._collect_meta()
        self._ensure_layout_loaded()
        try:
            temp_docx = Path(tempfile.gettempdir()) / f"docbuilder_preview_{uuid.uuid4().hex[:8]}.docx"
            assemble.assemble(temp_docx, sources=sources, meta=meta,
                              style=style, layout=self._layout)
            html_fragment = render_docx_to_html(temp_docx, style=style, layout=self._layout)
            print(f"[i] html_renderer: {len(html_fragment)} chars")
            doc = Document(temp_docx)
            self._docx_paragraphs = extract_docx_paragraphs(doc)
            self._refresh_structure_tree()
            full_html = self._build_full_html(html_fragment, style)
            self._ensure_webview()
            self._load_html_via_file(full_html)
            self._preview_ready = True
            self.v_status.set("Предпросмотр обновлён")
            try: temp_docx.unlink()
            except Exception: pass
        except Exception as e:
            self.v_status.set(f"Ошибка: {e}")
            err_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
<body style="font-family: sans-serif; padding: 20px; color: #900;">
<h2>Ошибка предпросмотра</h2><pre style="white-space: pre-wrap;">{e}
{traceback.format_exc()}</pre>
</body></html>"""
            try:
                self._ensure_webview()
                self._load_html_via_file(err_html, reset_state=True)
            except Exception: pass
            try: temp_docx.unlink()
            except Exception: pass
        finally:
            self._rendering = False
            self._btn_preview.state(["!disabled"])
            self.root.config(cursor="")
            if self._refresh_pending:
                self._refresh_pending = False
                self._schedule_auto_refresh()

    def do_build(self):
        self.v_status.set("Сборка..."); self.root.update_idletasks()
        try:
            out = self.v_output.get().strip()
            if not out: messagebox.showwarning("Внимание", "Укажите имя файла"); return
            path = self._build_to(out)
            self.v_status.set(f"Готово: {path}")
            messagebox.showinfo("Готово", f"Файл:\n{path}")
        except Exception as e:
            self.v_status.set(f"Ошибка: {e}")
            messagebox.showerror("Ошибка", f"{e}\n{traceback.format_exc()}")

    def do_save_as(self):
        p = filedialog.asksaveasfilename(title="Сохранить как", initialdir=str(_HERE),
                                         defaultextension=".docx", filetypes=[("Word", "*.docx")])
        if not p: return
        self.v_output.set(p); self.do_build()

    def _refresh_structure_tree(self):
        if not hasattr(self, "_structure_tree"): return
        tree = self._structure_tree
        for iid in tree.get_children(): tree.delete(iid)
        self._structure_items = []
        for i, p in enumerate(self._docx_paragraphs):
            if p.get("is_formula"):
                kind = "формула"; preview = "[формула]"
            elif p.get("is_cell"):
                kind = "ячейка"; text = p["text"]
                preview = f"t{p['table_idx']}:r{p['row']}:c{p['col']} | {text[:60]}"
            else:
                kind = "абзац"; text = p["text"]
                preview = text[:80] + ("..." if len(text) > 80 else "")
            self._structure_items.append((i, kind, preview, p))
        self._filter_structure()

    def _filter_structure(self):
        if not hasattr(self, "_structure_tree"): return
        q = self._struct_filter_var.get().lower().strip()
        tree = self._structure_tree
        for iid in tree.get_children(): tree.delete(iid)
        for i, kind, preview, p in self._structure_items:
            if q and q not in preview.lower() and q not in p["text"].lower(): continue
            tree.insert("", "end", iid=str(i), values=(kind, preview))

    def _on_structure_select(self, event=None):
        if getattr(self, "_dragging", False):
            return
        sel = self._structure_tree.selection()
        if not sel:
            self._selected_paragraphs = []
            self._last_struct_sel_idx = None
            return
        
        if event is not None and hasattr(event, 'keysym'):
            if event.keysym in ('Shift_L', 'Shift_R'):
                pass
        
        paras = []
        indices = []
        for iid in sel:
            try: idx = int(iid)
            except ValueError: continue
            indices.append(idx)
            for i, kind, preview, p in self._structure_items:
                if i == idx:
                    paras.append(p); break
        
        if not paras:
            self._selected_paragraphs = []
            self._last_struct_sel_idx = None
            return
        
        self._selected_paragraphs = paras
        if indices:
            self._last_struct_sel_idx = indices[-1]
        
        self._edit_from_docx_paragraph(paras[0], scroll_to=(len(paras) == 1))
        if len(paras) > 1:
            self._edit_text_var.set(
                f"<выбрано {len(paras)} · показано состояние первого>")

    def _sync_structure_selection(self):
        """Синхронизирует выделение в Treeview с self._selected_paragraphs."""
        if not hasattr(self, '_structure_tree'):
            return
        tree = self._structure_tree
        iids_to_select = []
        for p in self._selected_paragraphs:
            for i, kind, preview, para in self._structure_items:
                if para is p:
                    iids_to_select.append(str(i))
                    break
        try:
            tree.selection_set(iids_to_select)
            if iids_to_select:
                tree.see(iids_to_select[0])
        except Exception:
            pass

    def _on_structure_click(self, event):
        """Обработка клика по Treeview: Ctrl/Shift — мультивыбор, обычный клик по выбранному — снять."""
        item = self._structure_tree.identify_row(event.y)
        if not item:
            return
        is_multi = self._multi_select_var.get()
        # В режиме мультивыбора — обычный клик = toggle (как Ctrl)
        if is_multi and not (event.state & 0x1 or event.state & 0x4):  # нет Shift/Ctrl
            if item in self._structure_tree.selection():
                self._structure_tree.selection_remove(item)
                return "break"
        return None

    def _check_multi_select_lock(self, event=None):
        """Блокирует редактирование текста при мультивыборе."""
        if len(self._selected_paragraphs) > 1:
            messagebox.showinfo(
                "Мультивыбор",
                "Редактирование текста доступно только для одного абзаца.\n"
                "Для изменения текста используйте одиночный выбор.\n\n"
                "Для изменения параметров сразу нескольких абзацев — "
                "используйте поля «Параметры абзаца» ниже и кнопку "
                "«Применить все изменения к оформлению»."
            )
            try:
                self.root.focus_set()
            except Exception:
                pass
            return "break"
        return None

    def _on_structure_dblclick(self, _event=None):
        self._on_structure_select()

    def _edit_from_docx_paragraph(self, p, scroll_to=False, highlight=True):
        if p.get("is_formula"):
            self._edit_text_var.set("[формула] — редактируется на вкладке «Формулы»")
            return
        if p.get("is_cell"):
            self._edit_is_cell = True
            self._edit_hash = f"cell:{p['table_idx']}:{p['row']}:{p['col']}"
            self._edit_original_cell_text = p["text"]; self._edit_original_text = ""
            self._ensure_layout_loaded()
            override = self._layout.get_cell_override(f"{p['table_idx']}:{p['row']}:{p['col']}")
            block = {"text": p["text"], "kind": "cell",
                     "table_idx": p["table_idx"], "row": p["row"], "col": p["col"]}
            key = f"c:{p['table_idx']}:{p['row']}:{p['col']}"
        else:
            self._edit_is_cell = False
            self._edit_hash = p["hash"]
            self._edit_original_text = p["text"]; self._edit_original_cell_text = ""
            self._ensure_layout_loaded()
            override = self._layout.get_paragraph_override(p["hash"])
            block = {"text": p["text"], "kind": "text", "hash": p["hash"]}
            key = f"p:{p['hash']}"
        self._update_edit_panel(block, override)
        self._apply_char_overrides_to_widget(block)
        if highlight:
            self._highlight_in_html(key, scroll_to=scroll_to)

    def _apply_char_overrides_to_widget(self, block):
        widget = self._edit_content_text
        for tag in ("co_bold", "co_italic", "co_underline", "co_strike"):
            try: widget.tag_remove(tag, "1.0", tk.END)
            except Exception: pass
        if block.get("kind") == "cell":
            return
        h = block.get("hash")
        if not h: return
        self._ensure_layout_loaded()
        ranges = self._layout.data.get("char_overrides", {}).get(h, [])
        if not ranges: return
        text = widget.get("1.0", tk.END).rstrip("\n")
        length = len(text)
        for rng in ranges:
            s = rng.get("start", 0); e = min(rng.get("end", 0), length)
            if e <= s: continue
            try:
                if rng.get("bold"):
                    widget.tag_add("co_bold", f"1.0+{s}c", f"1.0+{e}c")
                if rng.get("italic"):
                    widget.tag_add("co_italic", f"1.0+{s}c", f"1.0+{e}c")
                if rng.get("underline"):
                    widget.tag_add("co_underline", f"1.0+{s}c", f"1.0+{e}c")
                if rng.get("strikethrough"):
                    widget.tag_add("co_strike", f"1.0+{s}c", f"1.0+{e}c")
            except Exception:
                pass

    def _select_paragraph_by_hash(self, h):
        match = None
        for p in self._docx_paragraphs:
            if p["hash"] == h and not p.get("is_cell"): match = p; break
        if not match:
            for p in self._docx_paragraphs:
                if p["hash"] == h: match = p; break
        if not match: return
        self._selected_paragraphs = [match]
        self._edit_from_docx_paragraph(match, scroll_to=False)
        self._sync_structure_selection()

    def _select_cell(self, t, r, c):
        match = None
        for p in self._docx_paragraphs:
            if p.get("is_cell") and p["table_idx"] == t and p["row"] == r and p["col"] == c:
                match = p; break
        if not match:
            match = {"hash": "", "text": "", "is_cell": True, "is_formula": False,
                     "table_idx": t, "row": r, "col": c}
        self._selected_paragraphs = [match]
        self._edit_from_docx_paragraph(match, scroll_to=False)
        self._sync_structure_selection()

    def _update_edit_panel(self, block, override):
        if not hasattr(self, "_edit_text_var"): return
        key = self._paragraph_to_key(block)
        effective = dict(override or {})
        if key and key in self._pending_overrides:
            effective.update(self._pending_overrides[key])
        self._suppress_field_trace = True
        try:
            t = block.get("text", "")
            if block.get("kind") == "cell":
                self._edit_text_var.set(
                    f"[ячейка t{block.get('table_idx')}:r{block.get('row')}:c{block.get('col')}] "
                    + (t[:100] if t else "(пусто)"))
            else:
                self._edit_text_var.set(t[:120] + ("..." if len(t) > 120 else ""))
            self._edit_align_var.set(effective.get("alignment", ""))
            self._edit_font_var.set(effective.get("font", ""))
            self._edit_size_var.set(str(effective.get("font_size", ""))
                                    if effective.get("font_size") else "")
            self._edit_weight_var.set(effective.get("bold_level", "") or
                                      ("полужирный" if effective.get("bold") else ""))
            self._edit_italic_var.set(bool(effective.get("italic")))
            if effective.get("underline"): self._edit_deco_var.set("подчеркивание")
            elif effective.get("strikethrough"): self._edit_deco_var.set("зачеркивание")
            else: self._edit_deco_var.set("")
            self._edit_color_var.set(("#" + effective["color"].lstrip("#"))
                                     if effective.get("color") else "")
            self._edit_hl_var.set(("#" + effective["highlight"].lstrip("#"))
                                  if effective.get("highlight") else "")
            self._edit_line_spacing_var.set(
                str(effective.get("line_spacing", ""))
                if effective.get("line_spacing") else "")
            self._edit_space_before_var.set(
                str(effective.get("space_before_lines", ""))
                if effective.get("space_before_lines") else "")
            self._edit_space_after_var.set(
                str(effective.get("space_after_lines", ""))
                if effective.get("space_after_lines") else "")
            if hasattr(self, "_edit_content_text"):
                # Сохраняем позицию курсора
                try:
                    cur_pos = self._edit_content_text.index(tk.INSERT)
                except Exception:
                    cur_pos = "1.0"
                self._edit_content_text.delete("1.0", tk.END)
                self._edit_content_text.insert("1.0", t)
                # Восстанавливаем курсор (если текст не изменился radically)
                try:
                    self._edit_content_text.mark_set(tk.INSERT, cur_pos)
                except Exception:
                    self._edit_content_text.mark_set(tk.INSERT, "1.0")
        finally:
            self._suppress_field_trace = False
        for ref in getattr(self, "_palette_refreshers", []):
            try: ref()
            except Exception: pass

    def _collect_edit_override(self):
        override = {}
        if self._edit_align_var.get():
            override["alignment"] = self._edit_align_var.get()
        if self._edit_font_var.get():
            override["font"] = self._edit_font_var.get()
        if self._edit_size_var.get().strip():
            try: override["font_size"] = int(self._edit_size_var.get())
            except ValueError: pass
        w = self._edit_weight_var.get()
        if w:
            override["bold"] = True
            override["bold_level"] = w
        if self._edit_italic_var.get():
            override["italic"] = True
        d = self._edit_deco_var.get()
        if d == "подчеркивание":
            override["underline"] = True
        elif d == "зачеркивание":
            override["strikethrough"] = True
        c = self._edit_color_var.get().strip()
        if c:
            override["color"] = c.lstrip("#")
        hl = self._edit_hl_var.get().strip()
        if hl:
            override["highlight"] = hl.lstrip("#")
        if self._edit_line_spacing_var.get().strip():
            try: override["line_spacing"] = float(self._edit_line_spacing_var.get())
            except ValueError: pass
        if self._edit_space_before_var.get().strip():
            try: override["space_before_lines"] = float(self._edit_space_before_var.get())
            except ValueError: pass
        if self._edit_space_after_var.get().strip():
            try: override["space_after_lines"] = float(self._edit_space_after_var.get())
            except ValueError: pass
        return override

    def _on_edit_field_change(self, *_):
        if getattr(self, "_suppress_field_trace", False):
            return
        if not self._selected_paragraphs:
            return
        override = self._collect_edit_override()
        for p in self._selected_paragraphs:
            key = self._paragraph_to_key(p)
            if not key: continue
            if override:
                self._pending_overrides[key] = override
            else:
                self._pending_overrides.pop(key, None)
        if self._pending_overrides:
            self.v_status.set(f"Ожидают применения: {len(self._pending_overrides)}")
        self._apply_pending_to_canvas()

    def _apply_pending_to_canvas(self):
        if not self._selected_paragraphs:
            return
        p = self._selected_paragraphs[0]
        if p.get("is_cell") or p.get("is_formula"):
            return
        h = p.get("hash")
        if not h:
            return
        key = self._paragraph_to_key(p)
        if not key or key not in self._pending_overrides:
            return
        override = self._pending_overrides[key]
        widget = self._edit_content_text
        text = widget.get("1.0", tk.END).rstrip("\n")
        if not text:
            return
        for tag in ("pending_bold", "pending_italic", "pending_underline", "pending_strike",
                    "pending_color", "pending_hl"):
            try: widget.tag_remove(tag, "1.0", tk.END)
            except Exception: pass
        if override.get("bold"):
            widget.tag_add("pending_bold", "1.0", tk.END)
            widget.tag_configure("pending_bold", font=("Times New Roman", 14, "bold"))
        if override.get("italic"):
            widget.tag_add("pending_italic", "1.0", tk.END)
            widget.tag_configure("pending_italic", font=("Times New Roman", 14, "italic"))
        if override.get("underline"):
            widget.tag_add("pending_underline", "1.0", tk.END)
            widget.tag_configure("pending_underline", underline=True)
        if override.get("strikethrough"):
            widget.tag_add("pending_strike", "1.0", tk.END)
            widget.tag_configure("pending_strike", overstrike=True)
        if override.get("color"):
            widget.tag_add("pending_color", "1.0", tk.END)
            widget.tag_configure("pending_color", foreground=override["color"])
        if override.get("highlight"):
            widget.tag_add("pending_hl", "1.0", tk.END)
            widget.tag_configure("pending_hl", background=override["highlight"])

    def _apply_edit_changes(self):
        if not self._pending_overrides and self._selected_paragraphs:
            override = self._collect_edit_override()
            if override:
                for p in self._selected_paragraphs:
                    key = self._paragraph_to_key(p)
                    if key: self._pending_overrides[key] = override
        if not self._pending_overrides:
            messagebox.showinfo("Нет изменений", "Заполните хотя бы одно поле")
            return
        self._ensure_layout_loaded()
        applied = 0; anchor = None
        for key, override in self._pending_overrides.items():
            if not override: continue
            if key.startswith("cell:"):
                cell_key = key[5:]
                existing = self._layout.get_cell_override(cell_key) or {}
                merged = dict(existing); merged.update(override)
                self._layout.set_cell_override(cell_key, merged)
                applied += 1
            elif key.startswith("p:"):
                h = key[2:]
                existing = self._layout.get_paragraph_override(h) or {}
                merged = dict(existing); merged.update(override)
                self._layout.set_paragraph_override(h, merged)
                if anchor is None: anchor = h
                applied += 1
        self._layout.save()
        self._pending_overrides.clear()
        self.v_status.set(f"Применено: {applied}")
        for tag in ("pending_bold", "pending_italic", "pending_underline", "pending_strike",
                    "pending_color", "pending_hl"):
            try: self._edit_content_text.tag_remove(tag, "1.0", tk.END)
            except Exception: pass
        self._render_now(anchor_hash=anchor)

    def _reset_override(self):
        targets = list(getattr(self, "_selected_paragraphs", []) or [])
        if not targets and self._edit_hash:
            if self._edit_is_cell and self._edit_hash.startswith("cell:"):
                t, r, c = map(int, self._edit_hash[5:].split(":"))
                targets = [{"hash": "", "is_cell": True, "is_formula": False,
                            "table_idx": t, "row": r, "col": c}]
            else:
                targets = [{"hash": self._edit_hash, "is_cell": False, "is_formula": False}]
        if not targets: return
        self._ensure_layout_loaded()
        for p in targets:
            key = self._paragraph_to_key(p)
            if key: self._pending_overrides.pop(key, None)
        n = 0
        for p in targets:
            if p.get("is_cell"):
                key = f"{p['table_idx']}:{p['row']}:{p['col']}"
                self._layout.set_cell_override(key, {})
                self._layout.set_cell_text_override(key, None)
                n += 1
            elif p.get("hash"):
                self._layout.set_paragraph_override(p["hash"], {})
                self._layout.data.get("char_overrides", {}).pop(p["hash"], None)
                n += 1
        self._layout.save()
        self.v_status.set(f"Override сброшен: {n}")
        for tag in ("pending_bold", "pending_italic", "pending_underline", "pending_strike",
                    "pending_color", "pending_hl"):
            try: self._edit_content_text.tag_remove(tag, "1.0", tk.END)
            except Exception: pass
        self._render_now()

    def _reset_para_override(self):
        self._edit_align_var.set("")
        self._edit_font_var.set("")
        self._edit_size_var.set("")
        self._edit_weight_var.set("")
        self._edit_italic_var.set(False)
        self._edit_deco_var.set("")
        self._edit_color_var.set("")
        self._edit_hl_var.set("")
        self._edit_line_spacing_var.set("")
        self._edit_space_before_var.set("")
        self._edit_space_after_var.set("")
        for tag in ("pending_bold", "pending_italic", "pending_underline", "pending_strike",
                    "pending_color", "pending_hl"):
            try: self._edit_content_text.tag_remove(tag, "1.0", tk.END)
            except Exception: pass
        self.v_status.set("Параметры абзаца сброшены")

    def _reset_table_style(self):
        self._tbl_font_var.set("Times New Roman")
        self._tbl_size_var.set(12)
        self._tbl_align_var.set("center")
        self._tbl_borders_var.set(True)
        self._tbl_header_var.set(True)
        self._tbl_caption_var.set("")
        self.v_status.set("Стиль таблицы сброшен")

    def _reset_image_props(self):
        self._img_width_var.set("")
        self._img_align_var.set("center")
        self._img_caption_var.set("")
        self.v_status.set("Параметры изображения сброшены")

    def _reset_formula_align(self):
        self._formula_align_var.set("center")
        self.v_status.set("Выравнивание формулы сброшено")

    def _reset_formula_caption(self):
        self._formula_caption_var.set("")
        self.v_status.set("Подпись формулы сброшена")

    def _selected_range_in_canvas(self):
        try:
            sel = self._edit_content_text.tag_ranges(tk.SEL)
        except tk.TclError:
            return None
        if not sel:
            return None
        text_widget = self._edit_content_text
        prefix = text_widget.get("1.0", sel[0])
        selected = text_widget.get(sel[0], sel[1])
        return (len(prefix), len(prefix) + len(selected))

    def _apply_char(self, styles):
        if not self._selected_paragraphs:
            messagebox.showinfo("Выделение", "Выберите абзац в «Структуре»")
            return
        p = self._selected_paragraphs[0]
        if p.get("is_cell"):
            messagebox.showinfo("Ячейка",
                                "Char-форматирование работает только для обычных абзацев")
            return
        h = p.get("hash")
        if not h:
            return
        rng = self._selected_range_in_canvas()
        if not rng:
            messagebox.showinfo("Выделение",
                                "Выделите фрагмент в поле «Текст» выше")
            return
        s, e = rng
        if e <= s: return
        self._ensure_layout_loaded()
        char_ov = self._layout.data.setdefault("char_overrides", {})
        ranges = char_ov.setdefault(h, [])
        merged = False
        for existing in ranges:
            if existing.get("start") == s and existing.get("end") == e:
                existing.update(styles)
                merged = True
                break
        if not merged:
            new_rng = {"start": s, "end": e}
            new_rng.update(styles)
            ranges.append(new_rng)
        self._layout.save()
        block = {"hash": h, "kind": "text"}
        self._apply_char_overrides_to_widget(block)
        self.v_status.set("Фрагмент отформатирован")
        self._render_now()

    def _apply_char_bold(self):
        self._apply_char({"bold": True})

    def _apply_char_italic(self):
        self._apply_char({"italic": True})

    def _apply_char_underline(self):
        self._apply_char({"underline": True})

    def _apply_char_strikethrough(self):
        self._apply_char({"strikethrough": True})

    def _apply_char_color(self):
        c = self._char_color_var.get().strip()
        if c:
            self._apply_char({"color": c.lstrip("#")})

    def _apply_char_highlight(self):
        c = self._char_hl_var.get().strip()
        if c:
            self._apply_char({"highlight": c.lstrip("#")})

    def _delete_selected(self):
        targets = list(getattr(self, "_selected_paragraphs", []) or [])
        if not targets:
            messagebox.showwarning("Внимание", "Выберите абзацы в «Структуре»"); return
        self._ensure_layout_loaded()
        n = 0
        for p in targets:
            if p.get("is_formula") or p.get("is_cell"):
                continue
            h = p.get("hash")
            if not h: continue
            ov = dict(self._layout.get_paragraph_override(h) or {})
            ov["deleted"] = True
            if not ov.get("deleted_text"):
                ov["deleted_text"] = (p.get("text") or "")[:300]
            self._layout.set_paragraph_override(h, ov)
            n += 1
        if not n:
            messagebox.showinfo("Удаление",
                                "Нечего удалять: формулы и ячейки таблиц не поддерживаются.\n"
                                "Выберите абзацы обычного текста.")
            return
        self._layout.save()
        self.v_status.set(f"Удалено абзацев: {n}")
        self._selected_paragraphs = []
        self._render_now()

    def _restore_deleted(self):
        self._ensure_layout_loaded()
        has_deleted = any(
            ov.get("deleted")
            for ov in self._layout.data.get("paragraph_overrides", {}).values()
        )
        if not has_deleted:
            self.v_status.set("Удалённых абзацев нет"); return
        RestoreDialog(self.root, self)

    def _restore_deleted_by_hashes(self, hashes):
        self._ensure_layout_loaded()
        n = 0
        for h in hashes:
            ov = self._layout.get_paragraph_override(h)
            if not ov or not ov.get("deleted"): continue
            new_ov = {k: v for k, v in ov.items()
                      if k != "deleted" and k != "deleted_text"}
            if new_ov:
                self._layout.set_paragraph_override(h, new_ov)
            else:
                self._layout.set_paragraph_override(h, {})
            n += 1
        if n:
            self._layout.save()
            self.v_status.set(f"Восстановлено: {n}")
            self._render_now()
        return n

    def _on_struct_drag_start(self, event):
        item = self._structure_tree.identify_row(event.y)
        if item:
            self._drag_item = item
            self._drag_start_y = event.y
            self._dragging = False
            self._drag_last_target = None

    def _on_struct_drag_motion(self, event):
        if not self._drag_item: return
        if abs(event.y - self._drag_start_y) > 10:
            self._dragging = True
            target = self._structure_tree.identify_row(event.y)
            if target and target != self._drag_item:
                if self._drag_last_target:
                    try:
                        self._structure_tree.item(self._drag_last_target, tags=())
                    except Exception: pass
                try:
                    self._structure_tree.item(target, tags=("drop_insert_after",))
                    self._drag_last_target = target
                except Exception: pass
            elif self._drag_last_target:
                try:
                    self._structure_tree.item(self._drag_last_target, tags=())
                except Exception: pass
                self._drag_last_target = None

    def _on_struct_drag_drop(self, event):
        was_dragging = self._dragging
        src = self._drag_item
        self._drag_item = None
        self._dragging = False
        if self._drag_last_target:
            try:
                self._structure_tree.item(self._drag_last_target, tags=())
            except Exception: pass
            self._drag_last_target = None
        if not was_dragging: return
        target = self._structure_tree.identify_row(event.y)
        if not target or target == src: return
        tgt_p = None
        for i, kind, preview, p in self._structure_items:
            if str(i) == target: tgt_p = p; break
        if tgt_p is None: return
        if tgt_p.get("is_cell") or tgt_p.get("is_formula"):
            self.v_status.set("Перемещать можно только абзацы (не ячейки/формулы)")
            return
        tgt_hash = tgt_p.get("hash")
        if not tgt_hash: return
        # Собираем все выбранные абзацы (из Treeview selection или из _selected_paragraphs)
        sources = []
        for iid in self._structure_tree.selection():
            for i, kind, preview, p in self._structure_items:
                if str(i) == iid and not p.get("is_cell") and not p.get("is_formula") and p.get("hash"):
                    sources.append(p)
                    break
        if not sources:
            # fallback: только src
            for i, kind, preview, p in self._structure_items:
                if str(i) == src and not p.get("is_cell") and not p.get("is_formula"):
                    sources.append(p); break
        if not sources: return
        src_hashes = [p.get("hash") for p in sources if p.get("hash")]
        if not src_hashes or tgt_hash in src_hashes: return
        order = [p.get("hash") for _, _, _, p in self._structure_items
                 if not p.get("is_cell") and not p.get("is_formula") and p.get("hash")]
        if tgt_hash not in order: return
        # Удаляем все source из order
        for h in src_hashes:
            if h in order: order.remove(h)
        # Вставляем после target
        new_pos = order.index(tgt_hash) + 1
        for h in src_hashes:
            order.insert(new_pos, h)
            new_pos += 1
        self._ensure_layout_loaded()
        self._layout.data["paragraph_order"] = order
        self._layout.save()
        self.v_status.set(f"Перемещено абзацев: {len(src_hashes)}")
        self._render_now()

    def _update_md_text(self):
        if len(getattr(self, "_selected_paragraphs", []) or []) > 1:
            messagebox.showinfo("Мультивыбор",
                                "Редактирование текста доступно только для одного абзаца.\n"
                                "Для группы используйте «Применить все изменения к оформлению».")
            return
        if self._edit_is_cell:
            if not self._edit_hash or not self._edit_hash.startswith("cell:"):
                messagebox.showwarning("Внимание", "Выберите ячейку"); return
            new_text = self._edit_content_text.get("1.0", tk.END).rstrip("\n")
            old_text = self._edit_original_cell_text
            if new_text == old_text: return
            self._ensure_layout_loaded()
            key = self._edit_hash.replace("cell:", "")
            self._layout.set_cell_text_override(key, new_text); self._layout.save()
            self._edit_original_cell_text = new_text
            self.v_status.set("Текст ячейки обновлён"); self._render_now()
            return
        old_text = self._edit_original_text
        if not old_text:
            messagebox.showwarning("Внимание", "Выберите абзац"); return
        new_text = self._edit_content_text.get("1.0", tk.END).strip()
        if not new_text or old_text == new_text: return
        for path, kind, title in self._collect_sources():
            if kind != "md": continue
            fp = Path(path)
            if not fp.is_file(): continue
            content = fp.read_text(encoding="utf-8")
            words = old_text.split()
            if not words:
                return
            
            # 1. Ищем в ОРИГИНАЛЬНОМ content. \s+ автоматически находит любые пробелы, \n, \r\n
            pattern = r"\s+".join(re.escape(w) for w in words)
            match = re.search(pattern, content)
            
            # 2. Если не нашли (например, абзац очень короткий, как "Раздел 1:"), ищем по первым 5 словам
            if not match and len(words) >= 3:
                short_words = words[:5]
                pattern = r"\s+".join(re.escape(w) for w in short_words)
                match = re.search(pattern, content)
                
            if match:
                # 3. Заменяем в ОРИГИНАЛЬНОМ content. Индексы теперь 100% совпадают!
                new_content = content[:match.start()] + new_text + content[match.end():]
                fp.write_text(new_content, encoding="utf-8")
                old_hash = self._edit_hash; new_hash = paragraph_hash(new_text)
                if old_hash and new_hash and old_hash != new_hash:
                    self._ensure_layout_loaded()
                    old_ov = self._layout.get_paragraph_override(old_hash)
                    if old_ov:
                        self._layout.set_paragraph_override(new_hash, old_ov)
                        self._layout.set_paragraph_override(old_hash, {})
                    old_char = self._layout.data.get("char_overrides", {}).pop(old_hash, None)
                    if old_char:
                        self._layout.data.setdefault("char_overrides", {})[new_hash] = old_char
                    self._layout.save()
                    self._edit_hash = new_hash
                    self._edit_original_text = new_text
                    self.v_status.set(f"Текст обновлён в {fp.name}")
                    self._render_now(); return
        messagebox.showwarning("Не найдено", "Абзац не найден в .md")

    def _import_csv(self):
        paths = filedialog.askopenfilenames(title="Импортировать CSV", initialdir=str(_HERE),
                                            filetypes=[("CSV", "*.csv"), ("Все файлы", "*.*")])
        if not paths: return
        self._ensure_layout_loaded()
        imported = 0; errors = []
        for p in paths:
            p = Path(p)
            try:
                try: csv_str = str(p.relative_to(_HERE))
                except ValueError: csv_str = str(p)
                rows = read_csv(p)
                self._layout.import_csv(csv_str, len(rows),
                                        max((len(r) for r in rows), default=0))
                imported += 1
            except Exception as e: errors.append(f"{p.name}: {e}")
        self._layout.save()
        self._refresh_imported_tree(); self._refresh_tables_tree()
        self.v_status.set(f"Импортировано: {imported}")
        if errors: messagebox.showwarning("Ошибки", "\n".join(errors))

    def _refresh_imported_tree(self):
        if not hasattr(self, "_imported_tree") or self._layout is None: return
        tree = self._imported_tree
        for iid in tree.get_children(): tree.delete(iid)
        for key, meta in self._layout.get_imported_csvs().items():
            size = f"{meta.get('n_rows', '?')}×{meta.get('n_cols', '?')}"
            tree.insert("", "end", iid=key, values=(Path(key).name, size))

    def _insert_imported_csv(self):
        if not self._edit_hash or self._edit_is_cell:
            messagebox.showwarning("Внимание", "Выберите абзац"); return
        sel = self._imported_tree.selection()
        if not sel: messagebox.showwarning("Внимание", "Выберите CSV"); return
        csv_key = sel[0]; self._ensure_layout_loaded()
        anchor = self._edit_hash
        self._layout.add_table_insertion(csv_key, anchor, position="after")
        self._layout.save(); self._refresh_tables_tree()
        self.v_status.set("Таблица вставлена")
        self._render_now(anchor_hash=anchor)

    def _remove_imported_csv(self):
        sel = self._imported_tree.selection()
        if not sel or self._layout is None: return
        self._layout.remove_imported_csv(sel[0]); self._layout.save()
        self._refresh_imported_tree(); self._refresh_tables_tree()
        self.v_status.set("CSV удалён"); self._render_now()

    def _refresh_tables_tree(self):
        if not hasattr(self, "_tables_tree") or self._layout is None: return
        tree = self._tables_tree
        for iid in tree.get_children(): tree.delete(iid)
        for idx, ins in enumerate(self._layout.data.get("table_insertions", [])):
            tree.insert("", "end", iid=str(idx), values=(
                Path(ins.get("csv", "?")).name, ins.get("after_hash", "?")[:10],
                (ins.get("caption") or "")[:40]))

    def _on_table_select(self, _event=None):
        sel = self._tables_tree.selection()
        if not sel or self._layout is None: return
        idx = int(sel[0])
        ins = self._layout.data["table_insertions"][idx]
        style = self._layout.get_table_style(ins["csv"])
        self._tbl_font_var.set(style.get("font", "Times New Roman"))
        self._tbl_size_var.set(style.get("font_size", 12))
        self._tbl_align_var.set(style.get("alignment", "center"))
        self._tbl_borders_var.set(style.get("borders", True))
        self._tbl_header_var.set(style.get("header_bold", True))
        self._tbl_caption_var.set(ins.get("caption", "") or "")

    def _remove_table(self):
        sel = self._tables_tree.selection()
        if not sel or self._layout is None: return
        self._layout.remove_table_insertion(int(sel[0])); self._layout.save()
        self._refresh_tables_tree()
        self.v_status.set("Таблица удалена"); self._render_now()

    def _apply_table_style(self):
        sel = self._tables_tree.selection()
        if not sel or self._layout is None:
            messagebox.showwarning("Внимание", "Выберите вставку"); return
        idx = int(sel[0]); ins = self._layout.data["table_insertions"][idx]
        style = {"font": self._tbl_font_var.get() or "Times New Roman",
                 "font_size": int(self._tbl_size_var.get() or 12),
                 "alignment": self._tbl_align_var.get() or "center",
                 "borders": bool(self._tbl_borders_var.get()),
                 "header_bold": bool(self._tbl_header_var.get())}
        self._layout.set_table_style(ins["csv"], style)
        self._layout.set_table_insertion_caption(idx, self._tbl_caption_var.get())
        self._layout.save(); self._refresh_tables_tree()
        self.v_status.set("Стиль сохранён")
        self._render_now(anchor_hash=ins.get("after_hash"))

    def _import_images(self):
        paths = filedialog.askopenfilenames(title="Импортировать изображения", initialdir=str(_HERE),
                                            filetypes=[("Изображения", "*.png *.jpg *.jpeg *.gif *.bmp *.webp *.tif *.tiff"),
                                                       ("Все файлы", "*.*")])
        if not paths: return
        self._ensure_layout_loaded()
        imported = 0; errors = []
        for p in paths:
            p = Path(p)
            if not image_supported(p): errors.append(f"{p.name}: не поддерживается"); continue
            try:
                try: img_str = str(p.relative_to(_HERE))
                except ValueError: img_str = str(p)
                self._layout.import_image(img_str); imported += 1
            except Exception as e: errors.append(f"{p.name}: {e}")
        self._layout.save(); self._refresh_imported_images_tree()
        self.v_status.set(f"Изображений: {imported}")
        if errors: messagebox.showwarning("Ошибки", "\n".join(errors))

    def _refresh_imported_images_tree(self):
        if not hasattr(self, "_imported_images_tree") or self._layout is None: return
        tree = self._imported_images_tree
        for iid in tree.get_children(): tree.delete(iid)
        for key in self._layout.get_imported_images().keys():
            tree.insert("", "end", iid=key, values=(Path(key).name,))

    def _insert_imported_image(self):
        if not self._edit_hash or self._edit_is_cell:
            messagebox.showwarning("Внимание", "Выберите абзац"); return
        sel = self._imported_images_tree.selection()
        if not sel: messagebox.showwarning("Внимание", "Выберите изображение"); return
        img_key = sel[0]; self._ensure_layout_loaded()
        anchor = self._edit_hash
        self._layout.add_image_insertion(img_key, anchor, position="after",
                                         caption="", width_cm=None, alignment="center")
        self._layout.save(); self._refresh_images_tree()
        self.v_status.set("Вставлено"); self._render_now(anchor_hash=anchor)

    def _remove_imported_image(self):
        sel = self._imported_images_tree.selection()
        if not sel or self._layout is None: return
        self._layout.remove_imported_image(sel[0]); self._layout.save()
        self._refresh_imported_images_tree(); self._refresh_images_tree()
        self.v_status.set("Удалено"); self._render_now()

    def _refresh_images_tree(self):
        if not hasattr(self, "_images_tree") or self._layout is None: return
        tree = self._images_tree
        for iid in tree.get_children(): tree.delete(iid)
        for idx, ins in enumerate(self._layout.data.get("image_insertions", [])):
            tree.insert("", "end", iid=str(idx), values=(
                Path(ins.get("image", "?")).name, ins.get("after_hash", "?")[:10],
                (ins.get("caption") or "")[:40]))

    def _on_image_select(self, _event=None):
        sel = self._images_tree.selection()
        if not sel or self._layout is None: return
        idx = int(sel[0]); ins = self._layout.data["image_insertions"][idx]
        self._img_width_var.set(str(ins.get("width_cm")) if ins.get("width_cm") else "")
        self._img_align_var.set(ins.get("alignment", "center"))
        self._img_caption_var.set(ins.get("caption", "") or "")

    def _remove_image(self):
        sel = self._images_tree.selection()
        if not sel or self._layout is None: return
        self._layout.remove_image_insertion(int(sel[0])); self._layout.save()
        self._refresh_images_tree()
        self.v_status.set("Изображение удалено"); self._render_now()

    def _apply_image_props(self):
        sel = self._images_tree.selection()
        if not sel or self._layout is None:
            messagebox.showwarning("Внимание", "Выберите вставку"); return
        idx = int(sel[0]); width = None
        w = self._img_width_var.get().strip().replace(",", ".")
        if w:
            try: width = float(w)
            except ValueError: width = None
        self._layout.set_image_insertion_props(idx, caption=self._img_caption_var.get(),
                                               width_cm=width, alignment=self._img_align_var.get() or "center")
        self._layout.save(); self._refresh_images_tree()
        ins = self._layout.data["image_insertions"][idx]
        self.v_status.set("Параметры сохранены")
        self._render_now(anchor_hash=ins.get("after_hash"))

    def _refresh_formulas_tree(self):
        if not hasattr(self, "_formulas_tree") or self._layout is None: return
        tree = self._formulas_tree
        for iid in tree.get_children(): tree.delete(iid)
        for idx, ins in enumerate(self._layout.data.get("formula_insertions", [])):
            tree.insert("", "end", iid=str(idx), values=(
                ins.get("latex", "")[:40], (ins.get("caption") or "")[:30]))

    def _insert_formula(self):
        if not self._edit_hash or self._edit_is_cell:
            messagebox.showwarning("Внимание", "Выберите абзац"); return
        raw = self._formula_latex_text.get("1.0", tk.END).strip()
        if not raw:
            messagebox.showwarning("Внимание", "Введите LaTeX"); return
        self._ensure_layout_loaded()
        anchor = self._edit_hash
        alignment = self._formula_align_var.get() or "center"
        caption = self._formula_caption_var.get()
        # Разбиваем по пустой строке: каждая формула — отдельная вставка
        parts = [p.strip() for p in raw.split("\n\n") if p.strip()]
        if not parts:
            parts = [raw]
        for i, latex in enumerate(parts):
            cap = caption if i == len(parts) - 1 else ""
            self._layout.add_formula_insertion(latex, anchor, position="after",
                                               caption=cap, alignment=alignment)
        self._layout.save(); self._refresh_formulas_tree()
        self._formula_latex_text.delete("1.0", tk.END)
        self._formula_caption_var.set("")
        try: self._formulas_tree.selection_remove(*self._formulas_tree.selection())
        except Exception: pass
        self.v_status.set(f"Вставлено формул: {len(parts)}")
        self._render_now(anchor_hash=anchor)

    def _on_formula_select(self, _event=None):
        sel = self._formulas_tree.selection()
        if not sel or self._layout is None: return
        idx = int(sel[0]); ins = self._layout.data["formula_insertions"][idx]
        self._formula_latex_text.delete("1.0", tk.END)
        self._formula_latex_text.insert("1.0", ins.get("latex", ""))
        self._formula_align_var.set(ins.get("alignment", "center"))
        self._formula_caption_var.set(ins.get("caption", "") or "")

    def _apply_formula_props(self):
        sel = self._formulas_tree.selection()
        if not sel or self._layout is None:
            messagebox.showwarning("Внимание", "Выберите формулу"); return
        idx = int(sel[0])
        self._layout.data["formula_insertions"][idx]["latex"] = self._formula_latex_text.get("1.0", tk.END).strip()
        self._layout.data["formula_insertions"][idx]["caption"] = self._formula_caption_var.get()
        self._layout.data["formula_insertions"][idx]["alignment"] = self._formula_align_var.get() or "center"
        self._layout.save(); self._refresh_formulas_tree()
        self.v_status.set("Формула обновлена"); self._render_now()

    def _remove_formula(self):
        sel = self._formulas_tree.selection()
        if not sel or self._layout is None: return
        self._layout.remove_formula_insertion(int(sel[0])); self._layout.save()
        self._refresh_formulas_tree()
        self.v_status.set("Формула удалена"); self._render_now()

    # ---------- Presets ----------
    def save_preset(self):
        p = filedialog.asksaveasfilename(title="Сохранить конфигурацию", initialdir=str(_HERE),
                                         defaultextension=".json", filetypes=[("JSON", "*.json")])
        if not p: return
        try:
            self._ensure_layout_loaded()
            data = {"version": "1.1",
                    "app_settings": {
                        "source_type": self.v_src_type.get(), "source_path": self.v_src_path.get(),
                        "output": self.v_output.get(),
                        "top": self.v_top.get(), "bottom": self.v_bottom.get(),
                        "left": self.v_left.get(), "right": self.v_right.get(),
                        "font": self.v_font.get(), "font_size": self.v_font_size.get(),
                        "line_spacing": self.v_line_spacing.get(),
                        "page_numbers": self.v_page_numbers.get(),
                        "title_page": self.v_title_page.get(),
                        "title_numbered": self.v_title_numbered.get(),
                        "title_file": self.v_title_file.get(),
                        "meta_title": self.v_meta_title.get(), "meta_author": self.v_meta_author.get(),
                        "meta_subject": self.v_meta_subject.get(), "meta_keywords": self.v_meta_keywords.get(),
                        "meta_created": self.v_meta_created.get(), "meta_modified": self.v_meta_modified.get(),
                        "meta_revision": self.v_meta_revision.get(), "meta_time": self.v_meta_time.get(),
                        "auto_refresh": self.v_auto_refresh.get()},
                    "layout": self._layout.data}
            with open(p, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
            self.v_status.set(f"Сохранено: {p}")
        except Exception as e: messagebox.showerror("Ошибка", str(e))

    def load_preset(self):
        p = filedialog.askopenfilename(title="Загрузить конфигурацию", initialdir=str(_HERE),
                                       filetypes=[("JSON", "*.json")])
        if not p: return
        try:
            with open(p, "r", encoding="utf-8") as f: data = json.load(f)
            if "app_settings" in data:
                app_settings = data["app_settings"]; layout_data = data.get("layout", {})
            else:
                app_settings = data; layout_data = {}
            mapping = {"source_type": self.v_src_type, "source_path": self.v_src_path,
                       "output": self.v_output, "top": self.v_top, "bottom": self.v_bottom,
                       "left": self.v_left, "right": self.v_right, "font": self.v_font,
                       "font_size": self.v_font_size, "line_spacing": self.v_line_spacing,
                       "page_numbers": self.v_page_numbers, "title_page": self.v_title_page,
                       "title_numbered": self.v_title_numbered, "title_file": self.v_title_file,
                       "meta_title": self.v_meta_title, "meta_author": self.v_meta_author,
                       "meta_subject": self.v_meta_subject, "meta_keywords": self.v_meta_keywords,
                       "meta_created": self.v_meta_created, "meta_modified": self.v_meta_modified,
                       "meta_revision": self.v_meta_revision, "meta_time": self.v_meta_time,
                       "auto_refresh": self.v_auto_refresh}
            for k, var in mapping.items():
                if k in app_settings: var.set(app_settings[k])
            if layout_data:
                self._ensure_layout_loaded()
                for key in ("table_styles", "table_insertions", "image_insertions",
                            "formula_insertions", "paragraph_overrides", "cell_overrides",
                            "cell_text_overrides", "char_overrides", "paragraph_order",
                            "imported_csvs", "imported_images", "_seq"):
                    if key in layout_data: self._layout.data[key] = layout_data[key]
                self._layout.save()
            self.v_status.set(f"Загружено: {p}")
            self._on_settings_changed()
        except Exception as e: messagebox.showerror("Ошибка", str(e))

    def show_about(self):
        mj_ok = (_HERE / MATHJAX_REL).exists()
        messagebox.showinfo("О программе",
                            f"DOCX Builder v16.0\n"
                            f"MathJax: {'найден' if mj_ok else 'НЕ НАЙДЕН'}\n{_HERE / MATHJAX_REL}\n"
                            f"F5 — предпросмотр\nCtrl+S — собрать\nCtrl+F — найти/заменить\n"
                            f"В «Структуре»: Ctrl/Shift+клик — мультивыбор; перетаскивание — порядок.")

    def _on_close(self):
        if self._auto_refresh_timer:
            try: self.root.after_cancel(self._auto_refresh_timer)
            except Exception: pass
        self._auto_refresh_timer = None
        try:
            if PREVIEW_HTML.exists(): PREVIEW_HTML.unlink()
        except Exception: pass
        self.root.destroy()


def main():
    root = tk.Tk()
    DocBuilderApp(root)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        try:
            input("\nEnter для выхода...")
        except EOFError:
            pass