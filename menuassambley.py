#!/usr/bin/env python3
"""
menuassambley.py — интерактивный интерфейс для assemble.py.

Шаги:
  1) источник (один файл или папка)
  2) метаданные
  3) оформление (отступы, шрифт, кегль, нумерация)
  4) титульный лист
  5) имя итогового файла
  6) предпросмотр и подтверждение
"""

import sys
import re
from pathlib import Path
from datetime import datetime

# Гарантированно ищем assemble.py рядом со скриптом
_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

try:
    import assemble
except ImportError as e:
    print(f"[!] Не удалось импортировать assemble.py: {e}")
    print(f"[i] Текущая папка: {_HERE}")
    print(f"[i] Файлы рядом:")
    for f in sorted(_HERE.iterdir()):
        if f.is_file():
            print(f"     {f.name}")
    input("\n── Enter для выхода ──")
    sys.exit(1)


# =====================================================================
#                           ВВОД
# =====================================================================

def ask(prompt, default=None, required=False):
    hint = f" [{default}]" if default not in (None, "") else ""
    while True:
        v = input(f"{prompt}{hint}: ").strip()
        if v:
            return v
        if default not in (None, ""):
            return default
        if not required:
            return ""
        print("  ! требуется значение")


def ask_yn(prompt, default="n"):
    hint = "Y/n" if default == "y" else "y/N"
    v = input(f"{prompt} [{hint}]: ").strip().lower()
    if not v:
        return default == "y"
    return v in ("y", "yes", "д", "да", "1")


def clean_path(raw: str) -> str:
    return raw.strip().strip('"').strip("'")


# =====================================================================
#                           ИСТОЧНИК
# =====================================================================

def ext_to_kind(p: Path):
    return {".md": "md", ".txt": "text", ".py": "py"}.get(p.suffix.lower())


def parse_selection(s, maxn):
    s = s.strip().lower()
    if s in ("a", "*"):
        return list(range(1, maxn + 1))
    if not s:
        return []
    out = []
    for part in s.split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return sorted({n for n in out if 1 <= n <= maxn})


def filename_to_title(name):
    stem = Path(name).stem
    stem = re.sub(r"^\d+[_\-\s.]*", "", stem)
    stem = stem.replace("_", " ").replace("-", " ").strip()
    return stem.capitalize() if stem else Path(name).stem


def ask_source():
    print("\n=== Шаг 1. Источник ===")
    print("  1 — один .md файл")
    print("  2 — папка с несколькими .md/.txt файлами")
    print("[i] Совет: перетащите файл/папку из Проводника — путь вставится сам.")

    choice = ask("Тип источника", "1")

    if choice == "1":
        while True:
            p = Path(clean_path(ask("Путь к файлу", "article.md", required=True)))
            if p.is_file():
                return "file", p, False
            print(f"  ! файл не найден: {p}")

    while True:
        folder = Path(clean_path(ask("Папка с исходниками", "src", required=True)))
        if folder.is_dir():
            break
        print(f"  ! папка не найдена: {folder}")

    files = sorted(f for f in folder.iterdir()
                   if f.is_file() and ext_to_kind(f))
    if not files:
        print(f"  ! в '{folder}' нет .md/.txt/.py")
        for f in sorted(folder.iterdir()):
            print(f"     {'[DIR] ' if f.is_dir() else '      '}{f.name}")
        sys.exit(1)

    print(f"\nНайдено {len(files)} файлов:")
    for i, f in enumerate(files, 1):
        print(f"  [{i:2d}] {f.name}")
    print("Номера через запятую, диапазон через '-', 'a' = все")

    while True:
        idx = parse_selection(ask("Выбор", "a"), len(files))
        if idx:
            break
        print("  ! ничего не выбрано")

    chosen = [files[i - 1] for i in idx]
    add_titles = ask_yn("Подставлять имена файлов как заголовки разделов?", "y")
    return "folder", chosen, add_titles


# =====================================================================
#                           МЕТАДАННЫЕ
# =====================================================================

PARAM_FIELDS = [
    ("title",            "Заголовок",                                   "str"),
    ("author",           "Автор",                                       "str"),
    ("subject",          "Тема",                                        "str"),
    ("keywords",         "Ключевые слова",                              "str"),
    ("last_modified_by", "Кем изменён",                                 "str"),
    ("created",          "Дата создания (YYYY-MM-DD HH:MM:SS)",         "dt"),
    ("modified",         "Дата последних правок (YYYY-MM-DD HH:MM:SS)","dt"),
    ("total_time_min",   "Общее время работы (мин)",                    "int"),
    ("revision",         "Общее число правок",                          "int"),
]


def parse_dt(s):
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"неверный формат даты: {s}")


def edit_params(meta: dict) -> dict:
    print("\n=== Шаг 2. Метаданные ===")
    print("Enter = оставить текущее\n")
    new = dict(meta)
    for key, label, kind in PARAM_FIELDS:
        cur = new.get(key)
        if isinstance(cur, datetime):
            shown = cur.strftime("%Y-%m-%d %H:%M:%S")
        elif cur is None:
            shown = ""
        else:
            shown = str(cur)
        raw = ask(label, shown)
        if raw == shown:
            continue
        try:
            if kind == "dt":   new[key] = parse_dt(raw)
            elif kind == "int": new[key] = int(raw)
            else:               new[key] = raw
        except Exception as e:
            print(f"  ! ошибка: {e} (оставлено прежнее)")
    return new


# =====================================================================
#                           ОФОРМЛЕНИЕ
# =====================================================================

def edit_style(style: dict) -> dict:
    print("\n=== Шаг 3. Оформление ===")
    print("Enter = оставить текущее\n")
    new = dict(style)

    for key, label in [
        ("top",    "Отступ сверху (см)"),
        ("bottom", "Отступ снизу (см)"),
        ("left",   "Отступ слева (см)"),
        ("right",  "Отступ справа (см)"),
    ]:
        cur = new[key]
        v = input(f"{label} [{cur}]: ").strip().replace(",", ".")
        if v:
            try:
                new[key] = float(v)
            except ValueError:
                print(f"  ! не число: {v!r}")

    v = input(f"Шрифт [{new['font']}]: ").strip()
    if v:
        new["font"] = v

    v = input(f"Кегль шрифта [{new['font_size']}]: ").strip()
    if v:
        try:
            new["font_size"] = int(v)
        except ValueError:
            print(f"  ! не целое: {v!r}")

    cur = "y" if new["page_numbers"] else "n"
    v = input(f"Нумеровать страницы? [{cur}]: ").strip().lower()
    if v:
        new["page_numbers"] = v in ("y", "yes", "д", "да", "1")

    return new


# =====================================================================
#                           ТИТУЛЬНЫЙ ЛИСТ
# =====================================================================

def edit_title_page(style: dict) -> dict:
    print("\n=== Шаг 4. Титульный лист ===")
    new = dict(style)
    new["title_page"] = ask_yn("Создавать титульный лист?", "n")
    if new["title_page"]:
        new["title_numbered"] = ask_yn("Нумеровать титульный лист?", "n")
        raw = ask("Файл титула (.docx), Enter = пустой лист", "")
        new["title_file"] = clean_path(raw) if raw else ""
    else:
        new["title_numbered"] = False
        new["title_file"] = ""
    return new


# =====================================================================
#                           ПРЕДПРОСМОТР
# =====================================================================

def preview(sources, meta, style, out_path):
    print("\n" + "─" * 62)
    print("  ПРЕДПРОСМОТР")
    print("─" * 62)
    print(f"Файл          : {out_path}")
    print(f"Разделов      : {len(sources)}")
    for i, (path, kind, title) in enumerate(sources[:10], 1):
        t = title or "(без заголовка)"
        print(f"  {i:2d}. {Path(path).name}  →  {t}")
    if len(sources) > 10:
        print(f"  ... ещё {len(sources) - 10}")

    print("\nМетаданные:")
    print(f"  Заголовок   : {meta.get('title')}")
    print(f"  Автор       : {meta.get('author')}")
    print(f"  Создан      : {meta.get('created')}")
    print(f"  Изменён     : {meta.get('modified')}")
    print(f"  Правок      : {meta.get('revision')}")
    print(f"  Время (мин) : {meta.get('total_time_min')}")

    print("\nОформление:")
    print(f"  Отступы, см : верх {style['top']}, низ {style['bottom']}, "
          f"слева {style['left']}, справа {style['right']}")
    print(f"  Шрифт       : {style['font']}, {style['font_size']} pt")
    print(f"  Стр. номера : {'да' if style['page_numbers'] else 'нет'}")
    print(f"  Титул       : {'да' if style['title_page'] else 'нет'}")
    if style["title_page"]:
        print(f"    нумеровать: {'да' if style['title_numbered'] else 'нет'}")
        print(f"    файл      : {style['title_file'] or '(пустой лист)'}")
    print("─" * 62)


# =====================================================================
#                           MAIN
# =====================================================================

def main():
    print("=" * 62)
    print("  Сборка .docx")
    print("=" * 62)

    src_type, src_files, add_titles = ask_source()

    meta = dict(assemble.META)
    print("\n=== Шаг 2. Метаданные ===")
    if ask_yn("Редактировать метаданные?", "n"):
        meta = edit_params(meta)
    else:
        print("  → метаданные оставлены по умолчанию")

    style = dict(assemble.STYLE)
    print("\n=== Шаг 3. Оформление ===")
    if ask_yn("Редактировать оформление?", "y"):
        style = edit_style(style)
    else:
        print("  → оформление оставлено по умолчанию "
              "(A4, TNR 14pt, поля 2/2/2.5/1.5, нумерация)")

    style = edit_title_page(style)

    print("\n=== Шаг 5. Итоговый файл ===")
    out_raw = ask("Имя файла", "output.docx", required=True)
    out_path = Path(clean_path(out_raw))
    if out_path.exists():
        if not ask_yn(f"Файл '{out_path}' существует. Перезаписать?", "y"):
            print("  → отменено")
            return

    # Формируем sources
    if src_type == "file":
        sources = [(str(src_files), ext_to_kind(src_files), None)]
    else:
        sources = []
        for f in src_files:
            t = filename_to_title(f.name) if add_titles else None
            sources.append((str(f), ext_to_kind(f), t))

    preview(sources, meta, style, out_path)

    if not ask_yn("Собирать?", "y"):
        print("  → отменено")
        return

    print("\nСобираю...")
    assemble.assemble(out_path, sources=sources, meta=meta, style=style)

    if out_path.exists():
        print(f"[i] размер: {out_path.stat().st_size} байт")

    if ask_yn("\nПоказать итоговые метаданные файла?", "n"):
        assemble.verify(out_path)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n[!] прервано")
    except Exception:
        import traceback
        print("\n=== ОШИБКА ===")
        traceback.print_exc()
    finally:
        try:
            input("\n── Enter для выхода ──")
        except EOFError:
            pass