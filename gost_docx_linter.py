#!/usr/bin/env python3
"""
gost_docx_linter.py — автономный CLI-инспектор документов Word (.docx)
на соответствие базовым требованиям ГОСТ 7.32–2017 и ГОСТ Р 7.0.100–2018.

Не требует внешних библиотек (только стандартная библиотека Python 3.8+).
Использование:
    python gost_docx_linter.py my_work.docx

Онлайн-версия в браузере (без установки Python):
    https://akademsalon.ru/proverka-oformleniya-po-gostu.html
Быстрая проверка в Telegram за 5 секунд:
    https://t.me/academic_saloon_bot?start=github_cli
"""
from __future__ import annotations

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def twips_to_mm(val: str | None) -> float | None:
    if val is None:
        return None
    try:
        return round(int(val) * 25.4 / 1440.0, 1)
    except ValueError:
        return None


def audit_docx(path: Path) -> int:
    if not path.exists():
        print(f"[ОШИБКА] Файл не найден: {path}", file=sys.stderr)
        return 2
    if not zipfile.is_zipfile(path):
        print(f"[ОШИБКА] {path.name} не является архивом OOXML (.docx). Сохраните документ в формате .docx.", file=sys.stderr)
        return 2

    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            print("[ОШИБКА] Внутри архива отсутствует word/document.xml.", file=sys.stderr)
            return 2
        doc_root = ET.fromstring(zf.read("word/document.xml"))

    issues: list[str] = []
    ok_notes: list[str] = []

    # 1. Проверка полей страницы (ГОСТ 7.32–2017: Л 30, П 10–15, В 20, Н 20 мм)
    sect = doc_root.find(f".//{W}sectPr")
    pg_mar = sect.find(f"{W}pgMar") if sect is not None else None
    if pg_mar is not None:
        left = twips_to_mm(pg_mar.attrib.get(f"{W}left"))
        right = twips_to_mm(pg_mar.attrib.get(f"{W}right"))
        top = twips_to_mm(pg_mar.attrib.get(f"{W}top"))
        bottom = twips_to_mm(pg_mar.attrib.get(f"{W}bottom"))
        if left is not None and abs(left - 30.0) > 1.6:
            issues.append(f"Левое поле {left} мм (по ГОСТ 7.32–2017 требуется 30 мм)")
        if right is not None and not (9.0 <= right <= 16.5):
            issues.append(f"Правое поле {right} мм (по ГОСТ 7.32–2017 требуется 10–15 мм)")
        if top is not None and abs(top - 20.0) > 1.6:
            issues.append(f"Верхнее поле {top} мм (требуется 20 мм)")
        if bottom is not None and abs(bottom - 20.0) > 1.6:
            issues.append(f"Нижнее поле {bottom} мм (требуется 20 мм)")
        if not issues:
            ok_notes.append(f"Поля страницы в норме: Л {left} / П {right} / В {top} / Н {bottom} мм")
    else:
        issues.append("Не удалось определить параметры полей страницы (w:pgMar)")

    # 2. Титульный лист без номера (w:titlePg)
    if sect is not None and sect.find(f"{W}titlePg") is not None:
        ok_notes.append("Особый колонтитул первой страницы включён (номер на титульном листе скрыт)")
    else:
        issues.append("Не включён особый колонтитул титульного листа (w:titlePg)")

    # 3. Подсчёт слов, таблиц и проверка Markdown-артефактов ИИ
    paragraphs = doc_root.findall(f".//{W}body/{W}p")
    tables = doc_root.findall(f".//{W}body/{W}tbl")
    texts: list[str] = []
    md_hits = 0
    for p in paragraphs:
        t = "".join((node.text or "") for node in p.findall(f".//{W}t")).strip()
        if t:
            texts.append(t)
            if "**" in t or t.startswith("###") or t.startswith("## "):
                md_hits += 1

    full_text = "\n".join(texts)
    words = len(re.findall(r"\S+", full_text))
    upper_join = full_text.upper()

    for sec_name, variants in [
        ("ВВЕДЕНИЕ", ("ВВЕДЕНИЕ",)),
        ("ЗАКЛЮЧЕНИЕ", ("ЗАКЛЮЧЕНИЕ", "ВЫВОДЫ")),
        ("СПИСОК ИСТОЧНИКОВ", ("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ЛИТЕРАТУРЫ", "БИБЛИОГРАФИЧЕСКИЙ СПИСОК")),
    ]:
        if any(v in upper_join for v in variants):
            ok_notes.append(f"Раздел «{sec_name}» присутствует")

    if md_hits:
        issues.append(f"Обнаружены необработанные символы разметки Markdown (**, ###) в {md_hits} абз.")

    print(f"=== ГОСТ-аудит файла: {path.name} ===")
    print(f"Абзацев: {len(texts)} | Слов: {words} | Таблиц: {len(tables)}")
    for note in ok_notes:
        print(f"  [OK]   {note}")
    for err in issues:
        print(f"  [WARN] {err}")
    if not issues:
        print("\nИтог: базовых отклонений от геометрии ГОСТ 7.32–2017 не обнаружено.")
    else:
        print(f"\nИтог: найдено отклонений — {len(issues)}.")
    print("Полный разбор шрифтов, интервалов, DOI и шаблонов: https://akademsalon.ru/templates/")
    return 0 if not issues else 1


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Использование: python gost_docx_linter.py <файл.docx>")
        sys.exit(1)
    sys.exit(audit_docx(Path(sys.argv[1])))
