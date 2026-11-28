"""Интервал после абзаца 0 пт (частое требование кафедр) и записи списка литературы по левому краю.

Использование:
    py -I docx_spacing.py <работа.docx> <результат.docx> [--from "ВВЕДЕНИЕ"] [--bib-start "СПИСОК ИСПОЛЬЗОВАННОЙ"]
                          [--bib-end "ПРИЛОЖЕНИЕ"] [--styles Normal,"Body Text"]
- Меняются обычные абзацы (по умолчанию стиль Normal) тела документа начиная с абзаца, текст которого
  начинается с --from (титул и содержание обычно не трогают — их делает шаблон кафедры).
- Абзацы в таблицах не трогаются. Заголовки не трогаются (у них свои отступы).
- Между --bib-start и --bib-end записи вида «1. …» выравниваются по левому краю: при выравнивании
  по ширине длинные URL и DOI растягивают строки огромными пробелами.
Исходный файл не меняется. Проверка после: docx_dump.py (строка «абзацев с интервалом после ≠ 0»)."""
import argparse
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("src")
    ap.add_argument("out")
    ap.add_argument("--from", dest="start", default="ВВЕДЕНИЕ")
    ap.add_argument("--bib-start", default="СПИСОК ИСПОЛЬЗОВАННОЙ")
    ap.add_argument("--bib-end", default="ПРИЛОЖЕНИЕ")
    ap.add_argument("--styles", default="Normal")
    a = ap.parse_args()
    styles = {s.strip() for s in a.styles.split(",")}
    doc = Document(a.src)
    body = doc.element.body
    started = in_bib = changed = aligned = nonzero = 0
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not started:
            started = txt.startswith(a.start)
            if not started:
                continue
        if txt.upper().startswith(a.bib_start.upper()):
            in_bib = 1
        elif in_bib and txt.upper().startswith(a.bib_end.upper()):
            in_bib = 0
        if p._p.getparent() is not body or p.style.name not in styles:
            continue
        sa = p.paragraph_format.space_after
        if sa != Pt(0):
            # None = «как в стиле»: у стиля Normal по умолчанию Word часто стоит 8 пт, поэтому ставим 0 явно
            p.paragraph_format.space_after = Pt(0)
            changed += 1
            nonzero += sa is not None
        if in_bib and re.match(r"\d+\.\s", txt) and p.paragraph_format.alignment != WD_ALIGN_PARAGRAPH.LEFT:
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            aligned += 1
    if not started:
        sys.exit(f"не найден абзац, начинающийся с «{a.start}» — укажите --from")
    doc.save(a.out)
    print(f"интервал после 0 пт выставлен явно у {changed} абзацев (из них было задано ненулевое значение у {nonzero}); записей списка по левому краю: {aligned}; записано: {a.out}")


if __name__ == "__main__":
    main()
