"""Интервал после абзаца 0 пт и записи списка литературы по левому краю (если методичка не требует иного).

Использование:
    py -I docx_spacing.py <работа.docx> <результат.docx> [--from "ВВЕДЕНИЕ"] [--bib-start "СПИСОК ЛИТЕРАТУРЫ"]
                          [--bib-end "ПРИЛОЖЕНИЕ"] [--styles Normal,"Body Text"] [--no-bib-left]
- Меняются обычные абзацы (по умолчанию стиль Normal) тела документа начиная с абзаца, текст которого
  начинается с --from (титул и содержание обычно не трогают — их делает шаблон кафедры).
- Абзацы в таблицах не трогаются. Заголовки не трогаются (у них свои отступы).
- Между началом списка и --bib-end записи вида «1. …» и записи с автонумерацией Word выравниваются
  по левому краю: при выравнивании по ширине длинные URL и DOI растягивают строки огромными пробелами.
  Начало списка по умолчанию находится само: абзац «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ», «СПИСОК ЛИТЕРАТУРЫ»,
  «СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ», «БИБЛИОГРАФИЧЕСКИЙ СПИСОК» и т. п.; иначе указать --bib-start.
  Если методичка требует выравнивание по ширине и для списка, запускать с --no-bib-left.
- Строки оглавления при поиске --from и начала списка пропускаются.
Исходный файл не меняется. Проверка после: docx_dump.py (строка «абзацев с интервалом после ≠ 0»)."""
import argparse
import re
import sys

BIB_AUTO = re.compile(r"(СПИСОК\s+(ИСПОЛЬЗОВАНН|ЛИТЕРАТУР|ИСТОЧНИК)|БИБЛИОГРАФИ)")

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
    ap.add_argument("--bib-start")
    ap.add_argument("--bib-end", default="ПРИЛОЖЕНИЕ")
    ap.add_argument("--styles", default="Normal")
    ap.add_argument("--no-bib-left", action="store_true")
    a = ap.parse_args()
    styles = {s.strip() for s in a.styles.split(",")}
    doc = Document(a.src)
    body = doc.element.body
    started = in_bib = changed = aligned = nonzero = bib_found = 0
    for p in doc.paragraphs:
        txt = p.text.strip()
        if p.style.name.lower().replace(" ", "").startswith(("toc", "оглавление", "содержание")):
            continue                                       # строки оглавления
        if not started:
            started = txt.startswith(a.start)
            if not started:
                continue
        if (txt.upper().startswith(a.bib_start.upper()) if a.bib_start else BIB_AUTO.match(txt.upper())):
            in_bib = bib_found = 1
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
        numbered = re.match(r"\d+\.\s", txt) or (p._p.pPr is not None and p._p.pPr.numPr is not None)
        if in_bib and not a.no_bib_left and numbered and txt and p.paragraph_format.alignment != WD_ALIGN_PARAGRAPH.LEFT:
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            aligned += 1
    if not started:
        sys.exit(f"не найден абзац, начинающийся с «{a.start}» — укажите --from")
    if not bib_found and not a.no_bib_left:
        print("раздел списка литературы не найден — выравнивание записей не менялось; укажите --bib-start")
    doc.save(a.out)
    print(f"интервал после 0 пт выставлен явно у {changed} абзацев (из них было задано ненулевое значение у {nonzero}); записей списка по левому краю: {aligned}; записано: {a.out}")


if __name__ == "__main__":
    main()
