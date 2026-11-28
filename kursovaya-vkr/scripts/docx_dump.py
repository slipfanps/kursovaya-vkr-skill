"""Выгрузка .docx в текст по абзацам: номер, стиль, интервалы, выравнивание, отступ, разрывы страниц, таблицы.

Зачем: читать работу пользователя целиком и ссылаться на абзацы по номеру; видеть оформление
(интервал после абзаца, стили заголовков), не открывая Word. Файл только читается.

Использование:
    py -I docx_dump.py <работа.docx> [<выход.txt>] [--no-format]
Без выходного файла печатает в консоль. В конце — сводка: шрифт стиля Normal, поля страницы,
число абзацев и таблиц, сколько абзацев с интервалом после ≠ 0 (частое замечание преподавателей).
Формулы редактора Word показываются как «⟦формула: …⟧», ссылки на сноски — «[^N]»,
текст сносок — отдельным блоком в конце (в черновиках со сносками ссылки стоят именно там)."""
import os
import sys

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import W, note_numbers, note_texts, para_text  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")


def pt(x):
    return None if x is None else round(x.pt, 1)


def main(argv):
    if len(argv) < 2:
        sys.exit(__doc__)
    src = argv[1]
    out = argv[2] if len(argv) > 2 and not argv[2].startswith("--") else None
    fmt = "--no-format" not in argv
    doc = Document(src)
    notes = note_numbers(doc.element.body)
    cell = lambda c: " / ".join(para_text(p, False, notes, True) for p in c._tc.iter(W + "p"))
    lines, pi, ti, nonzero = [], 0, 0, 0
    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[1]
        if tag == "p":
            p = Paragraph(child, doc)
            pi += 1
            pf = p.paragraph_format
            sa = pt(pf.space_after)
            if sa not in (None, 0) and p.text.strip():
                nonzero += 1
            info = ""
            if fmt:
                br = "|РАЗРЫВ_СТР" if ('w:br' in child.xml and 'type="page"' in child.xml) else ""
                ind = pt(pf.first_line_indent)
                info = f"|до={pt(pf.space_before)}|после={sa}|абз.отступ={ind}|выравн={pf.alignment}{br}"
            lines.append(f"[P{pi}|{p.style.name}{info}] {para_text(child, False, notes, True)}")
        elif tag == "tbl":
            ti += 1
            lines.append(f"[ТАБЛИЦА {ti}]")
            for r in Table(child, doc).rows:
                lines.append("  | " + " | ".join(cell(c) for c in r.cells) + " |")
            lines.append(f"[/ТАБЛИЦА {ti}]")
    fn = note_texts(doc, notes, italic=False, keep_nbsp=True)
    if fn:
        lines += ["", f"[СНОСКИ: {len(fn)}]"] + fn
    text = "\n".join(lines)
    if out:
        open(out, "w", encoding="utf-8").write(text)
    else:
        print(text)
    st = doc.styles["Normal"]
    sec = doc.sections[0]
    print("\n--- сводка ---")
    print("Normal: шрифт", st.font.name, st.font.size.pt if st.font.size else None,
          "| интервал после", pt(st.paragraph_format.space_after), "| межстрочный", st.paragraph_format.line_spacing)
    print("поля, см (Л/П/В/Н):", *(round(x.cm, 2) for x in (sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin)))
    print(f"абзацев: {pi}; таблиц: {ti}; абзацев с текстом и интервалом после ≠ 0: {nonzero}")
    if out:
        print("записано:", out)


if __name__ == "__main__":
    main(sys.argv)
