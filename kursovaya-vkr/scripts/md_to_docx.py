"""Сборка .docx из черновиков Markdown (по разделам) — с оформлением, принятым в большинстве вузов РФ.

Зачем: текст пишется и проверяется в .md (его легко сравнивать, править и прогонять скриптами),
а в Word попадает одной командой. Повторный запуск пересобирает файл целиком: ручные правки в Word
после сборки пропадут — поэтому после того, как пользователь начал править итоговый .docx сам,
дальше только точечные замены (docx_replace.py).

Использование:
    py -I md_to_docx.py --out работа.docx [--template шаблон.docx --keep-until "ВВЕДЕНИЕ"] [--toc]
                        [--font "Times New Roman"] [--size 14] [--indent 1.25] [--line 1.5]
                        [--margins 3,1.5,2,2] [--page-numbers] [--no-first-page-number]
                        [--code-font "Courier New"] [--code-size 10] [--no-nbsp-percent] раздел1.md раздел2.md …
Файлы глав перечислять явно и по порядку. Маски («review/ГЛАВА_*.md») скрипт раскрывает сам, по алфавиту;
в review/ лежат и рабочие заметки — их в сборку не подавать.
--template: взять стили, поля и начало документа (титул, содержание) из файла кафедры или прошлой версии;
            с --keep-until сохраняется всё до абзаца, который начинается с этого текста, остальное заменяется.
--replace-between "<заголовок A>" "<заголовок B>" (вместе с --template): заменить в готовой работе одну область —
            от абзаца, который начинается с A (включительно), до абзаца, который начинается с B (не включая).
            Всё остальное (титул, оглавление, другие главы, приложения, разрывы разделов) остаётся как было.
            md должен начинаться с заголовка A. Абзацы оглавления (стили TOC, поле содержания) при поиске
            пропускаются; если A или B найдены не один раз, скрипт остановится и покажет кандидатов.
            --font/--size/--indent/--line задать как в самой работе (новые абзацы оформляются по ним).
            Пример: py -I md_to_docx.py --template итог.docx --replace-between "1.2" "1.3" --out итог_2.docx глава_1_2.md
--toc:      вставить «СОДЕРЖАНИЕ» и поле оглавления (обновить в Word: правой кнопкой → «Обновить поле» → «целиком», или F9).
--margins:  левое, правое, верхнее, нижнее поле в см (если нет шаблона). ПРОВЕРИТЬ ПО МЕТОДИЧКЕ.
--page-numbers: номер страницы внизу по центру (в разделах, где номера в колонтитуле ещё нет);
            --no-first-page-number — без номера на первой странице (титул считается, но номер не печатается).
--code-font, --code-size: шрифт и кегль листингов (по методичке; по умолчанию Courier New, 10).
--no-nbsp-percent: не ставить неразрывный пробел перед «%» (если пользователь решил иначе).

Разметка .md:
  «# …» — заголовок главы (с новой страницы, по центру); «## …» — раздел; «### …» — подраздел;
  абзацы разделяются пустой строкой; *курсив*, **полужирный**, ***оба***;
  строки «| … |» — таблица (первая строка — шапка; строка «|---|» пропускается);
  абзац «Таблица N – название» (и «Таблица А.1 – …» в приложении) — подпись таблицы: над таблицей,
  слева, без отступа; тире или дефис после номера обязательны, иначе это обычный абзац («Таблица 2 показывает…»);
  у таблицы шапка повторяется на каждой новой странице («Продолжение таблицы N» Word сам не пишет);
  «![Рисунок N – название](путь/к/картинке.png)» — рисунок по центру и подпись под ним;
  абзац «Рисунок N – …» без картинки — подпись по центру; «Листинг N – …» — подпись листинга (слева);
  блок между строками «```» — листинг кода: моноширинный шрифт, одинарный интервал, без отступа,
  пробелы сохраняются, разметка и неразрывные пробелы внутри не применяются; `код` в строке — моноширинным;
  строка «$$ текст формулы $$ (3)» — формула по центру, номер у правого края; следующий абзац,
  начинающийся с «где», — без отступа. Это обычный текст: формулы редактора Word скрипт не создаёт —
  сложные формулы вставить в Word после сборки (на их месте можно оставить строку-формулу);
  H~2~O — нижний индекс, м^3^ — верхний (без пробелов внутри);
  абзац, начинающийся с «{c}», — по центру без отступа; строки «- …» — пункты списка с тире.
Сносок скрипт не создаёт: подстрочные ссылки ставятся в Word после сборки.
Неразрывные пробелы ставятся сами: после инициалов, в «с. 15», «S. 19», «p. 3», «2008 гг.», перед «%»."""
import argparse
import os
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import expand, md_blocks  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")


OPT = {"nbsp_percent": True, "code_font": "Courier New"}
INLINE = re.compile(r"(\*\*\*|\*\*|\*|~[^~\s]+~|\^[^\^\s]+\^)")
CAPTION = re.compile(r"(Таблица|Рисунок|Листинг) (?:[А-ЯЁA-Z]\.)?\d+(?:\.\d+)? ?[–—-] ")
FORMULA = re.compile(r"\$\$(.+?)\$\$\s*(\(\s*[\w.]+\s*\))?\s*$")


def nbsp(t):
    t = re.sub(r"(?<![А-ЯЁA-Zа-яёa-z])([А-ЯЁA-Z]\.(?:-[А-ЯЁA-Z]\.)?) (?=[А-ЯЁA-Z])", "\\1\u00a0", t)
    t = re.sub(r"\b(S\.|с\.|p\.|pp\.|т\.|№) (?=\d)", "\\1\u00a0", t)
    t = re.sub(r"(\d) (гг?\.|вв?\.|%)" if OPT["nbsp_percent"] else r"(\d) (гг?\.|вв?\.)", "\\1\u00a0\\2", t)
    return t


def add_run(par, text, font, size, bold=False, italic=False, sub=False, sup=False):
    r = par.add_run(text)
    r.bold, r.italic = bold or None, italic or None
    r.font.name, r.font.size = font, Pt(size)
    r._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    r.font.color.rgb = RGBColor(0, 0, 0)
    if sub:
        r.font.subscript = True
    if sup:
        r.font.superscript = True
    return r


def add_inline(par, text, font, size, bold=False, italic=False):
    b, i = bold, italic
    for seg in re.split(r"(`[^`]+`)", text):
        if len(seg) > 1 and seg[0] == seg[-1] == "`":            # `код` — моноширинным, без разметки
            add_run(par, seg[1:-1], OPT["code_font"], size, b, i)
            continue
        for tok in INLINE.split(nbsp(seg)):
            if tok == "***":
                b, i = not b, not i
            elif tok == "**":
                b = not b
            elif tok == "*":
                i = not i
            elif len(tok) > 2 and tok[0] == tok[-1] == "~":
                add_run(par, tok[1:-1], font, size, b, i, sub=True)
            elif len(tok) > 2 and tok[0] == tok[-1] == "^":
                add_run(par, tok[1:-1], font, size, b, i, sup=True)
            elif tok:
                add_run(par, tok, font, size, b, i)


def fmt(par, indent, line, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first=True):
    pf = par.paragraph_format
    pf.first_line_indent = Cm(indent) if first else Cm(0)
    pf.space_before, pf.space_after = Pt(0), Pt(0)
    pf.line_spacing = line
    pf.alignment = align


def add_toc(doc, a):
    p = doc.add_paragraph()
    fmt(p, 0, a.line, WD_ALIGN_PARAGRAPH.CENTER, first=False)
    add_inline(p, "СОДЕРЖАНИЕ", a.font, a.size, bold=True)
    p = doc.add_paragraph()
    r = p.add_run()
    for kind, txt in (("begin", None), (None, 'TOC \\o "1-3" \\h \\z \\u'), ("separate", None), (None, None), ("end", None)):
        if kind:
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), kind)
            r._r.append(e)
        elif txt:
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = txt
            r._r.append(e)
        else:
            t = OxmlElement("w:t")
            t.text = "Обновите оглавление в Word (F9)."
            r._r.append(t)
    p.add_run().add_break(WD_BREAK.PAGE)


def heading(doc, level, text, a, first_h1):
    p = doc.add_paragraph(style=f"Heading {level}" if f"Heading {level}" in [s.name for s in doc.styles] else None)
    if level == 1:
        if not first_h1:
            p.paragraph_format.page_break_before = True
        fmt(p, 0, a.line, WD_ALIGN_PARAGRAPH.CENTER, first=False)
    else:
        fmt(p, a.indent, a.line, WD_ALIGN_PARAGRAPH.JUSTIFY)
        p.paragraph_format.space_before = Pt(a.size)
    p.paragraph_format.keep_with_next = True
    add_inline(p, text, a.font, a.size, bold=True, italic=(level == 3))


def table(doc, rows, a):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid" if "Table Grid" in [s.name for s in doc.styles] else None
    small = a.size - 2 if len(rows[0]) >= 4 else a.size
    for ri, r in enumerate(rows):
        for ci in range(len(rows[0])):
            cell = t.cell(ri, ci)
            p = cell.paragraphs[0]
            fmt(p, 0, 1.0, WD_ALIGN_PARAGRAPH.LEFT if ri else WD_ALIGN_PARAGRAPH.CENTER, first=False)
            add_inline(p, r[ci] if ci < len(r) else "", a.font, small, bold=(ri == 0))
    trpr = t.rows[0]._tr.get_or_add_trPr()                  # шапка повторяется на новой странице
    hdr = OxmlElement("w:tblHeader")
    hdr.set(qn("w:val"), "true")
    trpr.append(hdr)
    return t


def listing(doc, code, a):
    """Блок кода: строка = абзац, моноширинный шрифт, одинарный интервал, пробелы как в исходнике."""
    lines = code.replace("\t", "    ").split("\n")
    for k, ln in enumerate(lines):
        p = doc.add_paragraph()
        fmt(p, 0, 1.0, WD_ALIGN_PARAGRAPH.LEFT, first=False)
        if len(lines) <= 40 and k < len(lines) - 1:      # короткий листинг не рвётся между страницами
            p.paragraph_format.keep_with_next = True
        add_run(p, ln or " ", a.code_font, a.code_size)


def formula(doc, expr, num, a):
    """Строка-формула: текст по центру, номер «(N)» у правого края (табуляцией)."""
    p = doc.add_paragraph()
    if not num:
        fmt(p, 0, a.line, WD_ALIGN_PARAGRAPH.CENTER, first=False)
        add_inline(p, expr.strip(), a.font, a.size)
        return
    fmt(p, 0, a.line, WD_ALIGN_PARAGRAPH.LEFT, first=False)
    sec = doc.sections[-1]
    width = sec.page_width - sec.left_margin - sec.right_margin
    p.paragraph_format.tab_stops.add_tab_stop(Emu(int(width / 2)), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Emu(int(width)), WD_TAB_ALIGNMENT.RIGHT)
    add_inline(p, "\t" + expr.strip() + "\t" + num.replace(" ", ""), a.font, a.size)


def page_numbers(doc, a):
    """Поле PAGE внизу по центру в каждом разделе, где номера ещё нет; при желании — без номера на первой странице."""
    for k, sec in enumerate(doc.sections, 1):
        if a.no_first_page_number:
            sec.different_first_page_header_footer = True
        if not a.page_numbers or (k > 1 and sec.footer.is_linked_to_previous):
            continue
        ft = sec.footer
        if "PAGE" in ft._element.xml:
            print(f"раздел {k}: в нижнем колонтитуле уже есть номер страницы — не трогаю")
            continue
        p = ft.paragraphs[0] if ft.paragraphs and not ft.paragraphs[0].text.strip() else ft.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = add_run(p, "", a.font, a.size)
        for kind, txt in (("begin", None), ("instr", " PAGE "), ("separate", None), ("text", "1"), ("end", None)):
            if kind == "instr":
                e = OxmlElement("w:instrText")
                e.set(qn("xml:space"), "preserve")
                e.text = txt
            elif kind == "text":
                e = OxmlElement("w:t")
                e.text = txt
            else:
                e = OxmlElement("w:fldChar")
                e.set(qn("w:fldCharType"), kind)
            r._r.append(e)


def _text(e):
    return "".join(x.text or "" for x in e.iter(qn("w:t"))).strip()


def _is_toc(p):
    st = p.find(qn("w:pPr") + "/" + qn("w:pStyle"))
    name = (st.get(qn("w:val")) if st is not None else "") or ""
    return name.lower().replace(" ", "").startswith(("toc", "оглавление", "содержание"))


def find_region(body, start, stop):
    """Найти область [A, B) среди абзацев верхнего уровня, пропуская оглавление. Остановиться при неоднозначности."""
    els = [e for e in body.iterchildren() if e.tag != qn("w:sectPr")]

    def hits(prefix, frm):
        return [i for i in range(frm, len(els)) if els[i].tag == qn("w:p") and not _is_toc(els[i])
                and _text(els[i]).startswith(prefix)]

    found = hits(start, 0)
    if len(found) != 1:
        sys.exit(f"абзацев, начинающихся с «{start}», найдено {len(found)} (нужен ровно 1): "
                 + "; ".join(f"№{i}: {_text(els[i])[:60]}" for i in found[:8]))
    i0 = found[0]
    after = hits(stop, i0 + 1)
    if not after:
        sys.exit(f"после «{start}» нет абзаца, начинающегося с «{stop}»")
    if len(after) > 1:
        print(f"предупреждение: «{stop}» встречается после «{start}» {len(after)} раз, берётся первое: "
              f"№{after[0]}: {_text(els[after[0]])[:60]}")
    i1 = after[0]
    region = els[i0:i1]
    if any(e.find(".//" + qn("w:sectPr")) is not None for e in region):
        sys.exit("в области есть разрыв раздела (смена полей или ориентации) — сузить область или заменить вручную")
    print(f"удаляется элементов: {len(region)} (абзацев: {sum(e.tag == qn('w:p') for e in region)}, "
          f"таблиц: {sum(e.tag == qn('w:tbl') for e in region)}), от «{_text(els[i0])[:50]}» "
          f"до «{_text(els[i1])[:50]}»")
    return els[i1], region


def drop_orphan_bookmarks(body):
    """После удаления области убрать закладки, у которых осталась только одна половина."""
    starts = {b.get(qn("w:id")) for b in body.iter(qn("w:bookmarkStart"))}
    ends = {b.get(qn("w:id")) for b in body.iter(qn("w:bookmarkEnd"))}
    for tag, other in ((qn("w:bookmarkStart"), ends), (qn("w:bookmarkEnd"), starts)):
        for b in list(body.iter(tag)):
            if b.get(qn("w:id")) not in other:
                b.getparent().remove(b)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("parts", nargs="+")
    ap.add_argument("--out", required=True)
    ap.add_argument("--template")
    ap.add_argument("--keep-until")
    ap.add_argument("--replace-between", nargs=2, metavar=("A", "B"))
    ap.add_argument("--toc", action="store_true")
    ap.add_argument("--font", default="Times New Roman")
    ap.add_argument("--size", type=float, default=14)
    ap.add_argument("--indent", type=float, default=1.25)
    ap.add_argument("--line", type=float, default=1.5)
    ap.add_argument("--margins", default="3,1.5,2,2")
    ap.add_argument("--page-numbers", action="store_true")
    ap.add_argument("--no-first-page-number", action="store_true")
    ap.add_argument("--code-font", default="Courier New")
    ap.add_argument("--code-size", type=float, default=10)
    ap.add_argument("--no-nbsp-percent", action="store_true")
    a = ap.parse_args()
    a.parts = expand(a.parts)
    OPT["nbsp_percent"], OPT["code_font"] = not a.no_nbsp_percent, a.code_font
    missing = [x for x in a.parts if not os.path.isfile(x)]
    if missing:
        sys.exit("нет файлов: " + ", ".join(missing))
    if os.path.abspath(a.out) == os.path.abspath(a.template or ""):
        sys.exit("--out не должен совпадать с --template: шаблон не перезаписываем")
    if a.replace_between and (not a.template or a.keep_until or a.toc):
        sys.exit("--replace-between работает только с --template и без --keep-until и --toc")

    anchor = None
    if a.replace_between:
        doc = Document(a.template)
        body = doc.element.body
        anchor, region = find_region(body, *a.replace_between)
        for e in region:
            body.remove(e)
        drop_orphan_bookmarks(body)
    elif a.template:
        doc = Document(a.template)
        body = doc.element.body
        els = [e for e in body.iterchildren() if e.tag != qn("w:sectPr")]
        cut = 0
        if a.keep_until:
            texts = ["".join(x.text or "" for x in e.iter(qn("w:t"))).strip() for e in els]
            cut = next((i for i, t in enumerate(texts) if t.startswith(a.keep_until)), None)
            if cut is None:
                sys.exit(f"в шаблоне нет абзаца, начинающегося с «{a.keep_until}»")
        for e in els[cut:]:
            body.remove(e)
    else:
        doc = Document()
        s = doc.sections[0]
        s.page_height, s.page_width = Cm(29.7), Cm(21.0)
        s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = (Cm(float(x)) for x in a.margins.split(","))
        st = doc.styles["Normal"]
        st.font.name, st.font.size = a.font, Pt(a.size)
        st.paragraph_format.space_after, st.paragraph_format.line_spacing = Pt(0), a.line
    if a.toc:
        add_toc(doc, a)

    first_h1, counts = (not a.template or not a.keep_until) and not a.replace_between, {}
    old = [e for e in doc.element.body.iterchildren() if e.tag != qn("w:sectPr")]
    last_old = old[-1] if old else None               # всё новое python-docx добавляет после него
    for path in a.parts:
        base = os.path.dirname(os.path.abspath(path))
        prev = None
        for bkind, b in md_blocks(open(path, encoding="utf-8").read()):
            s = b.strip()
            kind = "p"
            if bkind == "code":
                listing(doc, b, a); kind = "listing"
            elif s.startswith("### "):
                heading(doc, 3, s[4:].strip(), a, first_h1); kind = "h3"
            elif s.startswith("## "):
                heading(doc, 2, s[3:].strip(), a, first_h1); kind = "h2"
            elif s.startswith("# "):
                heading(doc, 1, s[2:].strip(), a, first_h1); first_h1 = False; kind = "h1"
            elif s.startswith("|"):
                rows = [[c.strip() for c in ln.strip().strip("|").split("|")] for ln in s.split("\n")]
                rows = [r for r in rows if not all(re.fullmatch(r":?-+:?", c) for c in r)]
                table(doc, rows, a); kind = "table"
            elif s.startswith("!["):
                m = re.match(r"!\[(.*?)\]\((.*?)\)", s)
                p = doc.add_paragraph()
                fmt(p, 0, 1.0, WD_ALIGN_PARAGRAPH.CENTER, first=False)
                p.paragraph_format.keep_with_next = True
                p.add_run().add_picture(os.path.join(base, m.group(2)), width=Cm(16))
                c = doc.add_paragraph()
                fmt(c, 0, a.line, WD_ALIGN_PARAGRAPH.CENTER, first=False)
                add_inline(c, m.group(1), a.font, a.size); kind = "figure"
            elif "\n" not in s and FORMULA.match(s):
                m = FORMULA.match(s)
                formula(doc, m.group(1), m.group(2), a); kind = "formula"
            elif CAPTION.match(s):
                p = doc.add_paragraph()
                center = s.startswith("Рисунок")
                fmt(p, 0, a.line, WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT, first=False)
                p.paragraph_format.keep_with_next = not center
                add_inline(p, " ".join(s.split()), a.font, a.size); kind = "caption"
            elif s.startswith("{c}"):
                p = doc.add_paragraph()
                fmt(p, 0, a.line, WD_ALIGN_PARAGRAPH.CENTER, first=False)
                add_inline(p, " ".join(s[3:].split()), a.font, a.size); kind = "center"
            elif all(ln.lstrip().startswith("- ") for ln in s.split("\n")):
                for ln in s.split("\n"):
                    p = doc.add_paragraph()
                    fmt(p, a.indent, a.line)
                    add_inline(p, "– " + ln.lstrip()[2:].strip(), a.font, a.size)
                kind = "list"
            elif re.match(r"\d+\.\s", s) and all(re.match(r"\d+\.\s", ln) for ln in s.split("\n")):
                for ln in s.split("\n"):                      # нумерованные записи (например, список литературы)
                    p = doc.add_paragraph()
                    fmt(p, a.indent, a.line, WD_ALIGN_PARAGRAPH.LEFT)
                    add_inline(p, ln.strip(), a.font, a.size)
                kind = "numbered"
            else:
                p = doc.add_paragraph()
                where = prev == "formula" and re.match(r"где\b", s, re.I)   # «где …» после формулы — без отступа
                fmt(p, a.indent, a.line, first=not where)
                add_inline(p, " ".join(s.split()), a.font, a.size)
            counts[kind] = counts.get(kind, 0) + 1
            prev = kind
    if anchor is not None:                            # перенести собранное на место удалённой области
        new = [e for e in last_old.itersiblings() if e.tag != qn("w:sectPr")]
        for e in new:
            anchor.addprevious(e)
        print(f"область «{a.replace_between[0]}» … «{a.replace_between[1]}» заменена: {len(new)} новых элементов")
    if a.page_numbers or a.no_first_page_number:
        page_numbers(doc, a)
    doc.save(a.out)
    print(f"записано: {a.out}; блоков: {counts}. Дальше: открыть в Word, обновить оглавление (F9), "
          f"сохранить; посмотреть PDF глазами (word_tools.ps1 -Pdf …).")


if __name__ == "__main__":
    main()
