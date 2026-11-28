"""Общий модуль: прочитать .md / .txt / .docx как список абзацев (курсив в docx помечается *…*).

- В md блок кода между строками «```» — один абзац (пустые строки внутри его не рвут);
  с skip_code=True такие блоки пропускаются (для проверки стиля).
- В docx формулы редактора Word показываются как «⟦формула: …⟧», ссылка на сноску — «[^N]»,
  текст сносок и концевых сносок — отдельными абзацами «[сноска N] …» в конце.
- expand(): раскрыть маски «*.md» самим скриптом (PowerShell и cmd их не раскрывают)."""
import glob
import os
import re

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
FENCE = re.compile(r"^\s*```")


def expand(args):
    """Маски в аргументах → отсортированные файлы. Аргумент без совпадений остаётся как есть (ошибку покажет скрипт)."""
    out = []
    for x in args:
        if any(ch in x for ch in "*?"):
            hits = sorted(glob.glob(x))
            out.extend(hits or [x])
        else:
            out.append(x)
    return out


def md_blocks(raw):
    """Блоки md по порядку: ("code", текст блока с переносами строк, без строк ```) или ("text", абзац)."""
    out, buf, code, in_code = [], [], [], False
    for line in raw.splitlines():
        if FENCE.match(line):
            if in_code:
                out.append(("code", "\n".join(code)))
                code, in_code = [], False
            else:
                if buf:
                    out.append(("text", "\n".join(buf)))
                    buf = []
                in_code = True
            continue
        if in_code:
            code.append(line)
        elif line.strip():
            buf.append(line)
        elif buf:
            out.append(("text", "\n".join(buf)))
            buf = []
    if in_code:                                   # незакрытый блок — считаем кодом до конца файла
        out.append(("code", "\n".join(code)))
    if buf:
        out.append(("text", "\n".join(buf)))
    return out


def _italic(r):
    rpr = r.find(W + "rPr")
    i = rpr.find(W + "i") if rpr is not None else None
    return i is not None and i.get(W + "val") not in ("0", "false")


def para_text(p, italic=True, notes=None, keep_nbsp=False):
    """Текст абзаца w:p: прогоны (курсив → *…*), формулы → ⟦формула: …⟧, ссылки на сноски → [^N]."""
    buf = []
    for el in p.iter(W + "r", M + "oMath"):
        if any(a.tag == M + "oMath" for a in el.iterancestors()):
            continue
        if el.tag == M + "oMath":
            mark = {M + "den": "/", M + "sup": "^", M + "sub": "_"}      # дробь, степень, индекс
            parts = [mark.get(x.tag, x.text or "") for x in el.iter(M + "t", M + "den", M + "sup", M + "sub")]
            buf.append("⟦формула: " + "".join(parts).strip() + "⟧")
            continue
        for ref in el.iter(W + "footnoteReference", W + "endnoteReference"):
            kind = "fn" if ref.tag == W + "footnoteReference" else "en"
            n = (notes or {}).get((kind, ref.get(W + "id")), ref.get(W + "id"))
            buf.append(f"[^{n}]" if kind == "fn" else f"[^к{n}]")
        t = "".join(x.text or "" for x in el.iter(W + "t"))
        if not t:
            continue
        buf.append(f"*{t}*" if italic and _italic(el) and t.strip() else t)
    text = re.sub(r"\*\s*\*", "", "".join(buf)) if italic else "".join(buf)   # склеить соседние курсивные прогоны
    return text if keep_nbsp else text.replace("\u00a0", " ")


def _note_parts(doc):
    """XML частей сносок и концевых сносок, если они есть."""
    from lxml import etree
    out = {}
    for rel in doc.part.rels.values():
        for kind, suffix in (("fn", "/footnotes"), ("en", "/endnotes")):
            if rel.reltype.endswith(suffix) and not rel.is_external:
                out[kind] = etree.fromstring(rel.target_part.blob)
    return out


def note_numbers(body):
    """{(вид, id): номер} — номер сноски по порядку первой ссылки в тексте (вид: fn — сноска, en — концевая)."""
    notes, order = {}, {"fn": 0, "en": 0}
    for ref in body.iter(W + "footnoteReference", W + "endnoteReference"):
        kind = "fn" if ref.tag == W + "footnoteReference" else "en"
        key = (kind, ref.get(W + "id"))
        if key not in notes:
            order[kind] += 1
            notes[key] = order[kind]
    return notes


def note_texts(doc, notes, italic=True, keep_nbsp=False):
    """Тексты сносок по порядку: «[сноска N] …», затем «[концевая сноска N] …»."""
    if not notes:
        return []
    parts, tail = _note_parts(doc), []
    for kind, tag, label in (("fn", "footnote", "сноска"), ("en", "endnote", "концевая сноска")):
        root = parts.get(kind)
        if root is None:
            continue
        for note in root.iter(W + tag):
            n = notes.get((kind, note.get(W + "id")))
            if n is None:                           # разделители и неиспользуемые
                continue
            txt = " ".join(para_text(p, italic, notes, keep_nbsp) for p in note.iter(W + "p")).strip()
            tail.append((kind != "fn", n, f"[{label} {n}] {txt}"))
    return [t for _, _, t in sorted(tail)]


def docx_units(path, italic=True, footnotes=True, keep_nbsp=False):
    """Абзацы тела docx (включая ячейки таблиц) по порядку, затем сноски «[сноска N] …»."""
    from docx import Document
    doc = Document(path)
    body = doc.element.body
    notes = note_numbers(body)
    out = [para_text(p, italic, notes, keep_nbsp) for p in body.iter(W + "p")]
    return out + (note_texts(doc, notes, italic, keep_nbsp) if footnotes else [])


def paragraphs(path, skip_code=False):
    """Абзацы файла. Для .docx — абзацы тела и ячеек таблиц по порядку, затем сноски; курсивные прогоны → *…*."""
    if path.lower().endswith(".docx"):
        return [p for p in docx_units(path) if p.strip()]
    raw = open(path, encoding="utf-8", errors="replace").read()
    out = []
    for kind, b in md_blocks(raw):
        if kind == "code" and skip_code:
            continue
        out.append(" ".join(b.split()))
    return [p for p in out if p.strip()]


def text(path, skip_code=False):
    return "\n\n".join(paragraphs(path, skip_code))


def name(path):
    return os.path.basename(path)
