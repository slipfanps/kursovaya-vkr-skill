"""Общий модуль: прочитать .md / .txt / .docx как список абзацев (курсив в docx помечается *…*)."""
import os
import re


def paragraphs(path):
    """Абзацы файла. Для .docx — абзацы тела и ячеек таблиц по порядку; курсивные прогоны → *…*."""
    if path.lower().endswith(".docx"):
        from docx import Document
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        doc = Document(path)
        out = []
        for p in doc.element.body.iter(W + "p"):
            buf = []
            for r in p.iter(W + "r"):
                t = "".join(x.text or "" for x in r.iter(W + "t"))
                if not t:
                    continue
                rpr = r.find(W + "rPr")
                it = rpr is not None and rpr.find(W + "i") is not None and rpr.find(W + "i").get(W + "val") not in ("0", "false")
                buf.append(f"*{t}*" if it and t.strip() else t)
            text = re.sub(r"\*\s*\*", "", "".join(buf))       # склеить соседние курсивные прогоны
            out.append(text.replace(" ", " "))
        return [p for p in out if p.strip()]
    raw = open(path, encoding="utf-8", errors="replace").read()
    return [" ".join(b.split()) for b in re.split(r"\n\s*\n", raw) if b.strip()]


def text(path):
    return "\n\n".join(paragraphs(path))


def name(path):
    return os.path.basename(path)
