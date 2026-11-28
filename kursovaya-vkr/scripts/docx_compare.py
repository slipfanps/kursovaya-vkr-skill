"""Сравнение двух версий .docx по тексту абзацев и ячеек таблиц: что изменено, добавлено, удалено.

Зачем: после любой правки доказать себе и пользователю, что изменились ТОЛЬКО согласованные места
(«изменено 32 абзаца, все из списка; остальной текст прежний»), и показать «было → стало».

Использование:
    py -I docx_compare.py <старый.docx> <новый.docx> [--full] [--ignore-nbsp]
--full: печатать абзацы целиком (по умолчанию первые 300 знаков).
--ignore-nbsp: считать неразрывный пробел обычным (если менялись только пробелы).
Итог: числа абзацев, изменённые пары «было/стало» с номерами абзацев."""
import difflib
import sys

from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def units(path, nbsp):
    """Все абзацы документа по порядку, включая абзацы в ячейках таблиц."""
    doc = Document(path)
    out = []
    for p in doc.element.body.iter(W + "p"):
        t = "".join(x.text or "" for x in p.iter(W + "t"))
        if nbsp:
            t = t.replace(" ", " ")
        out.append(t)
    return out


def main(argv):
    if len(argv) < 3:
        sys.exit(__doc__)
    full, nbsp = "--full" in argv, "--ignore-nbsp" in argv
    a, b = units(argv[1], nbsp), units(argv[2], nbsp)
    cut = (lambda s: s) if full else (lambda s: s[:300] + ("…" if len(s) > 300 else ""))
    sm = difflib.SequenceMatcher(a=a, b=b, autojunk=False)
    changed = added = removed = 0
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        if op == "replace":
            for k in range(max(i2 - i1, j2 - j1)):
                old = a[i1 + k] if i1 + k < i2 else None
                new = b[j1 + k] if j1 + k < j2 else None
                if old is not None and new is not None:
                    changed += 1
                    print(f"\n~ абзац {i1 + k + 1} → {j1 + k + 1}\n  было:  {cut(old)}\n  стало: {cut(new)}")
                elif old is not None:
                    removed += 1
                    print(f"\n- удалён абзац {i1 + k + 1}: {cut(old)}")
                else:
                    added += 1
                    print(f"\n+ добавлен абзац {j1 + k + 1}: {cut(new)}")
        elif op == "delete":
            for k in range(i1, i2):
                removed += 1
                print(f"\n- удалён абзац {k + 1}: {cut(a[k])}")
        elif op == "insert":
            for k in range(j1, j2):
                added += 1
                print(f"\n+ добавлен абзац {k + 1}: {cut(b[k])}")
    print(f"\nабзацев: было {len(a)}, стало {len(b)}; изменено {changed}, добавлено {added}, удалено {removed}")


if __name__ == "__main__":
    main(sys.argv)
