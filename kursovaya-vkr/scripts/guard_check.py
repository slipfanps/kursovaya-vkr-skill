"""Сверка «было → стало» после стилевой правки (Humanizer, вычитка, перефразирование).

Зачем: стилевая правка не должна менять смысловую «арматуру» текста. Скрипт сравнивает две версии
(.md / .txt / .docx) и показывает, где изменились:
  числа и проценты, ссылки [..], цитаты в «», „“ и "", курсив (*…* в md, курсивные прогоны в docx),
  отсылки (см. …), слова латиницей (иноязычные примеры, термины, названия), заданные термины,
  а также где ПОЯВИЛИСЬ «мы»-формы.
Сравнение идёт по всему тексту и по парам изменённых абзацев (чтобы было видно, где именно).
В docx сверяются и формулы редактора Word («⟦формула: …⟧»), и тексты сносок; в md блоки кода «```…```»
сравниваются как текст: стилевая правка их менять не должна (как и формулы, обозначения, единицы,
номера статей и пунктов, реквизиты дел и архивные шифры).

Использование:
    py -I guard_check.py <было> <стало> [--terms термины.txt] [--allow-we]
термины.txt — по одному термину в строке (например: «метафорическая модель», «сфера-источник»):
скрипт проверит, что число употреблений каждого термина не изменилось.
Код возврата 0 — расхождений нет, 1 — есть (каждое нужно объяснить или исправить)."""
import difflib
import os
import re
import sys
from collections import Counter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import paragraphs  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

WE = re.compile(r"(?<![А-Яа-яЁё])(мы|нас|нам|нами|наш(?!л|ёл|ел)\w*|рассмотрим|проанализируем|отметим|заметим|увидим|убедимся)(?![А-Яа-яЁё])", re.I)


def inventory(t, terms):
    inv = {
        "числа": Counter(re.findall(r"\d+(?:[.,]\d+)?\s?%?", t)),
        "ссылки [..]": Counter(re.findall(r"\[[^\[\]]{1,120}\]", t)),
        "цитаты «»": Counter(re.findall(r"«[^«»]{1,600}»", t)),
        "цитаты „“": Counter(re.findall(r"„[^„“]{1,600}[“”]", t)),
        'цитаты ""': Counter(re.findall(r'"[^"]{1,600}"', t)),
        "курсив": Counter(x.strip() for x in re.findall(r"\*+([^*\n]{1,400})\*+", t)),
        "отсылки (см. …)": Counter(re.findall(r"\(см\.[^)]{0,80}\)", t)),
        "слова латиницей": Counter(re.findall(r"[A-Za-zÄÖÜäöüßÀ-ÿ][A-Za-zÄÖÜäöüßÀ-ÿ'’\-]*", t)),
    }
    if terms:
        low = t.lower()
        inv["термины"] = Counter({term: low.count(term.lower()) for term in terms})
    return inv


def diff_counters(a, b):
    out = []
    for k in sorted(set(a) | set(b)):
        if a[k] != b[k]:
            out.append(f"«{k}»: было {a[k]}, стало {b[k]}")
    return out


def main(argv):
    if len(argv) < 3:
        sys.exit(__doc__)
    old_p, new_p = paragraphs(argv[1]), paragraphs(argv[2])
    terms = []
    if "--terms" in argv:
        terms = [x.strip() for x in open(argv[argv.index("--terms") + 1], encoding="utf-8") if x.strip()]
    allow_we = "--allow-we" in argv
    A, B = inventory("\n".join(old_p), terms), inventory("\n".join(new_p), terms)
    problems = 0
    print("=== Весь текст ===")
    for cat in A:
        d = diff_counters(A[cat], B[cat])
        if d:
            problems += len(d)
            print(f"\n[{cat}] расхождений: {len(d)}")
            for line in d[:40]:
                print("   ", line)
    we_old, we_new = len(WE.findall("\n".join(old_p))), len(WE.findall("\n".join(new_p)))
    if we_new > we_old and not allow_we:
        problems += 1
        print(f"\n[«мы»-формы] было {we_old}, стало {we_new} — новая правка вернула «мы»")
    print("\n=== Изменённые абзацы ===")
    sm = difflib.SequenceMatcher(a=old_p, b=new_p, autojunk=False)
    nchg = 0
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        a_txt, b_txt = "\n".join(old_p[i1:i2]), "\n".join(new_p[j1:j2])
        nchg += 1
        ia, ib = inventory(a_txt, terms), inventory(b_txt, terms)
        bad = {c: diff_counters(ia[c], ib[c]) for c in ia if diff_counters(ia[c], ib[c])}
        mark = "!!" if bad else "ok"
        print(f"\n[{mark}] абзацы {i1 + 1}-{i2} → {j1 + 1}-{j2}")
        print("   было: ", a_txt[:400].replace("\n", " ¶ "))
        print("   стало:", b_txt[:400].replace("\n", " ¶ "))
        for c, d in bad.items():
            print(f"   {c}: " + "; ".join(d[:6]))
    print(f"\nизменённых фрагментов: {nchg}; расхождений в «арматуре»: {problems}")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
