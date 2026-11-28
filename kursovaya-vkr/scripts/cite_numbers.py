"""Список литературы и ссылки: метки «[Автор год, с. N]» → номера «[N, с. N]», проверка полноты.

Зачем: пока текст пишется и правится, удобно ставить в нём метки с фамилией и годом — их видно
и их не надо перенумеровывать при каждой вставке. Номера ставятся скриптом в самом конце, по
отсортированному списку. Заодно скрипт ловит: метки без записи в списке, записи, на которые нет
ни одной ссылки (их надо либо связать с текстом, либо убрать), «Там же», номера вне списка.

Использование:
    py -I cite_numbers.py --bib список.md --check  глава1.md глава2.md …     # только проверка
    py -I cite_numbers.py --bib список.md --apply  глава1.md глава2.md …     # записать *.numbered.md рядом
    py -I cite_numbers.py --bib список.md --sorted                         # напечатать отсортированный список
Ключи:
    --keys ключи.json   — если автоматическое сопоставление неоднозначно: {"Иванов, Петров 2004": "Иванов, И. И.", …}
                          (метка → однозначное начало записи в списке)
    --no-sort           — не сортировать список (порядок как в файле; например, по порядку упоминания)
Формат списка: одна запись на строку (или абзац), номера «1.» в начале допускаются и отбрасываются.
Сортировка по умолчанию — сначала кириллица, затем латиница, по алфавиту (так принято в большинстве
вузовских методичек; проверить по методичке своей кафедры).
Формат метки: [Фамилия год], [Фамилия год, с. 15], [Фамилия, Фамилия год, с. 15–16], несколько через «;».
Уже готовые числовые ссылки [12, с. 5] проверяются на выход за пределы списка."""
import json
import os
import re
import sys
import unicodedata

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
LABEL = re.compile(r"\[([^\[\]]*?[А-ЯЁA-Z][^\[\]]*?\d{4}[^\[\]]*?)\]")
NUMREF = re.compile(r"\[(\d+)(?:,[^\]]*)?((?:;\s*\d+[^;\]]*)*)\]")


def load_bib(path):
    raw = open(path, encoding="utf-8").read()
    lines = [l.strip() for l in re.split(r"\n\s*\n|\n", raw) if l.strip() and not l.strip().startswith("#")]
    return [re.sub(r"^\d+\.\s*", "", l) for l in lines]


def sort_key(t):
    plain = unicodedata.normalize("NFKD", t.replace("ё", "е").replace("Ё", "Е"))
    plain = "".join(ch for ch in plain if not unicodedata.combining(ch)).lower()
    return (0 if re.match(r"[а-я]", plain) else 1, plain)


def resolver(entries, keys):
    def find(label):
        m = re.match(r"(.+?)\s(\d{4}[а-яa-z]?)$", label.strip())
        if not m:
            return None, "не похоже на «Фамилия год»"
        who, year = m.group(1), m.group(2)
        if label in keys:
            hits = [i for i, e in enumerate(entries, 1) if e.startswith(keys[label])]
        else:
            first = re.split(r"[,\s]", who.strip())[0]
            hits = [i for i, e in enumerate(entries, 1) if e.startswith(first) and year[:4] in e]
        if len(hits) == 1:
            return hits[0], None
        return None, f"найдено записей: {len(hits)} (уточните в --keys)"
    return find


def main(argv):
    arg = lambda n: argv[argv.index(n) + 1] if n in argv else None
    bib = arg("--bib")
    if not bib:
        sys.exit(__doc__)
    keys = json.load(open(arg("--keys"), encoding="utf-8")) if arg("--keys") else {}
    entries = load_bib(bib)
    if "--no-sort" not in argv:
        entries = sorted(entries, key=sort_key)
    if "--sorted" in argv:
        for i, e in enumerate(entries, 1):
            print(f"{i}. {e}")
        return 0
    flags = {"--bib", "--keys", "--check", "--apply", "--no-sort", "--sorted"}
    files = [x for k, x in enumerate(argv[1:], 1) if x not in flags and argv[k - 1] not in ("--bib", "--keys")]
    find = resolver(entries, keys)
    used, errors, tamzhe = set(), [], 0
    for f in files:
        t = open(f, encoding="utf-8").read()
        tamzhe += len(re.findall(r"\[\s*Там же", t))

        def repl(m):
            parts, nums = [], []
            for part in m.group(1).split(";"):
                part = part.strip().replace(" ", " ")
                mm = re.match(r"(.+? \d{4}[а-яa-z]?)(?:,\s*(.+))?$", part)
                if not mm:
                    errors.append(f"{os.path.basename(f)}: непонятная метка [{part}]")
                    return m.group(0)
                n, err = find(mm.group(1))
                if err:
                    errors.append(f"{os.path.basename(f)}: [{part}] — {err}")
                    return m.group(0)
                used.add(n)
                nums.append(n)
                parts.append((n, mm.group(2)))
            if len(parts) == 1:
                n, page = parts[0]
                return f"[{n}, {page}]" if page else f"[{n}]"
            return "[" + "; ".join(f"{n}, {p}" if p else str(n) for n, p in sorted(parts)) + "]"
        new = LABEL.sub(repl, t)
        for m in NUMREF.finditer(t):
            for n in [m.group(1)] + re.findall(r";\s*(\d+)", m.group(2) or ""):
                n = int(n)
                if not 1 <= n <= len(entries):
                    errors.append(f"{os.path.basename(f)}: ссылка [{n}] вне списка (записей {len(entries)})")
                used.add(n)
        if "--apply" in argv:
            out = re.sub(r"\.md$", "", f) + ".numbered.md"
            open(out, "w", encoding="utf-8").write(new)
            print("записано:", out)
    unused = [f"{i}. {e[:70]}" for i, e in enumerate(entries, 1) if i not in used]
    print(f"\nзаписей в списке: {len(entries)}; процитировано: {len(used)}; «Там же»: {tamzhe}")
    print("не процитированы (связать с текстом или убрать из списка):", *(unused or ["—"]), sep="\n   ")
    print("ошибки:", *(errors or ["—"]), sep="\n   ")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
