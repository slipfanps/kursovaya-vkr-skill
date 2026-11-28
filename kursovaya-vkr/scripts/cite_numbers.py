"""Список литературы и ссылки: метки «[Автор год, с. N]» → номера «[N, с. N]», проверка полноты.

Зачем: пока текст пишется и правится, удобно ставить в нём метки с фамилией и годом — их видно
и их не надо перенумеровывать при каждой вставке. Номера ставятся скриптом в самом конце, по
отсортированному списку. Заодно скрипт ловит: метки без записи в списке, записи, на которые нет
ни одной ссылки (их надо либо связать с текстом, либо убрать), «Там же», номера вне списка.

Использование:
    py -I cite_numbers.py --bib список.md --check  глава1.md глава2.md …     # только проверка
    py -I cite_numbers.py --bib список.md --apply  глава1.md глава2.md …     # записать *.numbered.md рядом
    py -I cite_numbers.py --bib список.md --sorted [--out список.numbered.md] [--title "…"]
                                                   # нумерованный список (в консоль или в файл UTF-8)
В docx идут только файлы после скрипта: главы *.numbered.md и список из --sorted --out. Тогда номер
в тексте совпадает с номером в списке. Исходный список в сборку не подавать.
Маски («review/ГЛАВА_*.md») скрипт раскрывает сам; файлы *.numbered.md на входе пропускаются.
Ключи:
    --keys ключи.json   — метка → однозначное начало записи в списке: {"Иванов, Петров 2004": "Иванов, И. И.", …}.
                          Метки из --keys распознаются и без года: законы, судебные акты, архивные дела,
                          сайты без даты: {"ГК РФ": "Российская Федерация. Законы. Гражданский кодекс",
                          "ГАРФ": "ГАРФ. Ф. 5446"} → в тексте [ГК РФ, ст. 15], [ГАРФ, л. 3].
    --no-sort           — не сортировать список (порядок как в файле: по порядку упоминания или по методичке)
    --title "…"         — заголовок списка для --out (по умолчанию «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ»;
                          --title "" — без заголовка)
Формат списка: одна запись на строку (или абзац), номера «1.» в начале допускаются и отбрасываются;
строки «# …» — комментарии; строки «## Раздел» — разделы списка (например, «Нормативные правовые акты»,
«Литература»): они сохраняются, сортировка идёт внутри раздела, нумерация сквозная.
Сортировка по умолчанию — сначала кириллица, затем латиница, по алфавиту (так принято в большинстве
вузовских методичек; проверить по методичке своей кафедры).
Формат метки: [Фамилия год], [Фамилия год, с. 15], [Фамилия, Фамилия год, с. 15–16], несколько через «;».
Уже готовые числовые ссылки [12, с. 5] проверяются на выход за пределы списка. Скобки, которые не похожи
на ссылку ([…], [нрзб.], [^3]), и всё внутри блоков кода и `кода` не трогаются."""
import json
import os
import re
import sys
import unicodedata

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import expand  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
BRACKET = re.compile(r"\[([^\[\]]+)\]")
YEAR_LABEL = re.compile(r"(.*?[А-ЯЁA-Z].*? \d{4}[а-яa-z]?)(?:,\s*(.+))?$")
CODE = re.compile(r"(^[ \t]*```.*?^[ \t]*```[^\n]*$|`[^`\n]+`)", re.M | re.S)
DEFAULT_TITLE = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"


def load_bib(path):
    """[(раздел или None, [записи])] в порядке файла."""
    raw = open(path, encoding="utf-8-sig").read()
    sections = [[None, []]]
    for l in (x.strip() for x in re.split(r"\n\s*\n|\n", raw)):
        if not l:
            continue
        if l.startswith("## "):
            sections.append([l[3:].strip(), []])
        elif l.startswith("#"):
            continue
        else:
            sections[-1][1].append(re.sub(r"^\d+\.\s*", "", l))
    return [(h, e) for h, e in sections if h is not None or e]


def sort_key(t):
    plain = unicodedata.normalize("NFKD", t.replace("ё", "е").replace("Ё", "Е"))
    plain = "".join(ch for ch in plain if not unicodedata.combining(ch)).lower()
    return (0 if re.match(r"[а-я]", plain) else 1, plain)


def resolver(entries, keys):
    def find(label):
        label = label.strip()
        if label in keys:
            hits = [i for i, e in enumerate(entries, 1) if e.startswith(keys[label])]
        else:
            m = re.match(r"(.+?)\s(\d{4}[а-яa-z]?)$", label)
            if not m:
                return None, "не похоже на «Фамилия год» и нет в --keys"
            who, year = m.group(1), m.group(2)
            first = re.split(r"[,\s]", who.strip())[0]
            hits = [i for i, e in enumerate(entries, 1) if e.startswith(first) and year[:4] in e]
        if len(hits) == 1:
            return hits[0], None
        return None, f"найдено записей: {len(hits)} (уточните в --keys)"
    return find


def split_label(part, keys):
    """(метка, место) или None, если это не метка. Метка — «Фамилия год» или ключ из --keys."""
    head, _, rest = part.partition(",")
    if head.strip() in keys:
        return head.strip(), rest.strip() or None
    if part.strip() in keys:
        return part.strip(), None
    m = YEAR_LABEL.match(part)
    return (m.group(1), m.group(2)) if m else None


def main(argv):
    arg = lambda n: argv[argv.index(n) + 1] if n in argv else None
    bib = arg("--bib")
    if not bib:
        sys.exit(__doc__)
    keys = json.load(open(arg("--keys"), encoding="utf-8-sig")) if arg("--keys") else {}
    sections = load_bib(bib)
    if "--no-sort" not in argv:
        sections = [(h, sorted(e, key=sort_key)) for h, e in sections]
    entries = [e for _, es in sections for e in es]
    if "--sorted" in argv:
        title = arg("--title") if "--title" in argv else DEFAULT_TITLE
        lines, n = ([f"# {title}", ""] if title else []), 0
        for h, es in sections:
            if h:
                lines += [f"## {h}", ""]
            for e in es:
                n += 1
                lines.append(f"{n}. {e}")
            lines.append("")
        text = "\n".join(lines).rstrip() + "\n"
        if arg("--out"):
            open(arg("--out"), "w", encoding="utf-8", newline="\n").write(text)
            print(f"записано: {arg('--out')} (записей: {n}, разделов: {sum(1 for h, _ in sections if h)})")
        else:
            print(text, end="")
        return 0
    flags = {"--bib", "--keys", "--check", "--apply", "--no-sort", "--sorted", "--out", "--title"}
    with_value = ("--bib", "--keys", "--out", "--title")
    files = [x for k, x in enumerate(argv[1:], 1) if x not in flags and argv[k - 1] not in with_value]
    files = expand(files)
    skipped = [f for f in files if f.endswith(".numbered.md")]
    files = [f for f in files if not f.endswith(".numbered.md")]
    if skipped:
        print("пропущены уже пронумерованные файлы:", ", ".join(os.path.basename(f) for f in skipped))
    find = resolver(entries, keys)
    used, errors, tamzhe = set(), [], 0
    for f in files:
        t = open(f, encoding="utf-8").read()
        name = os.path.basename(f)

        def repl(m):
            content = m.group(1).replace("\u00a0", " ")
            parts = [p.strip() for p in content.split(";")]
            if all(re.match(r"\d+(\s*,|\s*$)", p) for p in parts):         # уже числовая ссылка
                for p in parts:
                    n = int(re.match(r"\d+", p).group(0))
                    if not 1 <= n <= len(entries):
                        errors.append(f"{name}: ссылка [{n}] вне списка (записей {len(entries)})")
                    used.add(n)
                return m.group(0)
            labels = [split_label(p, keys) for p in parts]
            if not any(labels):
                if re.search(r"[А-ЯЁA-Z]", content) and re.search(r"\d{4}", content):
                    errors.append(f"{name}: похоже на метку, но формат непонятный [{content}]")
                return m.group(0)                                          # не ссылка: […], [нрзб.], [^3]
            out = []
            for p, lab in zip(parts, labels):
                if not lab:
                    errors.append(f"{name}: непонятная метка [{p}]")
                    return m.group(0)
                n, err = find(lab[0])
                if err:
                    errors.append(f"{name}: [{p}] — {err}")
                    return m.group(0)
                used.add(n)
                out.append((n, lab[1]))
            if len(out) == 1:
                n, page = out[0]
                return f"[{n}, {page}]" if page else f"[{n}]"
            return "[" + "; ".join(f"{n}, {p}" if p else str(n) for n, p in sorted(out)) + "]"

        pieces = CODE.split(t)                     # нечётные куски — код, его не трогаем
        new = []
        for i, piece in enumerate(pieces):
            if i % 2:
                new.append(piece)
                continue
            tamzhe += len(re.findall(r"\[\s*Там же", piece))
            new.append(BRACKET.sub(repl, piece))
        if "--apply" in argv:
            out = re.sub(r"\.md$", "", f) + ".numbered.md"
            open(out, "w", encoding="utf-8", newline="\n").write("".join(new))
            print("записано:", out)
    unused = [f"{i}. {e[:70]}" for i, e in enumerate(entries, 1) if i not in used]
    print(f"\nзаписей в списке: {len(entries)}; процитировано: {len(used)}; «Там же»: {tamzhe}")
    print("не процитированы (связать с текстом или убрать из списка):", *(unused or ["—"]), sep="\n   ")
    print("ошибки:", *(errors or ["—"]), sep="\n   ")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
