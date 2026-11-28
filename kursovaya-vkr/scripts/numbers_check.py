"""Реестр чисел: каждое число текста должно быть в review/ЧИСЛА.csv — откуда взято и как посчитано.

Зачем: цифры в работе (показатели, доли, баллы, результаты тестов, суммы, число примеров) не набираются
руками и не «подбираются». Каждое число один раз вносится в реестр с источником (файл, лист, ячейка,
страница, строка формы) и способом расчёта, а скрипт показывает числа текста, которых в реестре нет.
Подходит для глав, введения, заключения, доклада и текста слайдов (.md, .txt, .docx).

Использование:
    py -I numbers_check.py <глава.md> [ещё файлы или маска «review/ГЛАВА_*.md»] --registry review/ЧИСЛА.csv
                           [--keep-years] [--keep-dates] [--min-int N] [--stale] [--context 40]
Реестр — CSV с разделителем «;» (UTF-8, можно с BOM; шаблон — assets/CHISLA.csv), первая строка — шапка;
числа берутся из столбца «число» (если такого нет — из первого). В ячейке можно писать как в тексте:
«1 250», «14,4 %», «0.25». Числа сравниваются после нормализации: «1 250» = «1250», «12,5» = «12.5» = «12,50»,
«−3» = «-3»; знак процента и единицы не важны.

Не считаются (это не данные):
  - числа внутри квадратных скобок: ссылки [12, с. 5], метки [Иванов 2010, с. 15], сноски [^3];
  - номера заголовков («## 2.1. …», «2.1 Анализ …»), пунктов списка в начале строки («1.», «2)»),
    номер строки в первой ячейке таблицы («| 1 | …»), номера страниц в строках оглавления;
  - номера в подписях «Таблица 2 – …», «Рисунок А.1 – …», «Листинг 3 – …» и в отсылках («в таблице 2»,
    «на рисунке 3», «по формуле (4)», «раздел 2.1», «глава 2», «ст. 15», «ч. 2», «п. 3», «с. 15», «л. 4», «№ 5»,
    «ГОСТ Р 7.0.100»); многоуровневые номера и версии «2.1.3», «7.0.100» целиком;
  - номер формулы в строке-формуле «$$ … $$ (3)» (числа внутри самой формулы считаются: это данные расчёта;
    постоянную вроде «× 100 %» один раз внести в реестр как «константа формулы»); формулы из docx «⟦формула: …⟧»;
  - нижние и верхние индексы H~2~O, м^3^; обозначения через дефис «COVID-19», «Ту-154»;
  - блоки кода «```…```», `код`, адреса http…, ссылки на рисунки ![…](…), комментарии <!-- … -->;
    в docx код узнаётся по моноширинному шрифту (Courier, Consolas …); абзацы docx берутся с ячейками
    таблиц и сносками;
  - годы 1800–2100 и десятилетия «90-х» (с --keep-years проверяются); даты «05.03.2024» и «5 марта»
    (с --keep-dates проверяются; дата «05.03.2024» ищется в реестре целиком, «5.3.2024» = «05.03.2024»);
  - целые числа меньше N, если задан --min-int N (например, --min-int 11 — не проверять 0–10).
Скрипт только находит. Верно ли число по существу (то ли это число, верен ли источник), решает человек:
реестр сверяется с исходными файлами вторым пересчётом (references/15-material-po-tipam.md).
--stale: показать числа реестра, которых нет ни в одном из файлов (устарели после правки?).
Код выхода 1, если есть числа без реестра."""
import argparse
import csv
import os
import re
import sys
from copy import deepcopy

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import FENCE, W, expand, note_numbers, note_texts, para_text  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

SP = " " + chr(0xA0) + chr(0x202F) + chr(0x2009)        # пробел, неразрывный, узкий неразрывный, тонкий
NUM = re.compile(r"(?<![\w.,])(?<![^\W\d_][-‐–])"
                 r"([-−–]?\d{1,3}(?:[" + SP + r"]\d{3})+(?:[.,]\d+)?|[-−–]?\d+(?:[.,]\d+)?)"
                 r"(?![\w])(?![.,]\d)")
DATE = re.compile(r"(?<![\w.])(?:0?[1-9]|[12]\d|3[01])\.(?:0?[1-9]|1[0-2])\.(?:\d{4}|\d{2})(?!\w)(?!\.\d)")
MONTH = re.compile(r"\s+(?:январ|феврал|март|апрел|ма[йя]|июн|июл|август|сентябр|октябр|ноябр|декабр)", re.I)
DECADE = re.compile(r"[-–](?:х|е|ых|ые|ми)(?!\w)")
REF_WORD = re.compile(
    r"(?<!\w)(?:(?i:раздел\w*|подраздел\w*|глав[аеуыой]\w*|пункт\w*|подпункт\w*|параграф\w*|приложени\w*|"
    r"таблиц\w*|рисун\w*|листинг\w*|формул\w*|уравнени\w*|выражени\w*|этап\w*|шаг\w*|задач[аеиуй]\w*|"
    r"гипотез\w*|положени[еяю]\w*|верси[яию]\w*|"
    r"п\.|пп\.|подп\.|ст\.|ч\.|абз\.|гл\.|разд\.|с\.|S\.|p\.|pp\.|рис\.|табл\.|л\.|лл\.|д\.|ф\.|оп\.|т\.|вып\.)"
    r"|№|§|ГОСТ\w*|ISO|IEC|DIN|СНиП|СП|ТУ|ФЗ)"
    r"(?:\s*\(?\s*(?:\d+|[А-ЯЁA-Z])(?:\.\d+)*\s*\)?\s*(?:[–,-]|и|или)?)*\s*\(?\s*$")
CAPTION = re.compile(r"^\s*(Таблица|Рисунок|Листинг)\s+([А-ЯЁA-Z]\.)?\d+(?:\.\d+)*")


def norm_date(m):
    d, mo, y = m.group(0).split(".")
    return f"{int(d):02d}.{int(mo):02d}.{y}"


def norm(s):
    """Число из текста → строка для сравнения: без пробелов, с точкой, без лишних нулей."""
    s = re.sub("[" + SP + "]", "", s).replace("−", "-").replace("–", "-").replace(",", ".")
    neg = s.startswith("-")
    s = s.lstrip("-+")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    s = s.lstrip("0") or "0"
    if s.startswith("."):
        s = "0" + s
    return ("-" if neg and s != "0" else "") + s


def clean(line):
    """Убрать из строки то, что не является данными (см. справку)."""
    line = re.sub(r"`[^`]*`", " ", line)
    line = re.sub(r"<!--.*?-->", " ", line)
    line = re.sub(r"⟦[^⟧]*⟧", " ", line)
    line = re.sub(r"!\[[^\]]*\]\([^)]*\)", " ", line)
    line = re.sub(r"https?://\S+", " ", line)
    line = re.sub(r"\[[^\[\]]*\]", " ", line)
    line = re.sub(r"~[^~\s]+~|\^[^\^\s]+\^", " ", line)
    m = re.match(r"^\s*\$\$(.+?)\$\$\s*(\(\s*[\w.]+\s*\))?\s*$", line)
    if m:
        line = m.group(1)                                                # без номера формулы
    line = re.sub(r"\t\s*\d+\s*$", "", line)                             # номер страницы в оглавлении
    line = re.sub(r"\t\s*\(\s*[\w.]+\s*\)\s*$", "", line)               # номер формулы в docx (после табуляции)
    line = re.sub(r"^\s*#+\s*(?:(?:\d+|[А-ЯЁA-Z])(?:\.\d+)*\.?\s)?", "", line)   # номер заголовка md
    line = re.sub(r"^\s*\d+(?:\.\d+)*[.)]\s", "", line)                  # пункт списка «1.», «2)», «2.1.»
    line = re.sub(r"^\s*\d+(?:\.\d+)+\s+(?=[А-ЯЁA-Z])", "", line)        # заголовок docx «2.1 Анализ»
    line = re.sub(r"^\s*\|\s*\d+\.?\s*\|", "| |", line)                  # номер строки таблицы
    line = CAPTION.sub(r"\1", line)
    return line


def numbers(line, a):
    """[(число как в тексте, нормализованное, позиция)] — то, что надо искать в реестре."""
    out = []
    if a.keep_dates:
        out += [(m.group(0), norm_date(m), m.start()) for m in DATE.finditer(line)]
    line = DATE.sub(lambda m: " " * len(m.group(0)), line)
    for m in NUM.finditer(line):
        raw = m.group(1)
        if REF_WORD.search(line[:m.start()][-60:]):
            continue
        n = norm(raw)
        is_int = re.fullmatch(r"-?\d+", n) is not None
        grouped = re.search("[" + SP + "]", raw) is not None
        after = line[m.end():]
        if is_int and not grouped and not a.keep_years:
            if 1800 <= int(n) <= 2100 or (10 <= int(n) <= 90 and int(n) % 10 == 0 and DECADE.match(after)):
                continue
        if is_int and not a.keep_dates and 1 <= int(n) <= 31 and MONTH.match(after):
            continue
        if is_int and a.min_int and abs(int(n)) < a.min_int:
            continue
        out.append((raw, n, m.start()))
    return sorted(out, key=lambda x: x[2])


MONO = ("courier", "consolas", "lucida console", "menlo", "monaco", "mono", "source code", "fira code")


def _mono(r):
    """Прогон набран моноширинным шрифтом (код, листинг)."""
    rpr = r.find(W + "rPr")
    f = rpr.find(W + "rFonts") if rpr is not None else None
    return f is not None and any(m in " ".join(f.attrib.values()).lower() for m in MONO)


def docx_lines(path):
    """Абзацы docx (с ячейками таблиц) и сноски. Код моноширинным шрифтом, номер строки в первой ячейке,
    номер страницы в оглавлении и номер формулы после табуляции не берутся."""
    from docx import Document
    doc = Document(path)
    body = doc.element.body
    notes = note_numbers(body)
    out = []
    for p in body.iter(W + "p"):
        q = deepcopy(p)
        for r in list(q.iter(W + "r")):
            if _mono(r):
                r.getparent().remove(r)
        t = para_text(q, False, notes)
        if not t.strip():
            continue
        if any(r.find(W + "tab") is not None for r in q.iter(W + "r")):
            t = re.sub(r"\s*(\(\s*[\w.]+\s*\)|\d+)\s*$", "", t)          # оглавление «…\t15», формула «…\t(3)»
        tc = p.getparent()
        if tc.tag == W + "tc" and tc.getparent().find(W + "tc") is tc and re.fullmatch(r"\s*\d+\.?\s*", t):
            continue                                                       # номер строки таблицы
        out.append((f"абз. {len(out) + 1}", t))
    return out + [("сноски", t) for t in note_texts(doc, notes, False)]


def units(path):
    """[(место, строка)] — строки md и txt вне блоков кода или абзацы docx (с ячейками таблиц и сносками)."""
    if path.lower().endswith(".docx"):
        return docx_lines(path)
    out, in_code = [], False
    for i, line in enumerate(open(path, encoding="utf-8-sig", errors="replace").read().splitlines(), 1):
        if FENCE.match(line):
            in_code = not in_code
            continue
        if in_code or (re.fullmatch(r"\s*\|?[\s:|-]+\|?\s*", line) and "-" in line):
            continue                                   # код и строка-разделитель таблицы
        out.append((f"стр. {i}", line))
    return out


def load_registry(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh, delimiter=";"))
    if not rows:
        return set(), 0
    head = [h.strip().lower() for h in rows[0]]
    col = head.index("число") if "число" in head else 0
    reg, n = set(), 0
    for r in rows[1:]:
        if len(r) > col and r[col].strip():
            n += 1
            for m in NUM.finditer(DATE.sub(" ", r[col])):
                reg.add(norm(m.group(1)))
            reg.update(norm_date(m) for m in DATE.finditer(r[col]))
    return reg, n


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+")
    ap.add_argument("--registry", required=True)
    ap.add_argument("--keep-years", action="store_true")
    ap.add_argument("--keep-dates", action="store_true")
    ap.add_argument("--min-int", type=int, default=0)
    ap.add_argument("--stale", action="store_true")
    ap.add_argument("--context", type=int, default=40)
    a = ap.parse_args()
    if not os.path.isfile(a.registry):
        sys.exit(f"нет реестра {a.registry} (шаблон — assets/CHISLA.csv, в проекте — review/ЧИСЛА.csv)")
    reg, nrows = load_registry(a.registry)
    files = expand(a.files)
    missing = [f for f in files if not os.path.isfile(f)]
    if missing:
        sys.exit("нет файлов: " + ", ".join(missing))
    seen, total, absent = set(), 0, []
    for f in files:
        for where, line in units(f):
            text = clean(line)
            for raw, n, pos in numbers(text, a):
                total += 1
                seen.add(n)
                if n not in reg:
                    ctx = text[max(0, pos - a.context):pos + len(raw) + a.context]
                    absent.append(f"{os.path.basename(f)}, {where}: «{raw}» — …{' '.join(ctx.split())}…")
    print(f"реестр: {a.registry} (строк с числом: {nrows}, разных чисел: {len(reg)})")
    print(f"файлов: {len(files)}; чисел в тексте: {total}; разных: {len(seen)}; нет в реестре: {len(absent)}")
    if absent:
        print("\nнет в реестре (внести с источником и способом расчёта или исправить текст):")
        for x in absent:
            print("   ", x)
    if a.stale:
        stale = sorted(reg - seen, key=lambda x: (len(x), x))
        print(f"\nв реестре, но нет в тексте: {len(stale)}", *(stale or ["—"]), sep="\n    ")
    return 1 if absent else 0


if __name__ == "__main__":
    sys.exit(main())
