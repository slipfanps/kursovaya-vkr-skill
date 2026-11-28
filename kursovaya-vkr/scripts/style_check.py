"""Проверка текста работы на приметы «нейросетевого» и канцелярского стиля и на типичные замечания преподавателей.

Это подсказка для вычитки, а не детектор ИИ: каждое найденное место человек смотрит сам.
Использование:
    py -I style_check.py <файл.md|.txt|.docx> [ещё файлы или маска «review/ГЛАВА_*.md»] [--long 30] [--show 8] [--formulas]

Пороги и правила — значения по умолчанию из опыта; если методичка или руководитель требуют иного
(авторское «мы», «Там же», групповые ссылки), соответствующую строку счётчика не учитывать.
Блоки кода «```…```» не проверяются.

Что ищет:
  1. «мы»-формы (по умолчанию пишут безлично; «мы» — не больше одного раза на работу);
  2. канцелярит и тяжёлые обороты («в рамках», «посредством», «является», «данный», «осуществляется» …);
     в праве, экономике и технике часть этих оборотов — обычные формулы и термины («в силу», «в целях»,
     «является»): счётчик справочный, формулы закона и термины не меняются;
  3. штампы машинного текста («не просто …, а …», «играет ключевую роль», «важно отметить», «таким образом» …);
  4. «Там же» (по умолчанию лучше одна ссылка на абзац; если методичка требует «Там же», не учитывать);
  5. голые числа в скобках «(23)», «(8, 10)» — номера примеров без пояснения (частое замечание);
     номера формул («по формуле (3)», строка-формула «$$ … $$ (3)») не считаются; --formulas выключает правило;
  6. несколько разных источников в одном предложении и больше двух — в одном абзаце («сборная солянка»);
     обзорный абзац (историография, степень разработанности, позиции в доктрине) можно пометить строкой
     «<!-- обзор -->» перед ним или внутри него — тогда эта проверка для него не делается;
  7. длинные предложения (по умолчанию > 30 слов) и средняя длина предложения;
  8. одинаковые начала соседних предложений;
  9. повторы одних и тех же 4-словных оборотов в разных абзацах (одна мысль разными словами — «дублирование»).
Итог — таблица счётчиков и по несколько примеров на каждую примету."""
import os
import re
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import expand, paragraphs  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

WE = r"(?<![а-яё])(мы|нас|нам|нами|наш(?!л|ёл|ел)[а-яё]*|рассмотрим|проанализируем|отметим|заметим|увидим|убедимся)(?![а-яё])"
KANC = ["в рамках", "посредством", "является", "являются", "являющ", "данный", "данная", "данное", "данном", "данного",
        "данную", "осуществля",
        "детермин", "актуализ", "имплицит", "эксплицит", "в контексте", "на основании вышеизложенного", "в целях",
        "в качестве", "представляет собой", "представляют собой", "характеризуется", "обусловлен", "в силу",
        "вследствие", "ввиду", "имеет место", "носит характер", "в процессе", "с целью", "путём", "комплексн",
        "многогранн", "релевантн"]
AI = ["не просто", "не только", "играет ключевую роль", "играет важную роль", "играет значимую роль", "важно отметить",
      "стоит отметить", "следует отметить", "необходимо отметить", "необходимо подчеркнуть", "следует подчеркнуть",
      "таким образом", "в заключение", "в целом", "подводя итог", "ключев", "уникальн", "широкий спектр",
      "огромное значение", "неотъемлем", "в современном мире", "на сегодняшний день", "в наше время", "позволяет",
      "наглядно демонстрир", "яркий пример", "ярко иллюстрир", "свидетельствует о том", "можно сделать вывод",
      "не что иное", "особое внимание", "немаловажн", "открывает", "раскрывает"]
CITE = re.compile(r"\[(\d+)(?:[,;][^\]]*)?\]|\[([А-ЯЁA-Z][^\[\]]*?\d{4})[^\[\]]*\]")


def sents(p):
    p = re.sub(r"(?<![А-ЯЁA-Z])([А-ЯЁA-Z])\. (?=[А-ЯЁA-Z])", "\\1.\u00a0", p)
    p = re.sub(r"\b(с|S|p|т|см|рис|табл|гг?|вв?|др|пр|им)\. ", "\\1.\u00a0", p)
    return [s.strip() for s in re.split(r"(?<=[.!?…])\s+(?=[«„\"(\[A-ZА-ЯЁ0-9])", p) if s.strip()]


def words(s):
    return re.findall(r"[\wёЁ\-]+", s)


REVIEW = "<!-- обзор -->"
FORMULA_BEFORE = re.compile(r"(формул|уравнени|выражени|соотношени|зависимост)[а-яё]*\s*(?:\(\d+(?:\.\d+)?\)\s*(?:[–,-]|и)?\s*)*$")


def main(argv):
    files = expand([x for k, x in enumerate(argv[1:], 1)
                    if not x.startswith("--") and argv[k - 1] not in ("--long", "--show")])
    if not files:
        sys.exit(__doc__)
    long_n = int(argv[argv.index("--long") + 1]) if "--long" in argv else 30
    show = int(argv[argv.index("--show") + 1]) if "--show" in argv else 8
    for f in files:
        if len(files) > 1:
            print(f"\n################ {os.path.basename(f)} ################")
        check(f, long_n, show, "--formulas" in argv)


def check(path, long_n, show, no_formula_rule):
    pars, review, mark_next = [], set(), False
    for p in paragraphs(path, skip_code=True):
        if p.strip() == REVIEW:
            mark_next = True
            continue
        if p.lstrip().startswith(("|", "#", "![")):
            continue
        if mark_next or REVIEW in p:
            review.add(len(pars) + 1)
            mark_next = False
        pars.append(p.replace(REVIEW, "").strip())
    found = defaultdict(list)
    all_s = []
    for pi, p in enumerate(pars, 1):
        own = re.sub(r"«[^«»]*»|„[^„“”]*[“”]", "«…»", p)      # чужие слова в кавычках — не стиль автора работы
        low = own.lower()
        for m in re.finditer(WE, low):
            found["«мы»-формы"].append(f"абз. {pi}: …{own[max(0, m.start() - 50):m.end() + 50]}…")
        for k in KANC:
            for m in re.finditer(r"(?<![а-яё])" + re.escape(k), low):
                found[f"канцелярит: {k.strip()}"].append(f"абз. {pi}: …{own[max(0, m.start() - 40):m.end() + 40]}…")
        for k in AI:
            for m in re.finditer(r"(?<![а-яё])" + re.escape(k), low):
                found[f"штамп: {k}"].append(f"абз. {pi}: …{own[max(0, m.start() - 40):m.end() + 50]}…")
        for m in re.finditer(r"там же", low):
            found["«Там же»"].append(f"абз. {pi}: …{p[max(0, m.start() - 40):m.end() + 20]}…")
        for m in re.finditer(r"(?<![сSp]\.\s)(?<![сSp]\.)\((\d{1,3}(?:\s*[,;–-]\s*\d{1,3})*)\)", p):
            if no_formula_rule or p.lstrip().startswith("$$") or FORMULA_BEFORE.search(p[:m.start()].lower()):
                continue                                          # номер формулы или ссылка на неё
            found["голые числа в скобках"].append(f"абз. {pi}: …{p[max(0, m.start() - 50):m.end() + 10]}…")
        srcs_par = set()
        for s in sents(p):
            all_s.append((pi, s))
            srcs = {a or b for a, b in CITE.findall(s)}
            srcs_par |= srcs
            if len(srcs) > 1 and pi not in review:
                found["несколько источников в предложении"].append(f"абз. {pi}: {s[:160]}")
        if len(srcs_par) > 2 and pi not in review:
            found["больше двух источников в абзаце"].append(f"абз. {pi}: источники {sorted(srcs_par)} — {p[:100]}…")
    lens = [len(words(s)) for _, s in all_s]
    latin = lambda s: len(re.findall(r"[A-Za-zÄÖÜäöüß]", s)) > len(re.findall(r"[А-Яа-яЁё]", s))
    for pi, s in all_s:
        if len(words(s)) > long_n and not latin(s):          # иноязычные примеры не считаем
            found[f"предложения длиннее {long_n} слов"].append(f"абз. {pi} ({len(words(s))} сл.): {s[:200]}")
    for (pa, a), (pb, b) in zip(all_s, all_s[1:]):
        wa, wb = words(a.lower())[:2], words(b.lower())[:2]
        if len(wa) == 2 and wa == wb:
            found["одинаковое начало соседних предложений"].append(f"абз. {pa}–{pb}: «{' '.join(wa)} …»")
    grams = defaultdict(set)
    for pi, p in enumerate(pars, 1):
        w = [x.lower() for x in words(p)]
        for i in range(len(w) - 3):
            g = " ".join(w[i:i + 4])
            if not re.search(r"\d", g) and min(len(x) for x in w[i:i + 4]) > 1:
                grams[g].add(pi)
    for g, ps in sorted(grams.items(), key=lambda x: -len(x[1])):
        if len(ps) >= 3:
            found["повтор оборота в разных абзацах"].append(f"«{g}» — абзацы {sorted(ps)[:10]}")
    print(f"абзацев: {len(pars)}; предложений: {len(all_s)}; средняя длина {sum(lens) / max(1, len(lens)):.1f} слова; "
          f"длиннее {long_n} слов: {sum(1 for x in lens if x > long_n)}")
    dash = sum(p.count("—") for p in pars)
    nw = sum(len(words(p)) for p in pars)
    print(f"тире «—» на 1000 слов: {1000 * dash / max(1, nw):.1f}")
    print("\n=== Счётчики ===")
    for k, v in sorted(found.items(), key=lambda x: -len(x[1])):
        print(f"{len(v):>4}  {k}")
    print("\n=== Примеры (по нескольку на примету) ===")
    for k, v in sorted(found.items(), key=lambda x: -len(x[1])):
        print(f"\n[{k}]")
        for line in v[:show]:
            print("   ", line)


if __name__ == "__main__":
    main(sys.argv)
