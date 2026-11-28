"""«Паспорт стиля» по образцам текста: измеримые черты, под которые подстраивается черновик и Humanizer.

Два применения:
  1) стиль ЦИТИРУЕМЫХ авторов (статьи научного руководителя и авторов-образцов) — чтобы текст работы
     звучал как научная статья этой школы, а не как ответ чат-бота;
  2) стиль САМОГО студента (для ВКР: его прошлые курсовые) — только абзацы, которые он писал сам,
     НЕ тексты, сгенерированные нейросетью и НЕ помеченные антиплагиатом как ИИ.

Использование:
    py -I style_profile.py <файл, папка или маска> [<ещё файлы> …] [--out паспорт.md] [--label "Автор X"]
Файлы: .txt, .md, .docx (или папка с ними; маски «input/Курсовая_*.docx» скрипт раскрывает сам).
PDF сначала извлечь в .txt (read_pdf.py --pages … > файл.txt). Блоки кода «```…```» не учитываются.
Числа — ориентир, а не норма: паспорт дополняется ручными наблюдениями (как вводится пример,
как устроен разбор, какие связки и обороты повторяются) — см. references/07-tekst.md, раздел 2."""
import glob
import os
import re
import statistics
import sys
from collections import Counter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import expand, paragraphs  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
CONNECT = ["однако", "поэтому", "таким образом", "кроме того", "при этом", "также", "в то же время", "следовательно",
           "итак", "во-первых", "во-вторых", "наконец", "например", "так,", "то есть", "иными словами", "в частности",
           "впрочем", "тем не менее", "между тем", "следует", "необходимо", "важно", "отметим", "подчеркнём", "заметим"]
PART = r"(?<![а-яё])(?:рассмотрен|установлен|выявлен|описан|показан|определен|проанализирован|изучен)[оаы]?(?![а-яё])"
INTRO = ["рассмотрим", "приведём пример", "проиллюстрируем", "в следующем примере", "в примере", "так, в", "например,",
         "ср.:", "см.:", "в данном примере", "в приведённом примере", "в этом примере"]


def sents(p):
    p = re.sub(r"(?<![А-ЯЁA-Z])([А-ЯЁA-Z])\. (?=[А-ЯЁA-Z])", "\\1.\u00a0", p)
    p = re.sub(r"\b(с|S|p|т|см|рис|табл|гг?|вв?|др|пр|им)\. ", "\\1.\u00a0", p)
    return [s for s in re.split(r"(?<=[.!?…])\s+(?=[«„\"(\[A-ZА-ЯЁ0-9])", p) if s.strip()]


def wcount(s):
    return len(re.findall(r"[\wёЁ\-]+", s))


def main(argv):
    files, out, label = [], None, None
    it = iter(expand(argv[1:]))
    for x in it:
        if x == "--out":
            out = next(it)
        elif x == "--label":
            label = next(it)
        elif os.path.isdir(x):
            files += sorted(glob.glob(os.path.join(x, "*.txt")) + glob.glob(os.path.join(x, "*.md")) + glob.glob(os.path.join(x, "*.docx")))
        else:
            files.append(x)
    if not files:
        sys.exit(__doc__)
    pars = [p for f in files for p in paragraphs(f, skip_code=True) if len(p) > 80 and not p.startswith(("|", "#"))]
    ss = [s for p in pars for s in sents(p)]
    sl = [wcount(s) for s in ss]
    pl = [len(sents(p)) for p in pars]
    text = " ".join(pars)
    low = text.lower()
    nw = max(1, wcount(text))
    per1k = lambda n: f"{1000 * n / nw:.1f}"
    L = [f"# Паспорт стиля{': ' + label if label else ''}", "",
         f"Материал: {len(files)} файл(ов), {len(pars)} абзацев, {len(ss)} предложений, {nw} слов.", "",
         "## Длина", "",
         f"- предложение: среднее {statistics.mean(sl):.1f} слова, медиана {statistics.median(sl):.0f}, "
         f"25–75 % — {statistics.quantiles(sl, n=4)[0]:.0f}–{statistics.quantiles(sl, n=4)[2]:.0f}, максимум {max(sl)}",
         f"- доля предложений длиннее 30 слов: {100 * sum(1 for x in sl if x > 30) / len(sl):.0f} %; короче 10 слов: "
         f"{100 * sum(1 for x in sl if x < 10) / len(sl):.0f} %",
         f"- абзац: в среднем {statistics.mean(pl):.1f} предложения (медиана {statistics.median(pl):.0f})", "",
         "## Знаки на 1000 слов", ""]
    for sym, nm in [("—", "тире —"), ("–", "короткое тире –"), (":", "двоеточие"), (";", "точка с запятой"), ("(", "скобки"),
                    ("«", "кавычки «»"), ("„", "кавычки „“"), ("!", "восклицательный"), ("?", "вопросительный")]:
        L.append(f"- {nm}: {per1k(text.count(sym))}")
    L += ["", "## Лицо автора", "",
          f"- «мы»-формы: {per1k(len(re.findall(r'(?<![а-яё])(мы|нами|нас|нам|наш(?!л|ёл|ел)[а-яё]*)(?![а-яё])', low)))} на 1000 слов",
          f"- глаголы на -ся/-сь (безличные и пассивные обороты): {per1k(len(re.findall(r'[а-яё]{3,}(?:ся|сь)(?![а-яё])', low)))}",
          f"- безличные «рассмотрено / установлено / выявлено / описано / показано / определено»: "
          f"{per1k(len(re.findall(PART, low)))}", "",
          "## Связки и вводные (на 1000 слов)", ""]
    for c in CONNECT:
        n = low.count(c)
        if n:
            L.append(f"- «{c}»: {per1k(n)}")
    L += ["", "## Как вводится пример (сколько раз)", ""]
    for c in INTRO:
        n = low.count(c)
        if n:
            L.append(f"- «{c}»: {n}")
    openers = Counter(" ".join(re.findall(r"[\wёЁ\-]+", s.lower())[:1]) for s in ss)
    L += ["", "## Частые первые слова предложений", "", ", ".join(f"{w} ({n})" for w, n in openers.most_common(15)), "",
          "## Ссылки", ""]
    n_page = len(re.findall(r"\[\d+, ?[сСSp]\. ?\d", text))
    n_bare = len(re.findall(r"\[\d+\]", text))
    n_auth = len(re.findall(r"\([А-ЯЁA-Z][а-яёa-z]+,? \d{4}", text))
    L.append(f"- [N, с. M]: {n_page}; [N]: {n_bare}; (Автор год): {n_auth}; «Там же»: {low.count('там же')}")
    L += ["", "## Ручные наблюдения (заполнить, читая образцы)", "",
          "- как вводится пример (фраза перед примером):", "- что идёт после примера (перевод, источник, разбор):",
          "- из каких шагов состоит разбор:", "- как заканчивается раздел / модель / глава:",
          "- типичные обороты автора (5–10 дословно):", "- чего у автора нет (обороты, которых избегать):"]
    res = "\n".join(L) + "\n"
    if out:
        open(out, "w", encoding="utf-8").write(res)
        print("записано:", out)
    print(res)


if __name__ == "__main__":
    main(sys.argv)
