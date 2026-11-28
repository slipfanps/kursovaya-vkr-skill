"""Достаёт из локального текста ЦЕЛОЕ предложение с нужным словом (и соседние для контекста).

Подходит для любого текстового материала: статья, решение суда, текст закона, расшифровка интервью,
ответы на открытые вопросы анкеты, архивный документ (после OCR или расшифровки).
Зачем: фрагмент в работе приводится полностью, а не набирается по памяти и не обрезается.
Скрипт только достаёт текст. Решение «подходит ли пример» принимается после чтения контекста
(лучше всего абзаца и всего документа), а не по выдаче скрипта.

Использование:
    py -I find_sentence.py <файл.txt или папка> "<слово или регулярное выражение>" [--context 2] [--lang ru|en|de]
--lang: язык текста (по умолчанию ru) — от него зависят сокращения, которые не рвут предложение
    («т. е.», «ст. 15», «п. 3», «ч. 2», «л. 5», «Д. 12»; для de — «z. B.», «S. 5» и т. п.).

- Файл: обычный текст статьи (UTF-8). Если в файле есть строка «---», всё до неё считается шапкой
  (издание, дата, автор, адрес) и в поиск не входит.
- Папка: ищет во всех *.txt папки, имя файла печатается в выдаче.
- Абзацы разделяются пустой строкой; выдача показывает номер абзаца и предложения — их удобно
  записывать в таблицу кандидатов как «место в статье».
Распознанный (OCR) текст может содержать ошибки букв: перед вставкой в работу сверить с оригиналом."""
import argparse
import glob
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

ABBR = {
    "de": ["Dr.", "Prof.", "Nr.", "ca.", "Mrd.", "Mio.", "Tsd.", "bzw.", "z. B.", "z.B.", "d. h.", "d.h.", "u. a.", "u.a.",
           "usw.", "etc.", "Co.", "Inc.", "St.", "Hrsg.", "vgl.", "evtl.", "inkl.", "ggf.", "Jh.", "Abs.", "S."],
    "ru": ["т. е.", "т.е.", "т. к.", "т.к.", "т. д.", "т. п.", "и др.", "г.", "гг.", "в.", "вв.", "с.", "см.", "ср.", "рис.",
           "табл.", "им.", "проф.", "акад.", "млн.", "млрд.", "тыс.", "руб.", "ок.", "др.", "пр.", "англ.", "нем.",
           # право и архивы: статья, пункт, часть, абзац, глава, раздел, редакция; фонд, опись, дело, лист, оборот
           "ст.", "п.", "пп.", "ч.", "подп.", "абз.", "гл.", "разд.", "ред.", "утв.", "т.", "Ф.", "ф.", "Оп.", "оп.",
           "Д.", "д.", "Л.", "л.", "лл."],
    "en": ["Dr.", "Prof.", "Mr.", "Mrs.", "Ms.", "No.", "vs.", "etc.", "e.g.", "i.e.", "Inc.", "Ltd.", "Co.", "St.", "pp.", "p."],
}
UPPER = "A-ZÄÖÜÀÂÁÇÉÈÊËÍÎÏÑÓÔÚÙÛŸА-ЯЁ0-9"


def sentences(text, lang):
    prot = text
    for a in ABBR.get(lang, []) + ABBR["en"]:
        prot = re.sub(r"(?<![\w\u2024])" + re.escape(a) + " ",     # целое сокращение, а не конец слова («год. »)
                      a.replace(".", "\u2024") + "\u00a0", prot)
    prot = re.sub(r"(\d)\.(\d)", "\\1\u2024\\2", prot)                     # даты и числа 5.2020, 3.25
    if lang == "de":                                                          # порядковые: «am 2. April», «im 20. Jahrhundert»
        prot = re.sub(r"(\d)\. (?=(Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember|"
                      r"Jahrhunderts?|Quartals?|Mal|Platz|Stelle|Runde|Woche|Tag)\b)", "\\1\u2024\u00a0", prot)
    if lang == "ru":                                          # архивный шифр «ГАРФ. Ф. 5446. Оп. 1. Д. 12. Л. 3» — одно целое
        prot = re.sub(r"(\w)\. (?=(?:Ф|Оп|Д|Л|Лл)[.\u2024])", "\\1\u2024\u00a0", prot)
    prot = re.sub(r"(?<![\w])([A-ZА-ЯЁ])\. (?=[A-ZА-ЯЁ])", "\\1\u2024\u00a0", prot)   # инициалы
    parts = re.split(r'(?<=[.!?…])(["“”«»]?)\s+(?=[„"“«»' + UPPER + "])", prot)
    out, buf = [], ""
    for i, p in enumerate(parts):
        if i % 2 == 1:
            buf += p
            continue
        if buf:
            out.append(buf.strip())
        buf = p
    if buf:
        out.append(buf.strip())
    return [s.replace("\u2024", ".").replace("\u00a0", " ") for s in out]


def search(path, pattern, ctx, lang):
    raw = open(path, encoding="utf-8", errors="replace").read()
    body = raw.split("\n---\n", 1)[1] if "\n---\n" in raw else raw
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", body) if p.strip()]
    found = 0
    for pi, para in enumerate(paragraphs, 1):
        sents = sentences(" ".join(para.split()), lang)
        for si, s in enumerate(sents):
            if re.search(pattern, s, re.I):
                found += 1
                print(f"[{os.path.basename(path)}] абзац {pi} из {len(paragraphs)}, предложение {si + 1} из {len(sents)}")
                for j in range(max(0, si - ctx), si):
                    print(f"  до:      {sents[j]}")
                print(f"  ПРИМЕР:  {s}")
                for j in range(si + 1, min(len(sents), si + 1 + ctx)):
                    print(f"  после:   {sents[j]}")
                print()
    return found


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path")
    ap.add_argument("pattern")
    ap.add_argument("--context", type=int, default=1)
    ap.add_argument("--lang", default="ru", choices=sorted(ABBR))
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(a.path, "*.txt"))) if os.path.isdir(a.path) else [a.path]
    total = sum(search(f, a.pattern, a.context, a.lang) for f in files)
    if not total:
        print("Не найдено. Попробуйте другую форму слова или часть сочетания.")
        return 3
    print(f"найдено предложений: {total}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
