"""Проверка сохранённых документов (PDF или HTML): полный ли текст, нет ли пейволла, читаются ли буквы.

Подходит для любого сохранённого текста: статья, решение суда, нормативный акт, отчёт организации,
страница сайта. Зачем: «сохранено» не значит «сохранено целиком». Платная статья может сохраниться
только с началом, PDF может оказаться картинкой без текста, а умлауты, «ё» и «й» — квадратиками.

Использование:
    py -I check_saved_article.py <файл или папка> [--must "слово из конца текста"] [--end "строка конца"]
                                 [--paywall "фраза пейволла" --paywall "…"] [--min-words 250] [--to-txt <папка>]

Проверяет для каждого файла:
  1) есть текстовый слой (PDF) / есть текст (HTML);
  2) слов не меньше --min-words;
  3) --must: контрольное слово найдено (слово из середины или конца полной статьи — в закрытой версии его нет);
  4) --end: есть строка конца документа (подпись, «Источник:», «Председательствующий судья»), если она бывает;
  5) нет фраз пейволла (по умолчанию — частые немецкие, английские и русские);
  6) нет «квадратиков» и битых букв (�, □) — признак неверных шрифтов.
--to-txt: записать извлечённый текст в .txt (один документ — один файл), чтобы дальше читать локально.
         Пишется только текст: шапку (издание или орган, дата, адрес) и строку «---» добавить по
         references/04-istochniki.md, раздел 9, — тогда find_sentence.py не ищет в шапке.
Итог по каждому файлу: OK или список проблем. Файл с проблемой сохранить заново другим способом
(PDF из Chrome → HTML одним файлом через SingleFile → в крайнем случае OCR)."""
import argparse
import glob
import html
import logging
import os
import re
import sys

logging.disable(logging.CRITICAL)
sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

PAYWALL = ["Jetzt weiterlesen", "Zugang freischalten", "Jetzt abonnieren", "Bereits Abonnent", "Anmelden und weiterlesen",
           "Subscribe to continue", "Already a subscriber", "Sign in to continue reading",
           "Чтобы продолжить чтение", "Оформите подписку", "Доступно по подписке"]


def text_of(path):
    if path.lower().endswith(".pdf"):
        from pypdf import PdfReader
        r = PdfReader(path, strict=False)
        return "\n".join((p.extract_text() or "") for p in r.pages)
    raw = open(path, encoding="utf-8", errors="replace").read()
    raw = re.sub(r"(?is)<(script|style|noscript)[^>]*>.*?</\1>", " ", raw)
    raw = re.sub(r"(?s)<[^>]+>", " ", raw)
    return html.unescape(re.sub(r"[ \t]+", " ", raw))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path")
    ap.add_argument("--must", action="append", default=[])
    ap.add_argument("--end")
    ap.add_argument("--paywall", action="append")
    ap.add_argument("--min-words", type=int, default=250)
    ap.add_argument("--to-txt")
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(a.path, "*.pdf")) + glob.glob(os.path.join(a.path, "*.htm*"))) \
        if os.path.isdir(a.path) else [a.path]
    bad = 0
    for f in files:
        probs = []
        try:
            t = text_of(f)
        except Exception as e:
            print(f"{os.path.basename(f)}: НЕ ЧИТАЕТСЯ ({e})")
            bad += 1
            continue
        words = len(re.findall(r"\w+", t))
        if words < 30:
            probs.append("текста почти нет — картинка без текстового слоя? (нужен OCR или пересохранение)")
        elif words < a.min_words:
            probs.append(f"мало слов: {words}")
        for m in a.must:
            if m.lower() not in t.lower():
                probs.append(f"нет контрольного слова «{m}»")
        if a.end and a.end not in t:
            probs.append(f"нет строки конца статьи «{a.end}» — возможно, обрезано")
        for pw in (a.paywall or PAYWALL):
            if pw.lower() in t.lower():
                probs.append(f"признак пейволла: «{pw}»")
        broken = t.count("�") + t.count("□")
        if broken:
            probs.append(f"битые символы: {broken}")
        print(f"{os.path.basename(f)}: слов {words}; " + ("OK" if not probs else "ПРОБЛЕМЫ: " + "; ".join(probs)))
        bad += bool(probs)
        if a.to_txt and not probs:
            os.makedirs(a.to_txt, exist_ok=True)
            out = os.path.join(a.to_txt, os.path.splitext(os.path.basename(f))[0] + ".txt")
            open(out, "w", encoding="utf-8").write(t)
    print(f"\nфайлов: {len(files)}; с проблемами: {bad}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
