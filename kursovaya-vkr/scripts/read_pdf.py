"""Чтение PDF-источника по ПЕЧАТНЫМ страницам и поиск дословной цитаты с контекстом.

Зачем: работать не «по оглавлению» и не по одной найденной фразе, а читать страницу
вместе с соседними, и ставить в ссылку печатный номер страницы (из колонтитула), а не номер в PDF.

Использование:
    py -I read_pdf.py <файл.pdf> --info                          # сколько страниц, есть ли текстовый слой
    py -I read_pdf.py <файл.pdf> --pdfpage 15                    # сырой текст 15-й страницы PDF (чтобы найти колонтитул)
    py -I read_pdf.py <файл.pdf> --offset N --pages 47-49        # печатные страницы 47–49
    py -I read_pdf.py <файл.pdf> --offset N --find "фраза" [--span 2]
                                                                  # где встречается фраза + 2 страницы до и после

--offset N: печатная страница = страница PDF минус N. Определяется один раз на файл:
    открыть --pdfpage на любой странице с колонтитулом и вычесть печатный номер из номера PDF.
    Записать offset в индекс источников, чтобы не определять заново. Если пагинация меняется внутри
    файла (римские страницы предисловия, вклейки, сборник с разной нумерацией), записать offset по частям
    («PDF 1–14 — римские; 15–200 — offset 14; после вклейки — 16») и проверять колонтитул на каждой
    странице цитаты. Если печатных страниц нет совсем (закон, решение суда, сайт), место указывается
    по типу источника: статья и пункт, номер дела, раздел — не номер страницы PDF.
--find: регулярное выражение, регистр не важен; переносы и мягкие переносы склеиваются,
    поэтому фразу можно искать так, как она читается, а не как разбита по строкам.

Если текстового слоя нет (скан, «картинки» вместо букв) — сначала распознать:
    render_pdf_pages.ps1 → ocr_images.ps1 (Windows) или другой OCR, и проверить страницу глазами.
На не-Windows системах вместо «py -I» запускать «python3 -I»."""
import argparse
import logging
import re
import sys

logging.disable(logging.CRITICAL)
sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
try:
    from pypdf import PdfReader
except ImportError:
    sys.exit("нужен пакет pypdf: py -m pip install pypdf")


def clean(t):
    t = t.replace("­", "")
    t = re.sub(r"-\s*\n\s*(?=[a-zа-яёäöüß])(?!(?:и|или|либо|und|oder|bzw|sowie|and|or)\b)", "", t)  # перенос слова; висячий дефис «тепло- и» не склеивать
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\s*\n\s*", " ", t)
    return t.strip()


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf")
    ap.add_argument("--offset", type=int, default=0)
    ap.add_argument("--pages")
    ap.add_argument("--find")
    ap.add_argument("--span", type=int, default=1)
    ap.add_argument("--pdfpage", type=int)
    ap.add_argument("--info", action="store_true")
    a = ap.parse_args()

    r = PdfReader(a.pdf, strict=False)
    n = len(r.pages)
    cache = {}

    def pdf_text(i):                      # i — номер страницы PDF с 1
        if not 1 <= i <= n:
            return ""
        if i not in cache:
            try:
                cache[i] = clean(r.pages[i - 1].extract_text() or "")
            except Exception as e:      # битая страница не должна ронять весь поиск
                cache[i] = f"[ошибка извлечения: {e}]"
        return cache[i]

    def page(p):                          # печатный номер → текст
        return pdf_text(p + a.offset)

    if a.info:
        sample = [pdf_text(i) for i in range(1, min(n, 6) + 1)]
        chars = sum(len(s) for s in sample)
        print(f"страниц PDF: {n}; знаков на первых {len(sample)} страницах: {chars}")
        print("текстовый слой:", "есть" if chars > 200 else "НЕТ или почти нет — нужен OCR")
        return 0
    if a.pdfpage:
        print(f"[страница PDF {a.pdfpage}]\n{pdf_text(a.pdfpage)}")
        return 0
    if a.find:
        hits = 0
        loose = lambda s: re.sub(r"[\s\-­‐‑–]", "", s).lower()      # без пробелов и дефисов
        plain = not re.search(r"[\\\[\](){}.*+?^$|]", a.find)
        for i in range(1, n + 1):
            t = pdf_text(i)
            # в извлечённом тексте PDF слова бывают разорваны пробелами и переносами («индивид у-ально»),
            # поэтому простая фраза ищется ещё и «без пробелов и дефисов»
            if re.search(a.find, t, re.I) or (plain and loose(a.find) in loose(t)):
                hits += 1
                p = i - a.offset
                print(f"=== найдено: печатная с. {p} (страница PDF {i}) ===")
                for q in range(p - a.span, p + a.span + 1):
                    t = page(q)
                    if t:
                        print(f"\n[с. {q}]{'  <-- здесь' if q == p else ''}\n{t}")
                print()
        if not hits:
            print("Не найдено. Попробуйте часть фразы, другую форму слова или проверьте, есть ли текстовый слой (--info).")
        return 0
    if a.pages:
        x, _, y = a.pages.partition("-")
        for q in range(int(x), int(y or x) + 1):
            print(f"\n[с. {q}]\n{page(q)}")
        return 0
    ap.print_help()
    return 1


if __name__ == "__main__":
    sys.exit(main())
