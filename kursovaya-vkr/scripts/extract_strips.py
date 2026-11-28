"""PDF-«скриншоты» страницы сайта (без текстового слоя, картинка внутри PDF) → куски PNG для OCR.

Такие PDF дают некоторые расширения «сохранить страницу как PDF» (jsPDF): внутри одна длинная
картинка, разбитая на полосы. Скрипт достаёт полосы в родном разрешении, склеивает их и режет
на куски по пустым строкам между строками текста (лимит Windows OCR ≈ 10 000 пикселей по высоте).

Использование: py -I extract_strips.py <папка_с_pdf> <папка_для_кусков>
Обрабатываются все страницы PDF. Куски называются <имя_pdf>_<NN>.png (PDF из одной страницы)
или <имя_pdf>_p<NNN>_<NN>.png (страница NNN). Дальше: ocr_images.ps1 → склеить .txt по порядку имён →
сверить глазами. Для обычного скана книги или архивного дела проще render_pdf_pages.ps1 → ocr_images.ps1.
Лучше сразу просить пользователя сохранять PDF с текстовым слоем (Ctrl+P → «Сохранить как PDF»)
или одним HTML (SingleFile): тогда OCR не нужен и ошибок букв нет."""
import io
import logging
import os
import re
import sys

from PIL import Image
from pypdf import PdfReader

logging.disable(logging.CRITICAL)
Image.MAX_IMAGE_PIXELS = None
sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

MAX_CHUNK = 8500      # пикселей по высоте на один кусок
WINDOW = 500          # в каком окне ищем пустую строку для разреза


def find_cut(img, target):
    """Ближайшая к target строка без тёмных пикселей (промежуток между строками текста)."""
    w, h = img.size
    best_y, best_dark = target, None
    for dy in range(WINDOW):
        for y in (target - dy, target + dy):
            if 0 < y < h - 1:
                dark = sum(img.crop((0, y, w, y + 1)).convert("L").histogram()[:140])
                if best_dark is None or dark < best_dark:
                    best_y, best_dark = y, dark
                if dark == 0:
                    return y
    return best_y


def order(name):
    m = re.search(r"(\d+)", name)
    return int(m.group(1)) if m else 0


def main(src_dir, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    for fn in sorted(os.listdir(src_dir)):
        if not fn.lower().endswith(".pdf"):
            continue
        key = os.path.splitext(fn)[0]
        pages = PdfReader(os.path.join(src_dir, fn), strict=False).pages
        total = 0
        for pno, page in enumerate(pages, 1):
            imgs = {im.name: im for im in page.images}
            if not imgs:
                print(f"{fn}, стр. {pno}: картинок нет — возможно, в PDF уже есть текст (read_pdf.py --info)")
                continue
            stem = key if len(pages) == 1 else f"{key}_p{pno:03d}"
            strips = [Image.open(io.BytesIO(imgs[n].data)).convert("RGB") for n in sorted(imgs, key=order)]
            width, total_h = max(s.size[0] for s in strips), sum(s.size[1] for s in strips)
            tall = Image.new("RGB", (width, total_h), "white")
            y = 0
            for s in strips:
                tall.paste(s, (0, y))
                y += s.size[1]
            cuts = [0]
            while total_h - cuts[-1] > MAX_CHUNK:
                cuts.append(find_cut(tall, cuts[-1] + MAX_CHUNK))
            cuts.append(total_h)
            for i in range(len(cuts) - 1):
                tall.crop((0, cuts[i], width, cuts[i + 1])).save(os.path.join(out_dir, f"{stem}_{i + 1:02d}.png"))
            total += len(cuts) - 1
            print(f"{stem}: полос={len(strips)} размер={width}x{total_h} кусков={len(cuts) - 1}", flush=True)
        if len(pages) > 1:
            print(f"{key}: страниц {len(pages)}, кусков всего {total}", flush=True)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
