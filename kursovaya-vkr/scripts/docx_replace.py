"""Точечная замена текста в .docx с сохранением оформления (по списку согласованных правок).

Зачем: когда итоговый файл пользователь уже правил в Word (титул, оглавление, свои исправления),
его нельзя пересобирать из черновиков — правки пропадут. Тогда меняются только нужные фразы:
прогоны (runs) режутся по границам совпадения, новый текст ставится в первый прогон совпадения,
остальное оформление абзаца остаётся как было.

Использование:
    py -I docx_replace.py <исходный.docx> <результат.docx> <правки.json> [--dry-run]

правки.json — список объектов:
    [{"old": "точный старый текст", "new": "новый текст", "count": 1,
      "upright": true,                 # снять курсив с нового текста (например, немецкий термин → русский)
      "lang": "ru-RU",                 # сменить язык проверки орфографии у нового текста (необязательно)
      "whole": false}]                 # true — заменить, только если абзац/ячейка целиком равны old
- count — сколько раз фраза должна встретиться во всём документе (включая таблицы). Если число
  не совпало, скрипт ничего не записывает и сообщает об этом: так правка не уйдёт «не туда».
- Неразрывные пробелы в документе при поиске считаются обычными.
- Исходный файл не меняется; результат пишется в новый файл. Word с этим файлом должен быть закрыт.
После замены: docx_compare.py <исходный> <результат> — изменились ли только эти места; затем PDF и глазами."""
import copy
import json
import os
import sys
import zipfile

from lxml import etree

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
q = lambda t: "{%s}%s" % (W, t)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
NB = " "
TEXT_ONLY = (q("rPr"), q("t"), q("lastRenderedPageBreak"))


def runs_of(p):
    out = []
    for r in p.iter(q("r")):
        if next(r.iterancestors(q("p"))) is p and r.find(q("t")) is not None:
            out.append(r)
    return out


def ptext(p):
    return "".join(t.text or "" for r in runs_of(p) for t in r.findall(q("t")))


def split_run(r, k):
    others = [c for c in r if c.tag not in TEXT_ONLY]
    if others or len(r.findall(q("t"))) != 1:
        raise ValueError("прогон содержит не только простой текст (поле, сноска, рисунок) — править вручную")
    t = r.find(q("t"))
    r2 = copy.deepcopy(r)
    for e in r2.findall(q("lastRenderedPageBreak")):
        r2.remove(e)
    left, right = t.text[:k], t.text[k:]
    t.text, r2.find(q("t")).text = left, right
    for x in (t, r2.find(q("t"))):
        x.set(XML_SPACE, "preserve")
    r.addnext(r2)


def restyle(r, upright, lang):
    rpr = r.find(q("rPr"))
    if rpr is None:
        return
    if upright:
        for tag in ("i", "iCs"):
            for e in rpr.findall(q(tag)):
                rpr.remove(e)
    if lang:
        for e in rpr.findall(q("lang")):
            e.set(q("val"), lang)


def replace_in_p(p, old, new, upright, lang):
    norm = ptext(p).replace(NB, " ")
    s = norm.find(old)
    if s < 0:
        return False
    e = s + len(old)
    for cut in (s, e):
        pos = 0
        for r in runs_of(p):
            n = len(r.find(q("t")).text or "")
            if pos < cut < pos + n:
                split_run(r, cut - pos)
                break
            pos += n
    inside, pos = [], 0
    for r in runs_of(p):
        n = len(r.find(q("t")).text or "")
        if pos >= s and pos + n <= e and n > 0:
            inside.append(r)
        pos += n
    if "".join(r.find(q("t")).text for r in inside).replace(NB, " ") != old:
        raise ValueError("не удалось точно выделить фрагмент: " + old[:60])
    first = inside[0]
    first.find(q("t")).text = new
    first.find(q("t")).set(XML_SPACE, "preserve")
    restyle(first, upright, lang)
    for r in inside[1:]:
        if any(c.tag not in TEXT_ONLY for c in r):
            raise ValueError("внутри фрагмента есть не только текст — править вручную")
        r.getparent().remove(r)
    return True


def main(argv):
    if len(argv) < 4:
        sys.exit(__doc__)
    src, out, edits_path = argv[1:4]
    dry = "--dry-run" in argv
    folder, base = os.path.dirname(os.path.abspath(src)), os.path.basename(src)
    if any(f.startswith("~$") and base.endswith(f[2:]) for f in os.listdir(folder)):
        sys.exit("похоже, файл открыт в Word (рядом есть ~$-файл). Закройте Word и запустите снова.")
    edits = json.load(open(edits_path, encoding="utf-8"))
    z = zipfile.ZipFile(src)
    items = [(i, z.read(i.filename)) for i in z.infolist()]
    z.close()
    parts = {i.filename: b for i, b in items}
    doc = etree.fromstring(parts["word/document.xml"])
    body = doc.find(q("body"))
    errors = []
    for k, ed in enumerate(edits, 1):
        old, new = ed["old"], ed["new"]
        exp, whole = ed.get("count", 1), ed.get("whole", False)
        upright, lang = ed.get("upright", False), ed.get("lang")
        hits = 0
        for p in body.iter(q("p")):
            if whole and ptext(p).replace(NB, " ").strip() != old:
                continue
            while replace_in_p(p, old, new, upright, lang):
                hits += 1
                if whole:
                    break
        status = "OK" if hits == exp else f"ОЖИДАЛОСЬ {exp}, НАЙДЕНО {hits}"
        print(f"{k:>3}. {status}: «{old[:70]}» → «{new[:70]}»")
        if hits != exp:
            errors.append(k)
    if errors:
        sys.exit(f"\nправки {errors} не сошлись по числу вхождений — файл НЕ записан. Уточните old/count.")
    if dry:
        print("\n--dry-run: всё сошлось, файл не записан.")
        return
    xml = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            zout.writestr(info, xml if info.filename == "word/document.xml" else data)
    print(f"\nзаписано: {out}. Дальше: docx_compare.py {src} {out}")


if __name__ == "__main__":
    main(sys.argv)
