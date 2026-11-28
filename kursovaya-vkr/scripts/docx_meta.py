"""Просмотр и чистка метаданных .docx (автор, «кем сохранено», время правки, неиспользуемые картинки).

Зачем: перед сдачей в файле не должно остаться следов чужих имён, шаблонов, служебных правок
и выброшенных картинок; автором должен быть сам студент.

Использование:
    py -I docx_meta.py <файл.docx> --show
    py -I docx_meta.py <файл.docx> <результат.docx> --author "Имя Фамилия" [--keep-time] [--drop-orphans]
- --author: записать в «Автор» (dc:creator) и «Кем сохранено» (cp:lastModifiedBy).
- по умолчанию убирается общее время правки (TotalTime) и ставится текущая дата изменения;
  --keep-time оставляет время как есть.
- --drop-orphans: удалить из архива картинки word/media/*, на которые не ссылается ни одна часть.
Статистику (страницы, слова) пересчитывает Word: word_tools.ps1 -Doc … -Stats → вписать в docProps/app.xml
или просто открыть и сохранить файл в Word. Текст документа скрипт не трогает."""
import datetime
import re
import sys
import zipfile

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")


def show(parts):
    core = parts.get("docProps/core.xml", b"").decode("utf-8")
    app = parts.get("docProps/app.xml", b"").decode("utf-8")
    for tag in ["dc:title", "dc:subject", "dc:creator", "cp:lastModifiedBy", "cp:revision", "dcterms:created",
                "dcterms:modified", "cp:keywords", "dc:description", "cp:category"]:
        m = re.search(r"<%s[^>]*>([^<]*)</%s>" % (tag, tag), core)
        print(f"{tag:20} {m.group(1) if m else '—'}")
    for tag in ["Template", "TotalTime", "Pages", "Words", "Characters", "Company", "Manager", "Application"]:
        m = re.search(r"<%s>([^<]*)</%s>" % (tag, tag), app)
        print(f"{tag:20} {m.group(1) if m else '—'}")
    media = [n for n in parts if n.startswith("word/media/")]
    refs = b" ".join(v for k, v in parts.items() if k.endswith(".rels"))
    orphans = [n for n in media if n.split("/", 1)[1].encode() not in refs]
    print(f"картинок: {len(media)}; не используются: {orphans or '—'}")
    if "word/comments.xml" in parts:
        print("в файле есть примечания (word/comments.xml) — проверить перед сдачей")
    if b"<w:ins " in parts.get("word/document.xml", b"") or b"<w:del " in parts.get("word/document.xml", b""):
        print("в файле есть исправления (режим рецензирования) — принять или отклонить перед сдачей")
    return orphans


def main(argv):
    if len(argv) < 3:
        sys.exit(__doc__)
    src = argv[1]
    z = zipfile.ZipFile(src)
    items = [(i, z.read(i.filename)) for i in z.infolist()]
    z.close()
    parts = {i.filename: b for i, b in items}
    if argv[2] == "--show":
        show(parts)
        return
    out = argv[2]
    arg = lambda n: argv[argv.index(n) + 1] if n in argv else None
    author = arg("--author")
    core = parts["docProps/core.xml"].decode("utf-8")
    app = parts["docProps/app.xml"].decode("utf-8")
    if author:
        for tag in ("dc:creator", "cp:lastModifiedBy"):
            if re.search(r"<%s[^>]*>" % tag, core):
                core = re.sub(r"(<%s[^>]*>)[^<]*(</%s>)" % (tag, tag), lambda m: m.group(1) + author + m.group(2), core)
            else:
                core = core.replace("</cp:coreProperties>", f"<{tag}>{author}</{tag}></cp:coreProperties>")
    if "--keep-time" not in argv:
        app = re.sub(r"<TotalTime>\d+</TotalTime>", "", app)
        now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        core = re.sub(r'(<dcterms:modified xsi:type="dcterms:W3CDTF">)[^<]*(</dcterms:modified>)', r"\g<1>%s\g<2>" % now, core)
    drop = set()
    if "--drop-orphans" in argv:
        refs = b" ".join(v for k, v in parts.items() if k.endswith(".rels"))
        drop = {n for n in parts if n.startswith("word/media/") and n.split("/", 1)[1].encode() not in refs}
    new = {"docProps/core.xml": core.encode("utf-8"), "docProps/app.xml": app.encode("utf-8")}
    with zipfile.ZipFile(out, "w") as zout:
        for info, data in items:
            if info.filename not in drop:
                zout.writestr(info, new.get(info.filename, data))
    print(f"записано: {out}; удалено неиспользуемых картинок: {len(drop)}")
    show({k: v for k, v in {**parts, **new}.items() if k not in drop})


if __name__ == "__main__":
    main(sys.argv)
