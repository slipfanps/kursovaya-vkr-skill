"""Применить согласованные правки «было → стало» к md/txt-файлам и записать отчёт для пользователя.

Зачем: правки Humanizer, правки этапов финальной проверки и правки после вычитки вносятся не руками,
а одним заходом по списку. Если хоть одна правка не находит свой фрагмент ровно столько раз, сколько
ожидается, скрипт НИЧЕГО не пишет: так правка не уйдёт «не туда».

Использование:
    py -I apply_edits.py <правки.json> [--out-dir папка] [--report отчёт.md] [--inplace] [--dry-run]
(маски «правки_*.json» скрипт раскрывает сам)

правки.json — JSON-массив (или несколько файлов через пробел — их правки объединяются):
    [{"file": "review/ГЛАВА_2.md", "old": "точный фрагмент", "new": "новый текст",
      "why": "какой признак убран", "count": 1}]
- file — путь к файлу (относительно текущей папки или абсолютный);
- old — встречается в файле ровно count раз (по умолчанию 1), буква в букву;
- why — причина одной фразой (идёт в отчёт).
Результат:
- по умолчанию изменённые копии пишутся в --out-dir (по умолчанию «applied_edits» рядом с первым
  файлом) под теми же именами; исходники не меняются;
- --inplace — менять сами файлы (делать только на копиях проекта!);
- --report — таблица «№ | файл | было | стало | почему» для согласования.
После: guard_check.py <старый> <новый> — числа, ссылки, цитаты, курсив, «мы»."""
import argparse
import json
import os
import sys
from collections import OrderedDict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from textio import expand  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")


def md_cell(s):
    return s.replace("|", "¦").replace("\n", " ").strip()


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("edits", nargs="+")
    ap.add_argument("--out-dir")
    ap.add_argument("--report")
    ap.add_argument("--inplace", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    edits = []
    for path in expand(a.edits):
        data = json.load(open(path, encoding="utf-8"))
        if isinstance(data, dict):
            data = [data]
        edits.extend(data)
    if not edits:
        sys.exit("в файле правок пусто")

    texts = OrderedDict()
    for e in edits:
        f = e.get("file")
        if not f or "old" not in e or "new" not in e:
            sys.exit(f"у правки нет file/old/new: {json.dumps(e, ensure_ascii=False)[:200]}")
        if f not in texts:
            if not os.path.isfile(f):
                sys.exit(f"файл не найден: {f}")
            with open(f, encoding="utf-8", newline="") as fh:
                texts[f] = fh.read()

    errors, rows = [], []
    work = dict(texts)
    for i, e in enumerate(edits, 1):
        f, old, new = e["file"], e["old"], e["new"]
        exp = int(e.get("count", 1))
        n = work[f].count(old)
        status = "OK" if n == exp else f"ОЖИДАЛОСЬ {exp}, НАЙДЕНО {n}"
        print(f"{i:>3}. {status}: {os.path.basename(f)}: «{old[:70]}»")
        if n != exp:
            errors.append(i)
            continue
        if old == new:
            print("     (old == new, правка ничего не меняет)")
        work[f] = work[f].replace(old, new)
        rows.append((i, os.path.basename(f), old, new, e.get("why", "")))

    if errors:
        sys.exit(f"\nправки {errors} не сошлись по числу вхождений — ничего не записано. "
                 "Уточните old (буква в букву) или count. Учтите, что более ранняя правка могла уже изменить этот фрагмент.")
    if a.dry_run:
        print(f"\n--dry-run: все {len(edits)} правок сошлись, файлы не записаны.")
        return

    first = next(iter(texts))
    out_dir = None
    if not a.inplace:
        out_dir = a.out_dir or os.path.join(os.path.dirname(os.path.abspath(first)), "applied_edits")
        os.makedirs(out_dir, exist_ok=True)
    for f, txt in work.items():
        if txt == texts[f]:
            continue
        target = f if a.inplace else os.path.join(out_dir, os.path.basename(f))
        if not a.inplace and os.path.abspath(target) == os.path.abspath(f):
            sys.exit("папка вывода совпадает с папкой исходника — укажите другую --out-dir или --inplace")
        with open(target, "w", encoding="utf-8", newline="") as fh:
            fh.write(txt)
        print(f"записано: {target}")

    if a.report:
        lines = ["# Правки «было → стало»", "", f"Правок: {len(rows)}. Файлы: " + ", ".join(os.path.basename(f) for f in texts), "",
                 "| № | Файл | Было | Стало | Почему |", "|---|---|---|---|---|"]
        lines += [f"| {i} | {fn} | {md_cell(o)} | {md_cell(n)} | {md_cell(w)} |" for i, fn, o, n, w in rows]
        with open(a.report, "w", encoding="utf-8", newline="\n") as fh:
            fh.write("\n".join(lines) + "\n")
        print(f"отчёт: {a.report}")
    print("\nДальше: guard_check.py <исходный> <новый> для каждого файла, затем прочитать каждую правку глазами.")


if __name__ == "__main__":
    main()
