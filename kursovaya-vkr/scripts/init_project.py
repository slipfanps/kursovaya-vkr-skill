"""Создать папку проекта курсовой или ВКР и рабочие файлы из шаблонов скилла.

Использование:
    py -I init_project.py "<путь к папке проекта>" [--dry-run]

Ничего не перезаписывает: если файл уже есть, он пропускается (и об этом сказано в выводе).
Структура и назначение папок — references/01-start.md, раздел 2. Создаются файлы для любого типа
материала; те, что работе не нужны (например, КАНДИДАТЫ.md или ЗНАЧЕНИЯ_слов.md), можно не заполнять."""
import os
import shutil
import sys

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(HERE), "assets")

DIRS = [
    "review", os.path.join("review", "_архив"), os.path.join("review", "_шаблоны"),
    "tools",
    "sources", os.path.join("sources", "literature"), os.path.join("sources", "literature", "_архив"),
    os.path.join("sources", "practical"), os.path.join("sources", "practical", "originals"),
    "input", "Финальные_версии",
]

FILES = {  # шаблон в assets → куда в проекте
    "CLAUDE_proekta.md": "CLAUDE.md",
    "PLAN.md": os.path.join("review", "ПЛАН_доработки.md"),
    "VOPROSY_k_konsultacii.md": os.path.join("review", "ВОПРОСЫ_к_консультации.md"),
    "INDEKS_istochnikov.md": os.path.join("sources", "ИНДЕКС_источников.md"),
    "CITATY_proverennye.md": os.path.join("review", "ЦИТАТЫ_проверенные.md"),
    "KANDIDATY.md": os.path.join("review", "КАНДИДАТЫ.md"),
    "ZNACHENIYA_slov.md": os.path.join("review", "ЗНАЧЕНИЯ_слов.md"),
    "PRAVKI_posle_vychitki.md": os.path.join("review", "ПРАВКИ_после_вычитки.md"),
    "PEREDACHA_sessii.md": os.path.join("review", "ПЕРЕДАЧА_СЕССИИ.md"),
    "VOPROSY_zashchity.md": os.path.join("review", "ВОПРОСЫ_защиты.md"),
    "OTCHET_etapa.md": os.path.join("review", "_шаблоны", "ОТЧЁТ_этапа.md"),
    "humanizer_prompt.md": os.path.join("review", "_шаблоны", "humanizer_prompt.md"),
    "CHISLA.csv": os.path.join("review", "ЧИСЛА.csv"),
}
BOM = {"CHISLA.csv"}                # CSV с BOM: так Excel открывает кириллицу без «кракозябр»

INDEX_CSV = ("№;тип;название;автор или орган;дата или период;редакция или версия;"
             "откуда (издание, адрес, СПС, база, архив);файл;оригинал;доступ;единица места;примечание\n")
BIB_MD = """# Список литературы: одна запись на строку, без номеров; порядок и номера ставит cite_numbers.py.
# Если методичка делит список на разделы, писать их строками «## Название раздела».
# Строки, которые начинаются с одного «#», — комментарии, в список не попадают.
"""
TOOLS_README = """# Скрипты проекта

Общие скрипты лежат в папке скилла `kursovaya-vkr/scripts/` (описание — её README.md).
Здесь — скрипты этого проекта (сборка таблиц, глав, приложений). Каждый новый скрипт описать строкой:

| Скрипт | Что делает | Вход | Выход |
|---|---|---|---|
"""
INPUT_README = """Сюда пользователь кладёт то, что у него уже есть: черновик или прошлую версию работы, расшифровку
консультации, фото листка с правками, отчёт антиплагиата, конспекты лекций, презентации, методичку,
шаблон титула из учебной системы, готовый список литературы, прошлые курсовые (для ВКР).
"""


def main():
    args = [x for x in sys.argv[1:] if not x.startswith("--")]
    dry = "--dry-run" in sys.argv
    if len(args) != 1:
        sys.exit(__doc__)
    root = os.path.abspath(args[0])
    made, skipped = [], []

    def ensure_dir(p):
        if not os.path.isdir(p):
            made.append(p + os.sep)
            if not dry:
                os.makedirs(p, exist_ok=True)

    def write_new(path, content=None, src=None):
        if os.path.exists(path):
            skipped.append(path)
            return
        made.append(path)
        if dry:
            return
        if src and os.path.basename(src) == "CLAUDE_proekta.md":
            with open(src, encoding="utf-8") as fh:          # подставить настоящий путь к скиллу
                text = fh.read().replace("<путь к скиллу>", os.path.dirname(HERE).replace(os.sep, "/"))
            with open(path, "w", encoding="utf-8", newline="\n") as fh:
                fh.write(text)
        elif src and os.path.basename(src) in BOM:
            with open(src, encoding="utf-8-sig") as fh:
                text = fh.read()
            with open(path, "w", encoding="utf-8-sig", newline="") as fh:
                fh.write(text)
        elif src:
            shutil.copyfile(src, path)
        else:
            with open(path, "w", encoding="utf-8-sig" if path.endswith(".csv") else "utf-8", newline="\n") as fh:
                fh.write(content)

    ensure_dir(root)
    for d in DIRS:
        ensure_dir(os.path.join(root, d))
    for src, dst in FILES.items():
        s = os.path.join(ASSETS, src)
        if not os.path.isfile(s):
            print(f"нет шаблона {s} — пропускаю")
            continue
        write_new(os.path.join(root, dst), src=s)
    write_new(os.path.join(root, "sources", "practical", "index.csv"), INDEX_CSV)
    write_new(os.path.join(root, "review", "СПИСОК_литературы.md"), BIB_MD)
    write_new(os.path.join(root, "tools", "README.md"), TOOLS_README)
    write_new(os.path.join(root, "input", "ПРОЧТИ.txt"), INPUT_README)

    print(("[--dry-run] было бы создано" if dry else "создано") + f": {len(made)}")
    for p in made:
        print("  +", os.path.relpath(p, root) if p != root + os.sep else p)
    if skipped:
        print(f"уже были, не трогал: {len(skipped)}")
        for p in skipped:
            print("  =", os.path.relpath(p, root))
    print("\nДальше: заполнить CLAUDE.md (анкета — references/01-start.md, в том числе тип материала)"
          " и положить файлы пользователя в input/.")
    print("Файлы, которые вашей работе не нужны (например, КАНДИДАТЫ.md или ЗНАЧЕНИЯ_слов.md"
          " при другом типе материала), можно не заполнять.")


if __name__ == "__main__":
    main()
