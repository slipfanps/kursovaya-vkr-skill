# Скрипты скилла

Python 3 с пакетами `pypdf`, `python-docx`, `lxml`, `Pillow` (`py -m pip install pypdf python-docx lxml pillow`).
На Windows запускать `py -I скрипт.py`, на других системах — `python3 -I скрипт.py`. Скрипты PowerShell —
только Windows: `powershell -NoProfile -ExecutionPolicy Bypass -File скрипт.ps1 …`.

Примеры в таблице запускаются из папки `scripts/`. Из папки проекта писать полный путь:
`py -I <скилл>/scripts/<скрипт>` (путь к скиллу записан в `CLAUDE.md` проекта).

Общие правила всех скриптов:
- исходные файлы только читаются, результат пишется в **новый** файл;
- скрипты **достают и считают**, но не принимают решений о материале: решение — после чтения;
- перед записью в docx Word с этим файлом должен быть закрыт.

| Скрипт | Что делает | Пример |
|---|---|---|
| `init_project.py` | создаёт папку проекта и рабочие файлы из `assets/` (ничего не перезаписывает) | `py -I init_project.py "D:\Курсовая"` |
| `read_pdf.py` | есть ли текстовый слой; страница PDF; печатные страницы по offset; поиск фразы с соседними страницами (переносы и разрывы слов склеиваются) | `py -I read_pdf.py книга.pdf --offset 12 --find "узуальн" --span 2` |
| `render_pdf_pages.ps1` | страницы PDF → PNG (Windows), чтобы посмотреть скан глазами | `… -File render_pdf_pages.ps1 -Src "C:\b.pdf" -Prefix b -Pages "15,16" -OutDir "C:\tmp"` |
| `ocr_images.ps1` | распознать PNG/JPG из папки встроенным OCR Windows (язык должен быть установлен) | `… -File ocr_images.ps1 -InDir C:\tmp -OutDir C:\ocr -Lang ru-RU` |
| `extract_strips.py` | PDF-«скриншот» страницы сайта → куски PNG для OCR | `py -I extract_strips.py pdf_папка png_папка` |
| `check_saved_article.py` | проверить сохранённые статьи: текст, число слов, контрольное слово, конец, пейволл, битые буквы; при желании выгрузить в txt | `py -I check_saved_article.py папка --must "Inflation" --end "Quelle:" --to-txt txt` |
| `find_sentence.py` | целое предложение с нужным словом из локального текста + соседние, номер абзаца и предложения | `py -I find_sentence.py sources/practical/07.txt "Motor" --context 1 --lang de` |
| `docx_dump.py` | текст docx по абзацам со стилем, интервалами, выравниванием; таблицы; сводка оформления | `py -I docx_dump.py работа.docx dump.txt` |
| `docx_compare.py` | что изменилось между двумя docx (абзацы и ячейки таблиц) | `py -I docx_compare.py v1.docx v2.docx` |
| `docx_replace.py` | точечная замена фраз в docx по списку с проверкой числа вхождений, снятием курсива и сменой языка | `py -I docx_replace.py итог.docx итог2.docx edits.json --dry-run` |
| `docx_spacing.py` | интервал после абзаца 0 пт и записи списка литературы по левому краю | `py -I docx_spacing.py в.docx из.docx --from "ВВЕДЕНИЕ"` |
| `docx_meta.py` | показать и почистить метаданные: автор, «кем сохранено», время правки, осиротевшие картинки | `py -I docx_meta.py итог.docx --show` |
| `word_tools.ps1` | статистика Word (страницы, слова) и экспорт в PDF через COM — **сначала закрыть Word** | `… -File word_tools.ps1 -Doc "C:\р.docx" -Stats -Pdf "C:\р.pdf"` |
| `md_to_docx.py` | собрать docx из md-файлов глав, в том числе в шаблон кафедры с титулом; `--replace-between A B` — заменить один раздел готовой работы, не трогая остальное | `py -I md_to_docx.py --template шаблон.docx --keep-until "ВВЕДЕНИЕ" --toc --out р.docx *.md` |
| `cite_numbers.py` | метки `[Автор год, с. N]` → номера по списку литературы; проверка «все процитированы», «Там же», неизвестные метки | `py -I cite_numbers.py --bib список.md --check глава*.md` |
| `style_profile.py` | паспорт стиля: длина предложений и абзацев, знаки на 1000 слов, «мы», связки, вводные фразы, формат ссылок | `py -I style_profile.py статьи/ --out паспорт.md --label "руководитель"` |
| `style_check.py` | проверка своего текста: «мы», канцелярит, штампы ИИ, «Там же», голые номера, > 1 ссылки в предложении, > 2 авторов в абзаце, длинные предложения, одинаковые начала, повторы | `py -I style_check.py глава2.md` |
| `apply_edits.py` | применить правки «было → стало» (JSON) к md/txt; если хоть одна не сошлась — ничего не пишет; отчёт для согласования | `py -I apply_edits.py H1.json --out-dir out --report было_стало.md` |
| `guard_check.py` | сверить две версии (md/txt/docx): числа, ссылки, цитаты, курсив, отсылки «см.», латиница, термины не изменились; новых «мы» нет | `py -I guard_check.py старый.md новый.md --terms термины.txt` |
| `textio.py` | общий модуль чтения md/txt/docx по абзацам (для других скриптов) | — |

Типичные связки:
- **скачали статьи** → `check_saved_article.py` → (если картинки) `extract_strips.py` → `ocr_images.ps1` → глазами;
- **новый источник** → `read_pdf.py --info` → `--pdfpage N` (найти колонтитул, offset в индекс) → `--pages`;
- **пример для текста** → `find_sentence.py` → прочитать весь текст → решение;
- **кусок текста написан** → `style_check.py` → самопроверка → согласование;
- **Humanizer** → JSON правок → `apply_edits.py` → `guard_check.py` → чтение каждой правки → согласование;
- **сборка** → `cite_numbers.py --apply` → `md_to_docx.py` → `docx_spacing.py` → `word_tools.ps1 -Pdf` → глазами;
- **правка итогового файла** → `docx_replace.py --dry-run` → без `--dry-run` → `docx_compare.py` → PDF;
- **сдача** → `docx_meta.py --show` → `docx_meta.py … --author … --drop-orphans` → `docx_compare.py` → PDF.
