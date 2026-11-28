# kursovaya-vkr

A skill for Claude that helps a student at a Russian university write or rework a term paper (курсовая) or a graduation thesis (ВКР). The student stays the author and makes every decision. Claude finds and checks sources, reads them page by page, collects material for the practical chapter, drafts text when asked, checks quotes and numbers, and formats the Word file.

The skill itself is written in Russian, because the formatting rules, the bibliography standard (GOST) and the wording of supervisors' remarks are Russian. This file is the English overview. The Russian version is [README.ru.md](README.ru.md).

## Why it exists

The skill grew out of one real term paper. The first version of that paper was written by an AI in one go. It mixed several approaches and classification principles, cut examples down to fragments, used material that had nothing to do with the topic, translated a key word with an online dictionary and relied on a term that does not exist. An AI detector flagged about half of the text, and two examiners took the paper apart at the defense.

The paper was then rebuilt under strict rules: one classification principle, one definition per term, quotes used only after reading full pages of the source, whole sentences as examples, every number counted by a script, and every edit agreed with the student in advance. After an eight-stage final check it was accepted with one minor correction. This skill collects those rules, the mistakes that led to them and the scripts that enforce them. It is not tied to the topic of that paper.

## What it can do

The skill works in four modes: a new paper, a rework after the supervisor's remarks, a graduation thesis, and a single task such as fixing the reference list. Work goes through eleven stages, from intake to the defense. At the end of each stage Claude stops and waits for the student to answer.

The skill works for any field of study. At intake the student picks the type of material in the practical part: texts, financial statements and calculations, laws and court practice, a survey or test, a lab experiment, software or hardware development, or archival documents. The type decides how material is collected, which record cards the working files use, how material is presented in the text and what the final check looks at. An economics student checks the statements and has every indicator recalculated a second time. A law student takes all laws in the version valid on one date and cites case details only from documents on file. A psychology student works with anonymized data and names the statistical test. A programming student links every requirement to a test.

You can start from whatever you already have: a draft in .docx, a transcript of a consultation, a photo of the remarks sheet, examiners' comments, an anti-plagiarism or AI-detector report, lecture notes, slides, PDFs, a ready reference list, the supervisor's own articles, the university's title page template, the department's guidelines or earlier papers. Remarks become a table of "remark → action" and a revision plan that contains only what the supervisor asked for.

For sources, Claude prepares a download list with exact titles and ISBNs and points to CyberLeninka, eLIBRARY and university e-libraries. The student signs in and pays. Claude never types passwords and never gets around a paywall. Each downloaded file is checked, printed page numbers are matched to PDF pages, and scans go through OCR.

Sources are read in full pages, two or three pages on each side of the passage. How a reference marks the place depends on the source: a printed page for books and articles, an article and version for a law, a case number for a court decision, a sheet for an archival file. A PDF page number is never used. Every direct quote goes into a file of verified quotes. One guide lists 23 ways a quote can distort what the author meant, and all of them came up in real checks.

Material for the practical chapter is collected by a procedure written down before the work starts. Each unit is decided only after its context has been read. Meanings of terms, translations, standard values and scoring keys come from authoritative sources with the exact place; machine translation is not used. Every exclusion goes into a protocol. Counts, tables and percentages all come from one final table built by a script. Every number in the text is listed in a registry that says where it came from and who recalculated it, and a script finds numbers in a chapter that are missing from the registry.

Text is plain academic Russian without the authorial «мы» ("we"). Before drafting, Claude builds a style profile from the works of the cited authors and the supervisor. While the text is being written, it carries author-year labels. At the very end a script turns them into numbered references, so the numbering cannot drift, and also checks that every source in the list is cited.

The .docx is assembled from Markdown chapters into the university template. Later edits are targeted replacements that first check how many times the phrase occurs in the file. The build also handles code listings, numbered formula lines, subscripts and superscripts, and page numbers. Complex formulas and footnotes are added in Word after the build. Other scripts set paragraph spacing to the guidelines, clean the file's metadata and export a PDF through Word, and before submission the paper goes through a formatting checklist.

The final check runs from the bottom up: material in the text, a second accuracy pass (translations, calculations and statistics, versions of laws or a test run, depending on the material), quotes and references, the logic of each paragraph, the supervisor's requirements, style editing, a formatting check with a last comparison against the PDF, and tidying the folder. Style editing uses the Humanizer skill as the last step. Every Humanizer edit is shown as "before → after", and a script confirms that numbers, references, quotes, italics and terms stayed the same.

For a graduation thesis, Claude analyzes the student's style in earlier papers and tunes Humanizer to it. It helps phrase a topic with one clear line, so the thesis does not turn into a mix of everything, and prepares questions for the meeting with the supervisor. The skill treats this meeting as mandatory. A master's thesis adds scientific novelty, statements for the defense and publications; an engineering diploma project adds drawings and a formatting review. For the defense, the student prepares a talk, slides and answers to the supervisor's and reviewer's reports.

The skill contains 15 reference guides, 13 templates for project files and 21 scripts.

## What it does not do

It does not produce a paper to hand in unread. The student reads and understands every sentence, because the student is the one who defends it.

It does not run surveys, experiments or measurements, does not visit archives, and does not invent data, answers, case details or protocol numbers. Data about research participants enters the project only in anonymized form.

It makes no promises about AI detectors. In this skill Humanizer is a style edit: it removes repetition, stock phrases and stitched-together sentences, which supervisors criticize even without any detector.

Check your university's rules on AI use before you start. The skill asks about them at intake and writes them into the project's rules.

## Installation

For Claude Code (terminal, desktop app, IDE extensions), clone the repository and copy the skill folder into your personal skills folder:

```bash
git clone https://github.com/slipfanps/kursovaya-vkr-skill.git
cp -r kursovaya-vkr-skill/kursovaya-vkr ~/.claude/skills/
```

On Windows, in PowerShell:

```powershell
git clone https://github.com/slipfanps/kursovaya-vkr-skill.git
Copy-Item -Recurse kursovaya-vkr-skill\kursovaya-vkr "$env:USERPROFILE\.claude\skills\"
```

To use the skill in one project only, copy the folder into `.claude/skills/` inside that project.

In Claude apps that accept uploaded skills, download `kursovaya-vkr.skill` from the Releases page. It is a zip archive with the same folder.

The scripts need Python 3 and four packages:

```bash
pip install pypdf python-docx lxml pillow
```

OCR and Word automation (`ocr_images.ps1`, `render_pdf_pages.ps1`, `word_tools.ps1`) run only on Windows. The style pass works best with the Humanizer skill installed. Without it, Claude follows the same procedure from `references/10-humanizer.md`.

## How to use it

Talk to Claude about your paper. The skill switches on when you mention a term paper, a ВКР, the supervisor's remarks, a reference list, GOST formatting, a title page, a defense or an AI detector. Examples of first messages:

- «Помоги доработать курсовую по замечаниям преподавателя. Вот текст и расшифровка консультации.» (Help me rework my term paper after the supervisor's remarks. Here is the text and a transcript of the consultation.)
- «Проверь цитаты и список литературы в первой главе.» (Check the quotes and the reference list in chapter one.)
- «Начинаю ВКР по теме своей курсовой. Вот две прошлые работы.» (I am starting a graduation thesis on the topic of my term paper. Here are two earlier papers.)
- «Пишу ВКР по анализу финансового состояния предприятия. Вот отчётность за три года и методичка.» (I am writing a thesis on a company's financial condition. Here are three years of financial statements and the department's guidelines.)

Claude first asks intake questions: university, field of study, discipline, exact topic, supervisor, deadline, length, guidelines, rules on AI, what you already have and what you want to write yourself. Then it creates a project folder:

```bash
python3 -I ~/.claude/skills/kursovaya-vkr/scripts/init_project.py ~/thesis
```

On Windows, use `py -I` instead of `python3 -I`. The new folder contains `CLAUDE.md` with the project's rules, a plan, a source index, a file for verified quotes and other working files. Put your own materials into `input/`. From there Claude works stage by stage and stops whenever a decision belongs to you or your supervisor.

## Repository layout

```
kursovaya-vkr/
├── SKILL.md       hard rules, modes, stages and where to look
├── references/    15 guides: intake, supervisor's remarks, topic and structure,
│                  sources, reading and quotes, material, writing, bibliography,
│                  checks, Humanizer, docx, subagents, graduation thesis, mistakes,
│                  material by type
├── assets/        13 templates for project files
└── scripts/       21 scripts and their README
```

## License

MIT. The full text is in [LICENSE](LICENSE). You may use, change and share the skill, including in your own projects, as long as you keep the license notice.
