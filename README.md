# kursovaya-vkr

A skill for Claude that helps a student at a Russian university write or rework a term paper (курсовая) or a graduation thesis (ВКР). The student stays the author and makes every decision. Claude finds and checks sources, reads them page by page, collects material for the practical chapter, drafts text when asked, checks quotes and numbers, and formats the Word file.

The skill itself is written in Russian, because the formatting rules, the bibliography standard (GOST) and the wording of supervisors' remarks are Russian. This file is the English overview. The Russian version is [README.ru.md](README.ru.md).

## Why it exists

The skill grew out of one real term paper. The first version of that paper was written by an AI in one go. It mixed several approaches and classification principles, cut examples down to fragments, used material that had nothing to do with the topic, translated a key word with an online dictionary and relied on a term that does not exist. An AI detector flagged about half of the text, and two examiners took the paper apart at the defense.

The paper was then rebuilt under strict rules: one classification principle, one definition per term, quotes used only after reading full pages of the source, whole sentences as examples, every number counted by a script, and every edit agreed with the student in advance. After an eight-stage final check it was accepted with one minor correction. This skill collects those rules, the mistakes that led to them and the scripts that enforce them. It is not tied to the topic of that paper.

## What it can do

The skill works in four modes: a new paper, a rework after the supervisor's remarks, a graduation thesis, and a single task such as fixing the reference list. Work goes through eleven stages, from intake to the defense. At the end of each stage Claude stops and waits for the student to answer.

You can start from whatever you already have: a draft in .docx, a transcript of a consultation, a photo of the remarks sheet, examiners' comments, an anti-plagiarism or AI-detector report, lecture notes, slides, PDFs, a ready reference list, the supervisor's own articles, the university's title page template, the department's guidelines or earlier papers. Remarks become a table of "remark → action" and a revision plan that contains only what the supervisor asked for.

For sources, Claude prepares a download list with exact titles and ISBNs and points to CyberLeninka, eLIBRARY and university e-libraries. The student signs in and pays. Claude never types passwords and never gets around a paywall. Each downloaded file is checked, printed page numbers are matched to PDF pages, and scans go through OCR.

Sources are read in full pages, two or three pages on each side of the passage. References use printed page numbers only, and every direct quote goes into a file of verified quotes. One guide lists 23 ways a quote can distort what the author meant, and all of them came up in real checks.

Material for the practical chapter is selected by a single criterion. Each unit is decided only after its context has been read. Meanings and translations are taken from authoritative dictionaries; machine translation is not used. Every exclusion goes into a protocol. Counts, tables and percentages all come from one final table built by a script.

Text is plain academic Russian without the authorial «мы» ("we"). Before drafting, Claude builds a style profile from the works of the cited authors and the supervisor. While the text is being written, it carries author-year labels. At the very end a script turns them into numbered references, so the numbering cannot drift, and also checks that every source in the list is cited.

The .docx is assembled from Markdown chapters into the university template. Later edits are targeted replacements that first check how many times the phrase occurs in the file. Scripts set 0 pt spacing after paragraphs, clean the file's metadata and export a PDF through Word.

The final check runs from the bottom up: examples, translations, quotes and references, the logic of each paragraph, the supervisor's requirements, style editing, a last comparison with the PDF, and tidying the folder. Style editing uses the Humanizer skill as the last step. Every Humanizer edit is shown as "before → after", and a script confirms that numbers, references, quotes, italics and terms stayed the same.

For a graduation thesis, Claude analyzes the student's style in earlier papers and tunes Humanizer to it. It helps phrase a topic with one clear line, so the thesis does not turn into a mix of everything, and prepares questions for the meeting with the supervisor. The skill treats this meeting as mandatory.

The skill contains 14 reference guides, 12 templates for project files and 20 scripts.

## What it does not do

It does not produce a paper to hand in unread. The student reads and understands every sentence, because the student is the one who defends it.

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

Claude first asks intake questions: university, field of study, discipline, exact topic, supervisor, deadline, length, guidelines, rules on AI, what you already have and what you want to write yourself. Then it creates a project folder:

```bash
python3 -I ~/.claude/skills/kursovaya-vkr/scripts/init_project.py ~/thesis
```

On Windows, use `py -I` instead of `python3 -I`. The new folder contains `CLAUDE.md` with the project's rules, a plan, a source index, a file for verified quotes and other working files. Put your own materials into `input/`. From there Claude works stage by stage and stops whenever a decision belongs to you or your supervisor.

## Repository layout

```
kursovaya-vkr/
├── SKILL.md       hard rules, modes, stages and where to look
├── references/    14 guides: intake, supervisor's remarks, topic and structure,
│                  sources, reading and quotes, material, writing, bibliography,
│                  checks, Humanizer, docx, subagents, graduation thesis, mistakes
├── assets/        12 templates for project files
└── scripts/       20 scripts and their README
```

## License

MIT. The full text is in [LICENSE](LICENSE). You may use, change and share the skill, including in your own projects, as long as you keep the license notice.
