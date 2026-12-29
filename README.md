# shamila-pdf-skill

Two Claude skills that use the **Shamila / Shamela** connector (al-Maktaba al-Shamela,
`mcp__Shamila__shamela_*` tools) to find Arabic source texts and turn them into documents.

| Skill | What it makes |
|---|---|
| [`shamela-pdf/`](shamela-pdf/) | A typeset **PDF** (Arabic right-to-left, or English) with verbatim quotations, Qur'an verses, hadith, editor's footnotes and citations |
| [`shamela-word/`](shamela-word/) | **Word (.docx)** in Arabic + Malayalam: a new bilingual document, or **changing words inside an existing Word file** (keeps formatting, ignores Arabic diacritics when matching, optional tracked changes) |

Both follow the Shamela server's rules: Arabic is quoted only as the library returned it,
citations come from `shamela_get_citation`, editor footnotes are kept apart from the author's
text, and hadith are never graded by Claude. Malayalam text is Claude's own translation and is
labelled as such; have a scholar check it before publishing.

## Install

- **Claude app (claude.ai / desktop):** zip a skill folder (e.g. `zip -r shamela-word.skill shamela-word`)
  and upload it in the skills settings.
- **Claude Code:** copy the folder into `~/.claude/skills/` (personal) or `.claude/skills/` in a project.

The Shamila connector must be connected for the research step.

## Requirements

- `shamela-pdf`: Node.js and Playwright with Chromium (`npm i -g playwright && npx playwright install chromium`).
  The Amiri font is bundled, so no network is needed to render.
- `shamela-word`: Python 3 with `python-docx` (`pip install python-docx`). LibreOffice (`soffice`) is
  optional, for previewing or converting to PDF.

## Examples

- `shamela-pdf/example.pdf` — sample PDF built from real Shamela results.
- `shamela-word/examples/` — a new bilingual document (`example-niyyah.docx` and its `spec-example.json`),
  and a word-change test: `sample-before.docx` + `map-example.json` → `sample-after-tracked.docx`.

## Quick use

```bash
# PDF from an HTML body fragment
node shamela-pdf/scripts/build_pdf.mjs --in body.html --out out.pdf --title "عنوان"

# Change words in a Word file (look first, dry run, then apply as tracked changes)
python3 shamela-word/scripts/replace_in_docx.py --in file.docx --dump
python3 shamela-word/scripts/replace_in_docx.py --in file.docx --map map.json --dry-run
python3 shamela-word/scripts/replace_in_docx.py --in file.docx --map map.json --out file-edited.docx --track

# New Arabic + Malayalam Word document
python3 shamela-word/scripts/build_docx.py --spec spec.json --out result.docx
```

## Licence

The bundled Amiri font is under the SIL Open Font License 1.1 — see
`shamela-pdf/assets/fonts/OFL.txt`.
