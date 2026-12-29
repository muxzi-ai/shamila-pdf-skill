---
name: shamela-word
description: Use the Shamila / Shamela library tools (mcp__Shamila__shamela_*) to find Arabic source texts and give results in Arabic with Malayalam translation (അറബി + മലയാളം), as a Word (.docx) file — either a new bilingual document, or by CHANGING WORDS inside the user's existing Word file (find & replace that keeps formatting, works with Arabic diacritics, optional tracked changes). Use when the user mentions Shamila/Shamela together with Malayalam, Arabic, Word, docx, "replace words", "change words", "translate terms in my document", or wants a Shamela research result as a Word file.
---

# Shamela → Arabic + Malayalam → Word

Three scripts in `scripts/` (Python 3 + `python-docx`; install with `pip install python-docx` if missing):

| Script | Does |
|---|---|
| `replace_in_docx.py` | **Change words in an existing .docx** — dump text, dry-run, replace, optional tracked changes |
| `build_docx.py` | Create a **new** bilingual Arabic/Malayalam .docx from a JSON spec |
| `scriptfmt.py` | Shared: detects Arabic/Malayalam, sets fonts, language tags, right-to-left |

## Step 1 — Get the Arabic from Shamela

Load the tools if deferred: `ToolSearch("Shamila")`. Main tools: `shamela_search` (page text;
`match:"phrase"` for exact wording), `shamela_read`, `shamela_quran`, `shamela_tafsir`,
`shamela_hadith`, `shamela_find` (book/author ids), `shamela_verify_quote`,
`shamela_get_citation` (always, `style:"full"`). For word meanings, search the dictionary books:
`shamela_list_categories` → the lexicon category (المعاجم / الغريب) → `shamela_search` with
`scope.category_ids`.

Rules from the Shamela server, kept in every output:
- Arabic quoted **verbatim** from what a tool returned; never complete a text or isnad from memory; mark cuts `…`.
- Editor footnotes (`foot`) are not the author's words → `"foot"` field, labelled حاشية المحقق.
- Cite with `shamela_get_citation`; never invent edition/publisher/editor.
- Never grade a hadith yourself.
- "Not found" means not in this library only.

## Step 2 — Malayalam

The Malayalam is **your translation**, not Shamela text. So:
- Translate faithfully and plainly; keep technical terms recognisable, e.g. നമസ്കാരം, സകാത്ത്,
  നിയ്യത്ത്, ഹദീസ്, തഫ്സീർ. Use the conventional Kerala Muslim spellings.
- Keep ﷺ as is (or write സ്വല്ലല്ലാഹു അലൈഹി വസല്ലം if the user prefers).
- Always tell the user the translation is yours and should be checked by a scholar before
  publication. New documents get a `note` block saying so.
- Use the Malayalam zero-width joiner (U+200D) / non-joiner (U+200C) correctly in chillu forms; prefer atomic chillu letters (ൻ ർ ൽ ൾ ൺ).

## Step 3a — CHANGE WORDS in the user's Word file  (`replace_in_docx.py`)

1. **Look first** (never guess what is in the file):
   ```bash
   python3 scripts/replace_in_docx.py --in input.docx --dump              # all paragraphs
   python3 scripts/replace_in_docx.py --in input.docx --dump --grep "الصلاة"
   ```
   It prints `[index location] text`. Locations are body/table/header/footer/footnote/endnote.
2. **Decide the replacements** with the user's intent + Shamela: e.g. confirm the Arabic term and
   its sense in Shamela, then write the Malayalam. Common patterns:
   - Arabic term → `അറബി (മലയാളം)` — e.g. `"الصلاة" → "الصلاة (നമസ്കാരം)"`
   - English/Malayalam term → Arabic original added — `"salah" → "നമസ്കാരം (الصلاة)"`
   - Wrong/unvocalised quotation → verbatim Shamela wording (check with `shamela_verify_quote` first)
3. **Write `map.json`** (list, applied in order):
   ```json
   [
     {"find": "الصلاة", "replace": "الصلاة (നമസ്കാരം)"},
     {"find": "salah",  "replace": "നമസ്കാരം (الصلاة)", "only_in": ["body", "table"]},
     {"find": "സ്തംഭമാണ്", "replace": "അടിസ്ഥാന സ്തംഭമാണ്", "max": 1}
   ]
   ```
   Options per rule: `whole_word` (default true), `ignore_tashkeel` (default true: `الصلاة`
   also matches `الصَّلَاةَ`), `match_case` (default false), `regex`, `only_in`, `max`, `restyle`.
   A matched vocalised word is replaced by exactly the `replace` text — include the harakat in
   `replace` if they should stay.
4. **Dry run, show the counts to the user**, then apply:
   ```bash
   python3 scripts/replace_in_docx.py --in input.docx --map map.json --dry-run
   python3 scripts/replace_in_docx.py --in input.docx --map map.json --out input-edited.docx --track
   ```
   - Use `--track` by default (Word tracked changes, author "Claude"), so the user can Accept/Reject
     each change in Word → Review. Drop it only if the user asks for a clean file.
   - Never overwrite the original; write `<name>-edited.docx` next to it.
   - Formatting (bold, size, colour, styles) of the replaced word is kept; words split across
     several formatting runs are handled. Arabic/Malayalam parts of a replacement automatically
     get the right font, language and direction.
5. Run `--dump` on the output to confirm, and report the per-rule counts. Mention any rule with 0 hits.

## Step 3b — NEW bilingual Word document  (`build_docx.py`)

Write a spec JSON (full example: `examples/spec-example.json`), then:
```bash
python3 scripts/build_docx.py --spec spec.json --out result.docx
```
Blocks: `heading`, `para`, `ayah` (﴿﴾ added), `quote`, `hadith` (`isnad` + `ar` matn),
each with `ar`, `ml`, `cite`, optional `foot`; `note`; `table`; `sources`; `page_break`.
`"layout": "side-by-side"` puts Arabic (right) and Malayalam (left) in a 2-column table;
`"stacked"` (default) puts the Malayalam under each Arabic passage.

## Fonts

Default: Arabic **Traditional Arabic**, Malayalam **Nirmala UI** (both come with Windows/Office).
Override with `--arabic-font "Amiri"` / `--malayalam-font "Manjari"` (or "Rachana", "Noto Sans
Malayalam", "Kartika") — e.g. on Mac use `--malayalam-font "Malayalam MN"` and
`--arabic-font "Geeza Pro"`.

## Check before handing over

- Optional visual check: `soffice --headless --convert-to pdf out.docx` then
  `pdftoppm -png -r 70 -f 1 -l 1 out.pdf page`, and look at it. LibreOffice substitutes
  fonts it lacks, so judge joining and order, not the exact typeface.
- If the user also wants a PDF, convert with `soffice` as above (or use the `shamela-pdf` skill).
- In the reply: what changed (counts), file path, the sources used, and the note that the
  Malayalam is your translation to be checked.
