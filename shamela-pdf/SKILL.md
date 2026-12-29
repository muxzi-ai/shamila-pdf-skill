---
name: shamela-pdf
description: Research a topic, book, verse or hadith in al-Maktaba al-Shamela (the Shamila/Shamela MCP tools, mcp__Shamila__shamela_*) and deliver the result as a properly typeset Arabic (RTL) or English PDF with verbatim quotations and citations. Use whenever the user asks to "make a PDF" / "export" / "write up" / "print" anything from Shamela or Shamila, wants a research booklet, handout, risala, or report of Islamic texts (Qur'an, tafsir, hadith, fiqh) as a PDF, or asks for Shamela search results in a document.
---

# Shamela → PDF

Two stages: **(1) gather text from Shamela with its MCP tools**, **(2) render it to PDF** with
`scripts/build_pdf.mjs` (Chromium via Playwright, embedded Amiri font, so Arabic shaping,
diacritics and RTL are correct — do NOT use reportlab/fpdf, they break Arabic letter joining).

## Stage 1 — Research with the Shamela tools

Load the tools first if deferred: `ToolSearch("Shamila")`.

| Need | Tool |
|---|---|
| Find a book/author id | `shamela_find` |
| Search page text for a topic/wording | `shamela_search` (`match: "phrase"` for fixed wording) |
| Read pages / a chapter | `shamela_read` (`page_id`+`count`, or `title_id`) |
| Table of contents | `shamela_get_toc` |
| Qur'an verse | `shamela_quran` (`surah`+`aya`[+`aya_to`]) |
| Tafsir of a verse | `shamela_tafsir` |
| Where a hadith appears | `shamela_hadith` |
| How much each madhhab says | `shamela_research_scope` |
| Agreement / disagreement statements | `shamela_scan_consensus` |
| Check a quote | `shamela_verify_quote` |
| **Citation for every quote** | `shamela_get_citation` (`style: "full"`, batch up to 20) |

Non-negotiable rules (from the Shamela server — they go into the PDF too):
- Quote **only** text a tool returned, verbatim. Never complete a text or isnad from memory.
  Mark cuts with `…`. Search snippets are excerpts — `shamela_read` the page if you need the full passage.
- `foot` (الحاشية) is the **editor's** words, not the author's → put it in `.foot`, never in the quote.
- Cite with `shamela_get_citation`. Never invent edition, publisher or editor. `page_id` is Shamela's
  internal id; the citation tool gives the printed volume/page.
- Never grade a hadith yourself; only quote a grading that appears in returned text, attributed.
- "No results" means *not in this library*, not "not in the tradition".
- Your own summaries/analysis go in `.note` blocks so the reader can tell them from source text.

## Stage 2 — Write the body HTML

Write an HTML **fragment** (no `<html>`/`<head>`) to a file, e.g. `body.html`. Use these classes
(see `assets/example-body.html` for a complete sample):

```html
<h2>Section heading</h2>
<p>Ordinary prose.</p>

<div class="ayah"><span class="text">VERSE TEXT</span>
  <span class="cite">[البقرة: ٢٥٥]</span></div>          <!-- brackets ﴿ ﴾ are added automatically -->

<div class="quote">VERBATIM BOOK TEXT
  <span class="cite">CITATION FROM shamela_get_citation</span></div>

<div class="hadith"><span class="isnad">ISNAD…</span> «MATN»
  <span class="cite">CITATION</span>
  <div class="foot">EDITOR'S FOOTNOTE (takhrij etc.)</div></div>

<div class="note">Your own comment / summary (labelled تعليق / Comment).</div>

<table>…</table>                                           <!-- e.g. research_scope results -->
<div class="page-break"></div>

<h2>المصادر</h2>
<ol class="sources"><li>CITATION <span class="latin">https://shamela.ws/book/ID/PAGE</span></li></ol>
```

Escape `<`, `>` and `&` in source text. Wrap Latin runs inside Arabic text (URLs, ids) in
`<span class="latin">` so bidi ordering stays correct.

## Stage 3 — Build the PDF

```bash
node <skill-dir>/scripts/build_pdf.mjs \
  --in body.html --out "/path/output.pdf" \
  --title "عنوان الرسالة" --subtitle "نصوص من المكتبة الشاملة" \
  [--dir rtl|ltr] [--lang ar|en] [--size A4|Letter] [--html-out preview.html]
```

- Default is Arabic RTL. For an English report with Arabic quotations use `--dir ltr --lang en`
  (Arabic inside still shapes correctly; add `dir="rtl"` on Arabic blocks).
- Requires Node and Playwright with Chromium (`require('playwright')`). If missing:
  `npm i -g playwright && npx playwright install chromium`.
- Page numbers are added in the footer automatically.

## Stage 4 — Check, then deliver

1. Render page 1 to an image and look at it (`pdftoppm -png -r 70 -f 1 -l 1 out.pdf p`), check
   letters join, diacritics sit correctly, and verse brackets/citations are in place.
2. Save the PDF where the user can open it and send it to them.
3. In your reply, list the sources used and flag anything that was a snippet, unverified,
   or not found in the library.

## Typical document shapes

- **Topic booklet**: intro `.note` → `shamela_research_scope` table → sections per school/era with
  `.quote`s → sources.
- **Verse study**: `.ayah` → tafsir excerpts per mufassir (`shamela_tafsir`), each a `.quote` with citation.
- **Hadith dossier**: `.hadith` from each collection `shamela_hadith` returned, editor takhrij in `.foot`.
- **Chapter export**: `shamela_get_toc` → `shamela_read(title_id)` → one `.quote` per page, with
  page citations; split long chapters with `.page-break`.
