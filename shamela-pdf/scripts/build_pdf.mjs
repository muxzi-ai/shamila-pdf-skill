#!/usr/bin/env node
// Build a print-ready PDF (Arabic RTL or English LTR) from an HTML body fragment.
//
// Usage:
//   node build_pdf.mjs --in body.html --out report.pdf \
//        [--title "عنوان"] [--subtitle "..."] [--dir rtl|ltr] [--lang ar|en] \
//        [--size A4|Letter] [--html-out preview.html]
//
// The fragment may use the classes documented in SKILL.md
// (.quote, .ayah, .hadith, .cite, .note, .sources, .toc ...).
// Fonts (Amiri) are embedded from ../assets/fonts, so no network is needed.

import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, resolve, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const here = dirname(fileURLToPath(import.meta.url));
const fontsDir = resolve(here, '..', 'assets', 'fonts');

function arg(name, def) {
  const i = process.argv.indexOf(`--${name}`);
  return i > -1 && process.argv[i + 1] ? process.argv[i + 1] : def;
}

const inPath = arg('in');
const outPath = arg('out', 'output.pdf');
if (!inPath) {
  console.error('Missing --in <body.html>');
  process.exit(1);
}
const dir = arg('dir', 'rtl');
const lang = arg('lang', dir === 'rtl' ? 'ar' : 'en');
const title = arg('title', '');
const subtitle = arg('subtitle', '');
const size = arg('size', 'A4');
const htmlOut = arg('html-out');

const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const font = (f) => pathToFileURL(join(fontsDir, f)).href;
const body = readFileSync(inPath, 'utf8');

const html = `<!DOCTYPE html>
<html lang="${lang}" dir="${dir}">
<head>
<meta charset="utf-8">
<title>${esc(title)}</title>
<style>
@font-face { font-family: 'Amiri'; font-weight: 400; src: url('${font('amiri-arabic-400-normal.woff2')}') format('woff2'); unicode-range: U+0600-06FF, U+0750-077F, U+08A0-08FF, U+FB50-FDFF, U+FE70-FEFF, U+200C-200F; }
@font-face { font-family: 'Amiri'; font-weight: 700; src: url('${font('amiri-arabic-700-normal.woff2')}') format('woff2'); unicode-range: U+0600-06FF, U+0750-077F, U+08A0-08FF, U+FB50-FDFF, U+FE70-FEFF, U+200C-200F; }
@font-face { font-family: 'Amiri'; font-weight: 400; src: url('${font('amiri-latin-400-normal.woff2')}') format('woff2'); unicode-range: U+0000-024F, U+2000-206F, U+20AC; }
@font-face { font-family: 'Amiri'; font-weight: 700; src: url('${font('amiri-latin-700-normal.woff2')}') format('woff2'); unicode-range: U+0000-024F, U+2000-206F, U+20AC; }

:root { --ink: #1d1d1b; --muted: #6b6457; --accent: #7a4b1e; --rule: #d9cfbf; --paper-tint: #faf6ef; }
* { box-sizing: border-box; }
html { font-size: ${lang === 'ar' ? '15pt' : '12pt'}; }
body { font-family: 'Amiri', 'Times New Roman', serif; color: var(--ink); line-height: 1.85; margin: 0; text-align: justify; }
p { margin: 0 0 0.7em; }

.cover { text-align: center; border-bottom: 2px solid var(--accent); padding-bottom: 0.6em; margin-bottom: 1.2em; }
.cover h1 { font-size: 2em; margin: 0.2em 0; color: var(--accent); }
.cover .subtitle { color: var(--muted); font-size: 1.05em; }

h1, h2, h3 { color: var(--accent); line-height: 1.4; break-after: avoid; }
h2 { font-size: 1.45em; border-bottom: 1px solid var(--rule); padding-bottom: 0.15em; margin: 1.2em 0 0.5em; }
h3 { font-size: 1.2em; margin: 1em 0 0.4em; }

/* Verbatim quotation from a Shamela page */
.quote { background: var(--paper-tint); border-inline-start: 4px solid var(--accent); padding: 0.6em 0.9em; margin: 0.8em 0; break-inside: avoid; }
.quote .cite, .ayah .cite, .hadith .cite { display: block; font-size: 0.8em; color: var(--muted); margin-top: 0.35em; text-align: end; }

/* Qur'an verse */
.ayah { text-align: center; font-size: 1.2em; margin: 0.9em 0; padding: 0.5em; border-top: 1px solid var(--rule); border-bottom: 1px solid var(--rule); break-inside: avoid; }
.ayah .text::before { content: '\\FD3F '; color: var(--accent); }
.ayah .text::after  { content: ' \\FD3E'; color: var(--accent); }
.ayah .cite { text-align: center; }

/* Hadith text */
.hadith { border: 1px solid var(--rule); border-radius: 6px; padding: 0.6em 0.9em; margin: 0.8em 0; break-inside: avoid; }
.hadith .isnad { color: var(--muted); font-size: 0.9em; }

/* Editor's footnote (foot) — never the author's words */
.foot { font-size: 0.82em; color: var(--muted); border-top: 1px dashed var(--rule); padding-top: 0.3em; margin-top: 0.3em; }
.foot::before { content: '${lang === 'ar' ? 'حاشية المحقق: ' : "Editor's note: "}'; font-weight: 700; }

/* Your own analysis, clearly labelled as such */
.note { background: #eef3f7; border-inline-start: 4px solid #4a6b8a; padding: 0.5em 0.9em; margin: 0.8em 0; font-size: 0.95em; }
.note::before { content: '${lang === 'ar' ? 'تعليق: ' : 'Comment: '}'; font-weight: 700; color: #4a6b8a; }

.sources { font-size: 0.85em; text-align: start; }
.sources li { margin-bottom: 0.35em; }
.toc ol { padding-inline-start: 1.2em; }
table { border-collapse: collapse; width: 100%; margin: 0.8em 0; font-size: 0.9em; }
th, td { border: 1px solid var(--rule); padding: 0.3em 0.5em; text-align: start; }
th { background: var(--paper-tint); }
.latin { direction: ltr; unicode-bidi: isolate; }
.page-break { break-after: page; }
</style>
</head>
<body>
${title ? `<header class="cover"><h1>${esc(title)}</h1>${subtitle ? `<div class="subtitle">${esc(subtitle)}</div>` : ''}</header>` : ''}
${body}
</body>
</html>`;

if (htmlOut) writeFileSync(htmlOut, html);

let chromium;
try {
  ({ chromium } = require('playwright'));
} catch {
  console.error('Playwright not found. Install with: npm i -g playwright && npx playwright install chromium');
  process.exit(1);
}

const tmpHtml = resolve(dirname(resolve(outPath)), `.shamela-pdf-${process.pid}.html`);
writeFileSync(tmpHtml, html);
const browser = await chromium.launch();
try {
  const page = await browser.newPage();
  await page.goto(pathToFileURL(tmpHtml).href, { waitUntil: 'load' });
  await page.evaluate(() => document.fonts.ready);
  const footer = `<div style="width:100%;font-size:9px;color:#6b6457;text-align:center;font-family:serif;"><span class="pageNumber"></span> / <span class="totalPages"></span></div>`;
  await page.pdf({
    path: outPath,
    format: size,
    printBackground: true,
    displayHeaderFooter: true,
    headerTemplate: '<div></div>',
    footerTemplate: footer,
    margin: { top: '18mm', bottom: '20mm', left: '18mm', right: '18mm' },
  });
  console.log(`PDF written: ${resolve(outPath)}`);
} finally {
  await browser.close();
  try { (await import('node:fs')).unlinkSync(tmpHtml); } catch {}
}
