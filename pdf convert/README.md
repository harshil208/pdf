# Oneshot-pdf v2 — Intelligent Document Assistant (Chrome extension)

A privacy-first alternative to iLovePDF-style websites: every operation runs
**on your device**, offline, with **no uploads, no accounts, no limits, no
watermarks** — and the whole workflow runs in a **single pass**.

## What it does

**Plain-English commands** — type the workflow, get the pipeline:
> "Convert this scanned PDF to editable Word, compress it, translate it to
> Hindi, and protect it with password: mypass123"
→ builds `OCR → PDF→Word → Compress → Translate (hi) → Password protect`.
Parsed by local rules, refined by Chrome's built-in on-device AI when present.

**Document intelligence** — on upload, the file is classified (resume, invoice,
contract, research paper, scanned doc) using local heuristics plus Chrome's
on-device Prompt API when available, and one-click relevant actions are suggested.

**Operations** (chainable, bulk across all loaded files):
- AI-enhanced OCR — bundled Tesseract WASM engine + English model, fully local;
  runs automatically when a step needs text and the PDF has no text layer
- PDF → editable Word (.docx) — paragraphs and page breaks preserved
  (complex columns/tables are flattened — stated honestly in the UI)
- Translate — Chrome's built-in on-device Translator API (Chrome 138+),
  output as Unicode .docx so Hindi/Tamil/Arabic etc. render correctly
- Summarize — Chrome's on-device Summarizer API, with a pure-local extractive
  fallback that always works offline
- Merge, split, extract pages, remove pages, rotate
- Compress / re-save, text watermark, page numbers
- Password protect (real PDF encryption — verified openable with the password)
- Remove metadata (author, title, dates… — for sharing resumes/contracts)
- Extract text (.txt)

**Natural-language search across documents** — ask "which invoice mentions late
payment fees" and get ranked files with highlighted snippets, all in-memory.

**Workflow automation** — save any pipeline as a named preset (stored in
`chrome.storage`) and re-run it in one click.

**Storage** — "Save all results to a folder" writes outputs anywhere you pick.
Point it at a synced Google Drive / OneDrive / Dropbox folder and your sync
client handles the cloud copy — the extension itself never talks to any server.

## Install (unpacked)
1. Open `chrome://extensions`
2. Enable **Developer mode**
3. **Load unpacked** → select this folder
4. Click the toolbar icon — the app opens in a full tab

## On-device AI notes
Translate / Summarize / smart parsing use Chrome's built-in AI (Gemini Nano),
available in Chrome 138+ on capable devices; language packs download once from
Chrome itself, then run locally. Everything has a no-AI fallback except
translation (there is deliberately **no cloud fallback** — privacy first).

## Honest limits
- Word conversion preserves text and page structure, not pixel-perfect layout.
- Compression is structural; scanned/image PDFs won't shrink much.
- OCR ships with English; drop more `.traineddata` files into `vendor/tessdata/`
  (from tesseract-ocr/tessdata_fast) to add languages.
- E-signatures (drawing/certificates) are not included in this version.

Built on pdf-lib (+encrypt fork), pdf.js, Tesseract.js, fflate — all MIT/Apache,
bundled locally as Manifest V3 requires.
