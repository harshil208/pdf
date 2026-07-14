/* convert.js — Office → PDF converters (100% on-device, no server)
   Uses: pdf-lib (already loaded) + fflate (already loaded) + DOMParser (browser built-in)
   Supports: .docx → PDF · .xlsx → PDF · .pptx → PDF
*/
"use strict";

/* ══════════════════════════════════════════════════════════════
   SHARED: TEXT PAINTER (handles word-wrap + page overflow)
══════════════════════════════════════════════════════════════ */
class TextPainter {
  constructor(pdfDoc, opts = {}) {
    this.pdfDoc   = pdfDoc;
    this.pageW    = opts.pageW    ?? 595.28;
    this.pageH    = opts.pageH    ?? 841.89;
    this.marginX  = opts.marginX  ?? 56;
    this.marginTop= opts.marginTop ?? 56;
    this.marginBot= opts.marginBot ?? 48;
    this.contentW = this.pageW - this.marginX * 2;
    this.page     = null;
    this.y        = 0;
    this._addPage();
  }

  _addPage() {
    this.page = this.pdfDoc.addPage([this.pageW, this.pageH]);
    this.y = this.pageH - this.marginTop;
  }

  _ensureSpace(needed) {
    if (this.y - needed < this.marginBot) this._addPage();
  }

  /* draw a single wrapped paragraph */
  drawPara(text, { font, size, color, indent = 0, spaceBefore = 0, spaceAfter = 4, lineHeight = 1.35 } = {}) {
    if (!text.trim()) { this.y -= spaceAfter; return; }
    this._ensureSpace(size * lineHeight + spaceBefore);
    this.y -= spaceBefore;

    const maxW  = this.contentW - indent;
    const words = text.split(/\s+/).filter(Boolean);
    let   line  = "";

    for (const word of words) {
      const tryLine = line ? `${line} ${word}` : word;
      if (font.widthOfTextAtSize(tryLine, size) > maxW && line) {
        this._ensureSpace(size * lineHeight);
        this.page.drawText(line, { x: this.marginX + indent, y: this.y, size, font, color });
        this.y -= size * lineHeight;
        line = word;
      } else {
        line = tryLine;
      }
    }
    if (line) {
      this._ensureSpace(size * lineHeight);
      this.page.drawText(line, { x: this.marginX + indent, y: this.y, size, font, color });
      this.y -= size * lineHeight;
    }
    this.y -= spaceAfter;
  }

  /* draw a horizontal rule */
  drawRule(thickness = 0.5) {
    this._ensureSpace(10);
    this.page.drawLine({
      start: { x: this.marginX, y: this.y },
      end:   { x: this.pageW - this.marginX, y: this.y },
      thickness, color: PDFLib.rgb(0.75, 0.75, 0.75),
    });
    this.y -= 8;
  }

  newPage() { this._addPage(); }
}

/* ══════════════════════════════════════════════════════════════
   DOCX → PDF
══════════════════════════════════════════════════════════════ */
window.docxToPdf = async function docxToPdf(bytes) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;

  /* 1 — unzip */
  let files;
  try { files = fflate.unzipSync(bytes); }
  catch { throw new Error("Not a valid .docx — could not unzip."); }
  if (!files["word/document.xml"]) throw new Error("Not a valid .docx — missing document.xml.");

  /* 2 — parse document.xml */
  const xmlStr = new TextDecoder().decode(files["word/document.xml"]);
  const xmlDoc = new DOMParser().parseFromString(xmlStr, "application/xml");
  const WNS    = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  /* collect paragraph objects */
  const paras = [];
  for (const p of xmlDoc.getElementsByTagNameNS(WNS, "p")) {
    const styleEl  = p.getElementsByTagNameNS(WNS, "pStyle")[0];
    const styleName= (styleEl?.getAttribute("w:val") || "").toLowerCase();
    const runs     = [...p.getElementsByTagNameNS(WNS, "r")];
    const bold     = runs.some(r => r.getElementsByTagNameNS(WNS, "b").length > 0);
    const text     = [...p.getElementsByTagNameNS(WNS, "t")].map(t => t.textContent).join("");

    /* page break <w:br w:type="page"> */
    const hasPgBr  = p.getElementsByTagNameNS(WNS, "br").length > 0 &&
                     [...p.getElementsByTagNameNS(WNS, "br")].some(b => b.getAttribute("w:type") === "page");

    if (hasPgBr) { paras.push({ kind: "pagebreak" }); continue; }
    if (!text.trim()) { paras.push({ kind: "space" }); continue; }

    let kind = "body";
    if (/^heading1|^title$/i.test(styleName)) kind = "h1";
    else if (/^heading2$/i.test(styleName))   kind = "h2";
    else if (/^heading[3-9]$/i.test(styleName)) kind = "h3";
    else if (bold && text.length < 120)        kind = "h3"; // inferred bold heading

    paras.push({ kind, text });
  }

  /* 3 — build PDF */
  const pdfDoc = await PDFDocument.create();
  const regular  = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const bold     = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const painter  = new TextPainter(pdfDoc);

  const BLUE = rgb(0.18, 0.45, 0.71);
  const BLACK = rgb(0.08, 0.08, 0.08);
  const GREY  = rgb(0.35, 0.35, 0.35);

  for (const p of paras) {
    switch (p.kind) {
      case "pagebreak": painter.newPage(); break;
      case "space":     painter.y -= 6;   break;
      case "h1":
        painter.drawRule();
        painter.drawPara(p.text, { font: bold,    size: 18, color: BLUE,  spaceBefore: 14, spaceAfter: 8 });
        break;
      case "h2":
        painter.drawPara(p.text, { font: bold,    size: 14, color: BLUE,  spaceBefore: 10, spaceAfter: 5 });
        break;
      case "h3":
        painter.drawPara(p.text, { font: bold,    size: 12, color: GREY,  spaceBefore: 8,  spaceAfter: 3 });
        break;
      default:
        painter.drawPara(p.text, { font: regular, size: 11, color: BLACK, spaceBefore: 2,  spaceAfter: 5 });
    }
  }

  pdfDoc.setTitle("Converted from Word");
  pdfDoc.setCreator("Oneshot-pdf");
  return await pdfDoc.save({ useObjectStreams: true });
};

/* ══════════════════════════════════════════════════════════════
   XLSX → PDF
══════════════════════════════════════════════════════════════ */
window.xlsxToPdf = async function xlsxToPdf(bytes) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;

  let files;
  try { files = fflate.unzipSync(bytes); }
  catch { throw new Error("Not a valid .xlsx — could not unzip."); }
  if (!files["xl/workbook.xml"]) throw new Error("Not a valid .xlsx — missing workbook.xml.");

  /* shared strings */
  const sharedStr = [];
  if (files["xl/sharedStrings.xml"]) {
    const ssXml = new TextDecoder().decode(files["xl/sharedStrings.xml"]);
    const ssDoc = new DOMParser().parseFromString(ssXml, "application/xml");
    for (const si of ssDoc.getElementsByTagName("si"))
      sharedStr.push([...si.getElementsByTagName("t")].map(t => t.textContent).join(""));
  }

  /* sheet list */
  const wbXml = new TextDecoder().decode(files["xl/workbook.xml"]);
  const wbDoc = new DOMParser().parseFromString(wbXml, "application/xml");
  const sheetEls = [...wbDoc.getElementsByTagName("sheet")];

  /* parse each sheet */
  const sheets = [];
  for (let i = 0; i < sheetEls.length; i++) {
    const sName = sheetEls[i].getAttribute("name") || `Sheet ${i+1}`;
    const wsKey = `xl/worksheets/sheet${i+1}.xml`;
    if (!files[wsKey]) continue;

    const wsXml = new TextDecoder().decode(files[wsKey]);
    const wsDoc = new DOMParser().parseFromString(wsXml, "application/xml");

    const rows = [];
    for (const rowEl of wsDoc.getElementsByTagName("row")) {
      const cells = [];
      for (const c of rowEl.getElementsByTagName("c")) {
        const t    = c.getAttribute("t");
        const vEl  = c.getElementsByTagName("v")[0];
        const isEl = c.getElementsByTagName("is")[0]; // inline string
        let val    = "";
        if      (isEl)   val = [...isEl.getElementsByTagName("t")].map(t => t.textContent).join("");
        else if (vEl)    val = vEl.textContent;
        if (t === "s")   val = sharedStr[parseInt(val, 10)] ?? val;
        if (t === "b")   val = val === "1" ? "TRUE" : "FALSE";
        cells.push(String(val));
      }
      if (cells.some(c => c.trim())) rows.push(cells);
    }
    if (rows.length) sheets.push({ name: sName, rows });
  }

  if (!sheets.length) throw new Error("No data found in the .xlsx file.");

  /* render to PDF — landscape A4 for wide tables */
  const pageW = 841.89, pageH = 595.28; // A4 landscape
  const pdfDoc = await PDFDocument.create();
  const regular= await pdfDoc.embedFont(StandardFonts.Helvetica);
  const bold   = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const BLUE   = rgb(0.18, 0.45, 0.71);
  const WHITE  = rgb(1, 1, 1);
  const LTGREY = rgb(0.95, 0.95, 0.95);
  const BLACK  = rgb(0.1, 0.1, 0.1);
  const BORDER = rgb(0.78, 0.78, 0.78);

  for (const sheet of sheets) {
    if (!sheet.rows.length) continue;

    /* compute column widths */
    const maxCols = Math.max(...sheet.rows.map(r => r.length));
    const colW    = Math.min(180, Math.max(60, (pageW - 80) / Math.max(maxCols, 1)));
    const rowH    = 18;
    const fontSize= colW < 80 ? 7 : 9;
    const marginX = 40, marginY = 40;
    let   px      = marginX, py = pageH - marginY;
    let   page    = pdfDoc.addPage([pageW, pageH]);

    /* sheet title */
    page.drawText(sheet.name, { x: px, y: py, size: 14, font: bold, color: BLUE });
    py -= 24;

    const drawRow = (cells, isHeader) => {
      const rowTop = py;
      /* row background */
      page.drawRectangle({
        x: px, y: py - rowH,
        width: Math.min(maxCols, cells.length) * colW,
        height: rowH,
        color: isHeader ? BLUE : (Math.round((pageH - marginY - py) / rowH) % 2 === 0 ? LTGREY : WHITE),
        borderColor: BORDER, borderWidth: 0.3,
      });
      cells.slice(0, maxCols).forEach((cell, ci) => {
        const text  = String(cell ?? "").slice(0, 40);
        const tw    = (isHeader ? bold : regular).widthOfTextAtSize(text, fontSize);
        const maxTW = colW - 6;
        const disp  = tw > maxTW ? text.slice(0, Math.floor(text.length * (maxTW / tw))) + "…" : text;
        page.drawText(disp, {
          x: px + ci * colW + 4,
          y: py - rowH + 5,
          size: fontSize,
          font: isHeader ? bold : regular,
          color: isHeader ? WHITE : BLACK,
        });
      });
      py -= rowH;
    };

    for (let ri = 0; ri < sheet.rows.length; ri++) {
      if (py - rowH < marginY) {
        page = pdfDoc.addPage([pageW, pageH]);
        py   = pageH - marginY;
        page.drawText(`${sheet.name} (cont.)`, { x: px, y: py, size: 10, font: bold, color: BLUE });
        py -= 18;
        drawRow(sheet.rows[0], true); // repeat header
      }
      drawRow(sheet.rows[ri], ri === 0);
    }
  }

  pdfDoc.setTitle("Converted from Excel");
  pdfDoc.setCreator("Oneshot-pdf");
  return await pdfDoc.save({ useObjectStreams: true });
};

/* ══════════════════════════════════════════════════════════════
   PPTX → PDF
══════════════════════════════════════════════════════════════ */
window.pptxToPdf = async function pptxToPdf(bytes) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;

  let files;
  try { files = fflate.unzipSync(bytes); }
  catch { throw new Error("Not a valid .pptx — could not unzip."); }

  /* find slide files in order */
  const slideKeys = Object.keys(files)
    .filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => parseInt(a.match(/\d+/)[0]) - parseInt(b.match(/\d+/)[0]));

  if (!slideKeys.length) throw new Error("No slides found in .pptx file.");

  /* parse each slide — extract title + body text blocks */
  const slides = [];
  for (const key of slideKeys) {
    const xmlStr = new TextDecoder().decode(files[key]);
    const xmlDoc = new DOMParser().parseFromString(xmlStr, "application/xml");

    const blocks = [];
    /* <p:sp> shapes contain <p:txBody> */
    for (const sp of xmlDoc.getElementsByTagName("p:sp")) {
      const ph    = sp.getElementsByTagName("p:ph")[0];
      const phType= ph?.getAttribute("type") || "";  // "title", "body", "subTitle", ""
      const txBody= sp.getElementsByTagName("p:txBody")[0];
      if (!txBody) continue;

      const lines = [];
      for (const para of txBody.getElementsByTagName("a:p")) {
        const text = [...para.getElementsByTagName("a:t")].map(t => t.textContent).join("").trim();
        if (text) lines.push(text);
      }
      if (lines.length) blocks.push({ isTitle: /title|subtitle/i.test(phType), lines });
    }
    slides.push({ blocks });
  }

  /* render — widescreen 16:9 (960×540 pt) */
  const slideW = 720, slideH = 405;
  const pdfDoc = await PDFDocument.create();
  const regular= await pdfDoc.embedFont(StandardFonts.Helvetica);
  const bold   = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const DARK   = rgb(0.13, 0.15, 0.22);   // slide bg
  const ACCENT = rgb(0.51, 0.55, 0.97);   // indigo
  const WHITE  = rgb(1, 1, 1);
  const LTWHITE= rgb(0.88, 0.90, 0.98);

  for (let si = 0; si < slides.length; si++) {
    const { blocks } = slides[si];
    const page = pdfDoc.addPage([slideW, slideH]);

    /* dark gradient background */
    page.drawRectangle({ x:0, y:0, width:slideW, height:slideH, color: DARK });
    /* accent bar top */
    page.drawRectangle({ x:0, y:slideH-4, width:slideW, height:4, color: ACCENT });
    /* slide number bottom right */
    page.drawText(`${si+1} / ${slides.length}`, {
      x: slideW - 44, y: 10, size: 8, font: regular, color: rgb(0.5,0.5,0.6),
    });

    let y = slideH - 36;
    let hasTitle = false;

    for (const block of blocks) {
      if (block.isTitle) {
        /* Title */
        for (const line of block.lines) {
          const size = 26;
          /* accent underline behind title */
          const tw = bold.widthOfTextAtSize(line, size);
          page.drawRectangle({ x: 40, y: y - 4, width: Math.min(tw, slideW - 80), height: 2, color: ACCENT });
          page.drawText(line.slice(0, 60), { x: 40, y, size, font: bold, color: WHITE });
          y -= size * 1.3;
          hasTitle = true;
        }
        y -= 12;
      } else {
        /* Body bullets */
        if (hasTitle) {
          /* divider */
          page.drawLine({ start:{x:40,y}, end:{x:slideW-40,y}, thickness:0.4, color:rgb(0.35,0.37,0.55) });
          y -= 14;
        }
        for (const line of block.lines) {
          if (y < 28) break;
          const size = 13;
          /* bullet dot */
          page.drawCircle({ x: 44, y: y + 4, size: 2.5, color: ACCENT });
          /* wrap text */
          const maxW = slideW - 100;
          const words = line.split(/\s+/);
          let   cur   = "";
          const drawLine = (t) => {
            if (y < 28) return;
            page.drawText(t, { x: 56, y, size, font: regular, color: LTWHITE });
            y -= size * 1.45;
          };
          for (const w of words) {
            const test = cur ? `${cur} ${w}` : w;
            if (regular.widthOfTextAtSize(test, size) > maxW && cur) { drawLine(cur); cur = w; }
            else cur = test;
          }
          if (cur) drawLine(cur);
          y -= 4;
        }
      }
    }
  }

  pdfDoc.setTitle("Converted from PowerPoint");
  pdfDoc.setCreator("Oneshot-pdf");
  return await pdfDoc.save({ useObjectStreams: true });
};

/* ══════════════════════════════════════════════════════════════
   PDF → DOCX (100% on-device, no server)
   Uses: pdf.js (pdfjsLib) + docx.js (window.buildDocx)
══════════════════════════════════════════════════════════════ */
window.pdfToDocx = async function pdfToDocx(bytes) {
  if (!window.pdfjsLib) throw new Error("pdf.js is not loaded.");

  const doc = await pdfjsLib.getDocument({ data: bytes }).promise;
  const paragraphs = [];

  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const content = await page.getTextContent();

    // Detect Y-axis direction based on extraction order, falling back to standard if undetermined
    // Many PDF generators output text in visual order. If the first item has a smaller Y than the last,
    // it implies Y is increasing downwards (top-to-bottom layout).
    let isTopDown = false;
    const validItems = content.items.filter(item => item.str.trim());
    if (validItems.length > 1) {
      const firstY = validItems[0].transform[5];
      const lastY = validItems[validItems.length - 1].transform[5];
      if (firstY < lastY) {
        isTopDown = true;
      }
    }

    // Sort items by Y then by X
    const items = content.items.sort((a, b) => {
      const yDiff = isTopDown
        ? a.transform[5] - b.transform[5] // Ascending Y
        : b.transform[5] - a.transform[5]; // Descending Y
      if (Math.abs(yDiff) > 4) return yDiff;
      return a.transform[4] - b.transform[4];
    });

    let currentPara = "";
    let lastY = null;
    let lastX = null;
    let lastWidth = null;
    let currentBold = false;
    let currentFontSize = 0;

    const pushPara = () => {
      if (!currentPara.trim()) return;
      let type = "normal";

      // Basic heuristic for headings/subheadings
      if (currentFontSize >= 16) type = "heading";
      else if (currentFontSize >= 13 && currentBold) type = "subheading";

      let text = currentPara.trim();
      let level = 0;

      // Detect bullets
      const bulletMatch = text.match(/^[•\-\u2022\u25E6\u2023o]\s+/);
      if (bulletMatch) {
        type = "bullet";
        text = text.replace(/^[•\-\u2022\u25E6\u2023o]\s+/, "");
      }

      paragraphs.push({ type, text, bold: currentBold, level });
      currentPara = "";
      currentBold = false;
    };

    for (const item of items) {
      const text = item.str;
      // Skip empty strings if they don't provide structural meaning
      if (!text.trim() && text.length === 0) continue;

      const fontSize = Math.abs(item.transform[3]);
      const fontName = (item.fontName || "").toLowerCase();
      const isBold = fontName.includes("bold") || fontName.includes("black");

      if (lastY !== null) {
        const yDiff = isTopDown
          ? item.transform[5] - lastY
          : lastY - item.transform[5];

        if (yDiff > fontSize * 1.2) {
          // Large vertical gap -> new paragraph
          if (yDiff > fontSize * 2 || currentPara.length < 80) {
            pushPara();
            currentFontSize = fontSize;
          } else {
            // Likely a line wrap inside a paragraph
            if (!currentPara.endsWith(" ") && !currentPara.endsWith("-")) {
              currentPara += " ";
            }
          }
        } else {
          // Same line -> check horizontal gap
          const gap = item.transform[4] - (lastX + lastWidth);
          if (gap > fontSize * 0.25 && !currentPara.endsWith(" ")) {
            currentPara += " ";
          }
        }
      } else {
        currentFontSize = fontSize;
      }

      currentPara += text;
      // Keep bold formatting if at least part of the paragraph is bold
      currentBold = currentBold || isBold;

      lastY = item.transform[5];
      lastX = item.transform[4];
      lastWidth = item.width || (text.length * fontSize * 0.5);
    }

    pushPara();

    if (i < doc.numPages && paragraphs.length > 0) {
      paragraphs.push({ type: "pagebreak" });
    }
  }

  // Fallback if the PDF had no text (e.g., scanned without OCR layer yet)
  if (paragraphs.length === 0) {
    paragraphs.push({ type: "normal", text: "(No extractable text found in this PDF.)" });
  }

  return window.buildDocx(paragraphs, "Converted Document");
};
