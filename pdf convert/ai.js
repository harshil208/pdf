/* ai.js — the "intelligent" layer. Privacy-first by construction:
   - Uses Chrome's built-in ON-DEVICE AI (Gemini Nano: Prompt / Translator /
     Summarizer APIs) when the browser provides them.
   - Always has pure-local fallbacks (heuristics, extractive summary).
   - Never calls any network endpoint. */
"use strict";

/* ---------------- document type detection ---------------- */
const DOC_SIGNALS = {
  resume: {
    label: "Resume / CV",
    rx: [/\b(curriculum vitae|résumé|resume)\b/i, /\b(work experience|professional experience|employment history)\b/i,
         /\b(education|skills|certifications)\b/i, /\b(linkedin\.com|github\.com)\b/i],
    suggest: [["toword", {}], ["metadata", {}], ["compress", {}]],
    why: "Convert to editable Word to update it, strip metadata before sharing, compress for job portals.",
  },
  invoice: {
    label: "Invoice / Bill",
    rx: [/\binvoice\b/i, /\b(invoice|bill)\s*(no|number|#)/i, /\b(subtotal|total due|amount due|balance due)\b/i,
         /\b(gst|gstin|vat|tax id|hsn)\b/i, /\bdue date\b/i],
    suggest: [["extracttext", {}], ["pagenums", {}], ["protect", {}]],
    why: "Extract the text for records, and password-protect before emailing.",
  },
  contract: {
    label: "Contract / Agreement",
    rx: [/\b(agreement|contract)\b/i, /\b(party|parties|hereinafter|whereas)\b/i,
         /\b(terms and conditions|governing law|indemnif|termination)\b/i, /\bsignature\b/i],
    suggest: [["summarize", {}], ["watermark", { text: "DRAFT" }], ["protect", {}]],
    why: "Summarize the key clauses, watermark drafts, protect the signed copy.",
  },
  paper: {
    label: "Research paper",
    rx: [/\babstract\b/i, /\b(introduction|methodology|related work|conclusion)\b/i,
         /\b(references|bibliography|et al\.|doi)\b/i, /\bfigure \d/i],
    suggest: [["summarize", {}], ["extract", { ranges: "1" }], ["compress", {}]],
    why: "Summarize it, pull out the first page, compress for sharing.",
  },
  scan: {
    label: "Scanned document",
    rx: [], // detected by absence of text layer, handled in code
    suggest: [["ocr", {}], ["toword", {}], ["compress", {}]],
    why: "Run OCR to make it searchable and editable, then convert to Word.",
  },
};

window.detectDocType = async function (text, hasTextLayer) {
  if (!hasTextLayer) return { key: "scan", ...DOC_SIGNALS.scan, confidence: 0.9 };
  const sample = text.slice(0, 6000);
  let best = null, bestScore = 0;
  for (const [key, def] of Object.entries(DOC_SIGNALS)) {
    if (!def.rx.length) continue;
    const score = def.rx.reduce((s, rx) => s + (rx.test(sample) ? 1 : 0), 0) / def.rx.length;
    if (score > bestScore) { bestScore = score; best = { key, ...def, confidence: score }; }
  }
  // Optional refinement with on-device Prompt API (Gemini Nano)
  try {
    if (bestScore < 0.5 && "LanguageModel" in self) {
      const avail = await LanguageModel.availability();
      if (avail === "available") {
        const s = await LanguageModel.create();
        const r = await s.prompt(
          `Classify this document as exactly one word from: resume, invoice, contract, paper, other.\n\n${sample.slice(0, 2000)}`);
        s.destroy();
        const k = r.trim().toLowerCase().match(/resume|invoice|contract|paper/)?.[0];
        if (k && DOC_SIGNALS[k]) return { key: k, ...DOC_SIGNALS[k], confidence: 0.7, viaAI: true };
      }
    }
  } catch (_) { /* on-device model unavailable — heuristics already gave an answer */ }
  return bestScore >= 0.4 ? best : { key: "other", label: "General document", suggest: [["compress", {}], ["summarize", {}]], why: "Compress it or get a quick summary.", confidence: 0.3 };
};

/* ---------------- plain-English command parsing ---------------- */
const LANGS = {
  hindi: "hi", english: "en", spanish: "es", french: "fr", german: "de", japanese: "ja",
  chinese: "zh", mandarin: "zh", arabic: "ar", portuguese: "pt", russian: "ru", bengali: "bn",
  tamil: "ta", telugu: "te", kannada: "kn", marathi: "mr", gujarati: "gu", urdu: "ur",
  italian: "it", korean: "ko", dutch: "nl", turkish: "tr", vietnamese: "vi", punjabi: "pa",
};

/* Rule-based parser: maps a sentence to an ordered list of pipeline steps.
   Order follows the order the verbs appear in the sentence. */
window.parseCommand = async function (cmd) {
  const found = []; // {pos, op, opts}
  const add = (pos, op, opts = {}) => found.push({ pos, op, opts });

  // Case-insensitive matching against the ORIGINAL string so captured values
  // (passwords, watermark text) keep their case.
  const patterns = [
    [/\b(ocr|make (it )?searchable|scanned|recogni[sz]e text)\b/i, (m) => add(m.index, "ocr")],
    [/\b(convert|export|turn|change)[^.,;]{0,40}\b(word|docx)\b|\bto (word|docx)\b|\beditable word\b/i, (m) => add(m.index, "toword")],
    [/\b(merge|combine|join)\b/i, (m) => add(m.index, "merge")],
    [/\bsplit(?:\s+every\s+(\d+))?/i, (m) => add(m.index, "split", { mode: "every", n: m[1] || "1" })],
    [/\b(compress|shrink|reduce( the)? size|smaller)\b/i, (m) => add(m.index, "compress")],
    [/\btranslate\b[^.,;]{0,40}?\b(?:to|into|in)\s+([A-Za-z]+)/i, (m) => { const l = m[1].toLowerCase(); add(m.index, "translate", { lang: LANGS[l] || l.slice(0, 2), langName: l }); }],
    // password captured only after an explicit password/pass/pwd/code keyword
    [/\b(protect|encrypt|lock|password[- ]?protect)\b(?:[^.,;]{0,60}?\b(?:password|pass|pwd|code)\b\s*[:=]?\s*["']?([A-Za-z0-9@#$%!_-]{3,})["']?)?/i, (m) => add(m.index, "protect", m[2] ? { password: m[2] } : {})],
    [/\b(remove|strip|clear|delete)\b[^.,;]{0,20}\b(metadata|properties|author info)\b|\banonymi[sz]e\b/i, (m) => add(m.index, "metadata")],
    [/\b(summari[sz]e|summary|tl;?dr)\b/i, (m) => add(m.index, "summarize")],
    [/\brotate\b[^.,;]{0,20}?\b(90|180|270)\b/i, (m) => add(m.index, "rotate", { angle: m[1] })],
    [/\brotate\b/i, (m) => add(m.index, "rotate", { angle: "90" })],
    [/\b(page numbers?|number (the )?pages)\b/i, (m) => add(m.index, "pagenums")],
    [/\bwatermark\b(?:[^.,;]{0,40}?["'“]([^"'”]{1,40})["'”])?/i, (m) => add(m.index, "watermark", m[1] ? { text: m[1] } : {})],
    [/\b(extract|keep)\s+pages?\s+([\d\s,–-]+)/i, (m) => add(m.index, "extract", { ranges: m[2].replace(/–/g, "-").trim() })],
    [/\b(remove|delete)\s+pages?\s+([\d\s,–-]+)/i, (m) => add(m.index, "remove", { ranges: m[2].replace(/–/g, "-").trim() })],
    [/\bextract (the )?text\b/i, (m) => add(m.index, "extracttext")],
  ];
  for (const [rx, fn] of patterns) { const m = cmd.match(rx); if (m) fn(m); }

  // dedupe by op keeping first occurrence, sort by position in sentence
  const seen = new Set();
  let steps = found.sort((a, b) => a.pos - b.pos)
    .filter(s => !seen.has(s.op) && seen.add(s.op))
    .map(({ op, opts }) => ({ op, opts }));

  // Normalize ordering: OCR must run before any step that consumes text.
  const ocrIdx = steps.findIndex(s => s.op === "ocr");
  if (ocrIdx > 0) {
    const consumers = ["toword", "translate", "summarize", "extracttext"];
    const firstConsumer = steps.findIndex(s => consumers.includes(s.op));
    if (firstConsumer !== -1 && firstConsumer < ocrIdx) {
      const [ocrStep] = steps.splice(ocrIdx, 1);
      steps.splice(firstConsumer, 0, ocrStep);
    }
  }

  if (steps.length) return { steps, via: "rules" };

  // Fallback: on-device Prompt API for phrasing the rules miss
  try {
    if ("LanguageModel" in self && (await LanguageModel.availability()) === "available") {
      const s = await LanguageModel.create();
      const r = await s.prompt(
        `Map this request to a JSON array of steps. Allowed ops: ocr, toword, merge, split, compress, translate, protect, metadata, summarize, rotate, pagenums, watermark, extract, remove, extracttext. ` +
        `Each item: {"op":"...","opts":{}}. translate opts: {"lang":"hi"}. protect opts: {"password":"..."}. Respond ONLY with JSON.\n\nRequest: ${cmd}`);
      s.destroy();
      const arr = JSON.parse(r.replace(/```json|```/g, "").trim());
      if (Array.isArray(arr) && arr.length) return { steps: arr, via: "on-device AI" };
    }
  } catch (_) {}
  return { steps: [], via: "none" };
};

/* ---------------- translation (on-device) ---------------- */
window.translateText = async function (text, targetLang, onProgress) {
  if (!("Translator" in self)) {
    throw new Error("On-device translation needs Chrome 138+ (built-in Translator API). No cloud fallback is used, by design.");
  }
  let source = "en";
  try {
    if ("LanguageDetector" in self) {
      const det = await LanguageDetector.create();
      const guess = (await det.detect(text.slice(0, 1000)))[0];
      if (guess?.detectedLanguage) source = guess.detectedLanguage;
      det.destroy?.();
    }
  } catch (_) {}
  const availability = await Translator.availability({ sourceLanguage: source, targetLanguage: targetLang });
  if (availability === "unavailable") {
    throw new Error(`This device cannot translate ${source} → ${targetLang} locally.`);
  }
  const tr = await Translator.create({
    sourceLanguage: source, targetLanguage: targetLang,
    monitor(m) { m.addEventListener("downloadprogress", e => onProgress?.(`Downloading ${targetLang} language pack… ${Math.round(e.loaded * 100)}%`)); },
  });
  // translate in chunks to stay within limits
  const chunks = text.match(/[\s\S]{1,3500}(?:\n|$)/g) || [text];
  const out = [];
  for (let i = 0; i < chunks.length; i++) {
    onProgress?.(`Translating… ${i + 1}/${chunks.length}`);
    out.push(await tr.translate(chunks[i]));
  }
  tr.destroy?.();
  return out.join("");
};

/* ---------------- summarization ---------------- */
window.summarizeText = async function (text, onProgress) {
  // Prefer Chrome's on-device Summarizer API
  try {
    if ("Summarizer" in self && (await Summarizer.availability()) !== "unavailable") {
      const s = await Summarizer.create({
        type: "key-points", length: "medium", format: "plain-text",
        monitor(m) { m.addEventListener("downloadprogress", e => onProgress?.(`Preparing on-device model… ${Math.round(e.loaded * 100)}%`)); },
      });
      const r = await s.summarize(text.slice(0, 12000));
      s.destroy?.();
      return { summary: r, via: "on-device AI" };
    }
  } catch (_) {}
  // Local extractive fallback: score sentences by term frequency
  const sentences = text.replace(/\s+/g, " ").match(/[^.!?]+[.!?]+/g) || [text.slice(0, 400)];
  const stop = new Set("the a an and or of to in is are was were for on with as by at from this that it be has have not".split(" "));
  const freq = {};
  for (const w of text.toLowerCase().match(/[a-z\u0900-\u097F]{3,}/g) || []) {
    if (!stop.has(w)) freq[w] = (freq[w] || 0) + 1;
  }
  const scored = sentences.map((s, i) => {
    const words = s.toLowerCase().match(/[a-z\u0900-\u097F]{3,}/g) || [];
    const score = words.reduce((a, w) => a + (freq[w] || 0), 0) / Math.max(6, words.length);
    return { s: s.trim(), i, score };
  }).sort((a, b) => b.score - a.score).slice(0, 6).sort((a, b) => a.i - b.i);
  return { summary: scored.map(x => "• " + x.s).join("\n"), via: "local extractive" };
};

/* ---------------- natural-language search scoring ---------------- */
window.scoreSearch = function (query, text) {
  const qWords = (query.toLowerCase().match(/[a-z0-9\u0900-\u097F]{2,}/g) || [])
    .filter(w => !new Set(["the","a","an","in","of","to","for","find","show","where","what","which","doc","document","file","about","with","my"]).has(w));
  if (!qWords.length) return { score: 0, snippet: "" };
  const lower = text.toLowerCase();
  let score = 0, firstHit = -1;
  for (const w of qWords) {
    let idx = -1, n = 0;
    while ((idx = lower.indexOf(w, idx + 1)) !== -1 && n < 50) { n++; if (firstHit < 0) firstHit = idx; }
    score += n * (w.length > 4 ? 1.5 : 1);
  }
  const phrase = qWords.join(" ");
  if (lower.includes(phrase)) { score *= 2; firstHit = lower.indexOf(phrase); }
  let snippet = "";
  if (firstHit >= 0) {
    const start = Math.max(0, firstHit - 60);
    snippet = (start > 0 ? "…" : "") + text.slice(start, firstHit + 140).replace(/\s+/g, " ") + "…";
  }
  return { score, snippet };
};
