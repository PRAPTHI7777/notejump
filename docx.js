// Adds lines as new paragraphs at the end of a Word document's XML
const escXml = s => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const paragraphsXml = lines => lines.map(l =>
  `<w:p><w:r><w:t xml:space="preserve">${escXml(l)}</w:t></w:r></w:p>`).join("");
// Word keeps final page settings (sectPr) last in the body, so appended
// text goes just before them.
function appendPosition(xml) {
  const end = /(<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*)?<\/w:body>/;
  const m = end.exec(xml);
  if (!m) throw new Error("Unrecognised Word file");
  return m.index;
}
function addParagraphs(xml, lines) {
  const pos = appendPosition(xml);
  return xml.slice(0, pos) + paragraphsXml(lines) + xml.slice(pos);
}

// --- Anchored queue position ----------------------------------------------
// Problem: A is in Word, note B is queued while Word stays open, then C is
// typed in Word after A and Word closes. Appending on flush gives A C B.
// Fix: when B is queued, read the last SAVED version of the document (Word
// usually still allows reading it) and remember its last paragraph/block
// as an "anchor". On flush, B is inserted immediately after that anchor,
// before anything typed in Word afterwards: A B C. The anchor records the
// paragraph id (w14:paraId) when present, its exact text, which occurrence
// of that text it is, its index, and neighbouring paragraph texts, so
// duplicate paragraphs can be told apart. If the anchor paragraph was
// edited away or deleted, B falls back to appending at the end.
// Exact alternative: type [[NOTEJUMP]] on its own line in Word where the
// queued notes should land; on flush that placeholder paragraph is
// replaced by the queued notes. Placeholder beats anchors.
const NOTEJUMP_PLACEHOLDER = "[[NOTEJUMP]]";

const decodeXml = s => s
  .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d))
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">")
  .replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&amp;/g, "&");

function blockText(xml) {
  let out = "";
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>/g;
  let m;
  while ((m = re.exec(xml)))
    out += m[1] !== undefined ? decodeXml(m[1]) : (m[2] === "tab" ? "\t" : "\n");
  return out;
}

// Top-level body blocks (paragraphs and tables) with their XML spans.
// Paragraphs inside tables/textboxes are not top-level, so anchors never
// land inside a table cell by accident; a trailing table can itself be
// the anchor block. The final sectPr is not a block.
function bodyBlocks(xml) {
  const open = /<w:body(?:\s[^>]*)?>/.exec(xml);
  const close = xml.lastIndexOf("</w:body>");
  if (!open || close < 0) throw new Error("Unrecognised Word file");
  const innerStart = open.index + open[0].length;
  const inner = xml.slice(innerStart, close);
  const tagRe = /<(\/?)([A-Za-z0-9_:-]+)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
  const blocks = [];
  let depth = 0, start = -1, startTag = "", startAttrs = "", m;
  while ((m = tagRe.exec(inner))) {
    const [, closing, tag, attrs, selfClose] = m;
    if (depth === 0 && !closing) {
      start = m.index; startTag = tag; startAttrs = attrs;
      if (selfClose) {
        blocks.push({ tag, attrs, start: innerStart + start,
          end: innerStart + m.index + m[0].length });
        start = -1;
      } else depth = 1;
    } else if (!closing && !selfClose) depth++;
    else if (closing && --depth === 0 && start >= 0) {
      blocks.push({ tag: startTag, attrs: startAttrs,
        start: innerStart + start, end: innerStart + m.index + m[0].length });
      start = -1;
    }
  }
  return blocks
    .filter(b => b.tag === "w:p" || b.tag === "w:tbl")
    .map((b, i) => {
      const bx = xml.slice(b.start, b.end);
      const id = /\bw(?:14)?:paraId="([^"]+)"/.exec(b.attrs)?.[1] || null;
      let hash = 5381;
      for (let j = 0; j < bx.length; j++) hash = ((hash << 5) + hash + bx.charCodeAt(j)) | 0;
      return { ...b, index: i, xml: bx, text: blockText(bx), paraId: id, hash };
    });
}

const meaningful = blocks => blocks.filter(b => b.text.trim());

function captureAnchorFromXml(xml) {
  const blocks = bodyBlocks(xml);
  if (blocks.some(b => b.tag === "w:p" && b.text.includes(NOTEJUMP_PLACEHOLDER)))
    return { type: "placeholder" };
  const pool = meaningful(blocks).length ? meaningful(blocks) : blocks;
  if (!pool.length) return null;
  const b = pool[pool.length - 1];
  const same = blocks.filter(x => x.tag === b.tag && x.text === b.text);
  const pos = blocks.indexOf(b);
  return {
    type: "anchor", tag: b.tag, text: b.text.slice(0, 500),
    paraId: b.paraId, hash: b.hash, index: b.index,
    occurrence: same.indexOf(b) + 1, occurrences: same.length,
    prevText: (meaningful(blocks.slice(0, pos)).pop()?.text || "").slice(0, 200),
    nextText: (meaningful(blocks.slice(pos + 1))[0]?.text || "").slice(0, 200)
  };
}

function matchAnchor(blocks, anchor) {
  if (!anchor || anchor.type !== "anchor") return null;
  if (anchor.paraId) {
    const byId = blocks.find(b => b.paraId === anchor.paraId);
    if (byId) return byId;
  }
  const same = blocks.filter(b => b.tag === anchor.tag && b.text === anchor.text);
  if (!same.length) return null; // edited or deleted: caller appends
  let best = null, bestScore = -Infinity;
  same.forEach((b, i) => {
    const pos = blocks.indexOf(b);
    let score = -Math.min(20, Math.abs(b.index - anchor.index));
    if (i + 1 === anchor.occurrence) score += 40;
    if (same.length - i === anchor.occurrences - anchor.occurrence + 1) score += 15;
    if ((meaningful(blocks.slice(0, pos)).pop()?.text || "").slice(0, 200) === anchor.prevText) score += 25;
    if ((meaningful(blocks.slice(pos + 1))[0]?.text || "").slice(0, 200) === anchor.nextText) score += 25;
    if (b.hash === anchor.hash) score += 10;
    if (score > bestScore) { bestScore = score; best = b; }
  });
  return best;
}

// Insert queued entries (each {lines, anchor}) into document XML.
// Returns {xml, anchored, placeholder, fallback} counts for status text.
function insertQueuedParagraphs(xml, entries) {
  const blocks = bodyBlocks(xml);
  const allLines = entries.flatMap(e => e.lines);
  const ph = blocks.find(b => b.tag === "w:p" && b.text.includes(NOTEJUMP_PLACEHOLDER));
  if (ph) {
    const [before, after] = ph.text.split(NOTEJUMP_PLACEHOLDER);
    const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(ph.xml)?.[0] || "";
    const rPr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(ph.xml)?.[0] || "";
    const para = t => `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${escXml(t)}</w:t></w:r></w:p>`;
    const replacement = [
      ...(before.trim() ? [para(before.trim())] : []),
      ...allLines.map(para),
      ...(after.trim() ? [para(after.trim())] : [])
    ].join("");
    return { xml: xml.slice(0, ph.start) + replacement + xml.slice(ph.end),
             anchored: 0, placeholder: entries.length, fallback: 0 };
  }
  // Group by insertion point in the ORIGINAL xml, splice right-to-left so
  // earlier offsets stay valid. Same anchor => queue order preserved.
  const groups = new Map();
  let anchored = 0, fallback = 0;
  for (const e of entries) {
    const hit = matchAnchor(blocks, e.anchor);
    const pos = hit ? hit.end : appendPosition(xml);
    if (hit) anchored++; else fallback++;
    if (!groups.has(pos)) groups.set(pos, []);
    groups.get(pos).push(...e.lines);
  }
  let out = xml;
  for (const pos of [...groups.keys()].sort((a, b) => b - a))
    out = out.slice(0, pos) + paragraphsXml(groups.get(pos)) + out.slice(pos);
  return { xml: out, anchored, placeholder: 0, fallback };
}

// Builds the parts of a blank Word document, used when the chosen file is empty
function blankDocx(zip) {
  const x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const pkg = "http://schemas.openxmlformats.org/package/2006/";
  zip.file("[Content_Types].xml", `${x}<Types xmlns="${pkg}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file("_rels/.rels", `${x}<Relationships xmlns="${pkg}relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/document.xml", `${x}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body></w:body></w:document>`);
}

// --- Saving (single chosen Word file) ------------------------------------
// Simple original flow: the user picks ONE .docx file. Behind the scenes:
// - Every save re-reads the latest file from disk, so edits made in Word
//   between notes are preserved and the note is appended after them.
// - If Word has the document open, Windows locks it and writes fail. The
//   note then goes into a durable queue (below) instead of being lost,
//   with an anchor reserving its position (see anchored queue above).
// - When Word saves, it atomically replaces the .docx on disk, which can
//   make the picked FileSystemFileHandle stale: Chrome then throws
//   InvalidStateError ("state cached in an interface object... changed
//   since it was read from disk") for that handle forever. Retrying the
//   same handle cannot fix that; only picking the file again gives a
//   fresh handle. So InvalidStateError (after one re-read retry, in case
//   the file merely changed mid-save) is surfaced as StaleHandleError and
//   the panel shows one "Reselect same file" button; picking the same
//   file then auto-flushes the queue / queued direct note.
const LOCK_ERRORS = ["NoModificationAllowedError", "NotReadableError",
  "NotFoundError"];
const sleep = ms => new Promise(r => setTimeout(r, ms));

function staleError(cause) {
  const err = new Error("Word replaced the file, so the old file link " +
    "stopped working. Reselect the same file and your note will save.");
  err.name = "StaleHandleError";
  err.cause = cause;
  return err;
}
function lockedError(cause) {
  const err = new Error("That file is open in Word, so it can't be " +
    "saved yet. Your note is queued and will merge automatically " +
    "once you close it there.");
  err.name = "FileLockedError";
  err.cause = cause;
  return err;
}

async function buildOutput(file, lines, entries) {
  const blob = await file.getFile(); // latest from disk, incl. Word edits
  const data = await blob.arrayBuffer();
  let zip = new JSZip();
  if (data.byteLength) zip = await JSZip.loadAsync(data);
  else blankDocx(zip);
  const part = zip.file("word/document.xml");
  if (!part) throw new Error("Unrecognised Word file");
  const xml = await part.async("string");
  // Queued entries carry anchors: insert each after its anchor paragraph.
  // A direct save (no entries) just appends, unless a [[NOTEJUMP]]
  // placeholder is waiting, which always wins.
  const placed = entries?.length
    ? insertQueuedParagraphs(xml, entries)
    : insertQueuedParagraphs(xml, [{ lines, anchor: null }]);
  zip.file("word/document.xml", placed.xml);
  return { out: await zip.generateAsync({ type: "blob", compression: "DEFLATE" }),
           placement: placed };
}

// Read the last saved .docx through the picked handle (Word usually
// allows reading while it is open) and capture where a queued note
// belongs. Returns null if unreadable/empty/stale; the note then appends
// on flush, or lands on a [[NOTEJUMP]] placeholder if typed in Word.
async function captureAnchor(file) {
  try {
    const data = await (await file.getFile()).arrayBuffer();
    if (!data.byteLength) return null;
    const zip = await JSZip.loadAsync(data);
    const part = zip.file("word/document.xml");
    if (!part) return null;
    return captureAnchorFromXml(await part.async("string"));
  } catch { return null; }
}

async function writeOnce(file, lines, entries) {
  if (file.requestPermission &&
      await file.requestPermission({ mode: "readwrite" }) !== "granted")
    throw new Error("Permission denied for the Word file");
  const { out, placement } = await buildOutput(file, lines, entries);
  const writer = await file.createWritable({ keepExistingData: false });
  try {
    await writer.write(out);
    await writer.close(); // commit; fails if Word locked/changed it
  } catch (e) {
    try { await writer.abort(); } catch {}
    throw e;
  }
  return placement;
}

// Save lines (or queued entries) through the single picked handle.
// Lock errors retry briefly, then FileLockedError (caller queues).
// InvalidStateError retries once with a fresh read, then
// StaleHandleError (caller queues + asks to reselect the same file).
async function saveNoteToFile(file, lines, opts = {}) {
  const tries = opts.tries ?? 3;
  const delays = opts.delays ?? [400, 800];
  let staleRetries = 0;
  for (let i = 0; ; i++) {
    try {
      return await writeOnce(file, lines, opts.entries);
    } catch (e) {
      if (e.name === "InvalidStateError") {
        if (staleRetries++ < 1) { await sleep(300); continue; }
        throw staleError(e);
      }
      if (!LOCK_ERRORS.includes(e?.name)) throw e;
      if (i >= tries - 1) throw lockedError(e);
      opts.onWait?.(i + 1, e);
      await sleep(delays[Math.min(i, delays.length - 1)]);
    }
  }
}

// --- Persistent queue for Word-locked .docx --------------------------------
// Word locks an open document, so the extension physically cannot write to
// it until it is closed. Instead of losing/blocking the note, Save puts it
// in a durable queue (panel.js stores it in IndexedDB). Notes can be queued
// all day while Word stays open. A 5-second poll retries; once Word closes
// (and the file is reselected if Word's save made the handle stale), all
// queued notes merge into the latest on-disk version, each at its reserved
// anchor position, in the order they were queued. Entries are removed only
// after the write succeeds, so a crash/reopen loses nothing and never
// double-saves a flushed batch.
function makeQueueEntry(name, dirName, lines, anchor) {
  return {
    id: (globalThis.crypto?.randomUUID?.() ||
         Date.now() + "-" + Math.random().toString(36).slice(2)),
    name, dirName, lines, anchor: anchor || null, queuedAt: Date.now()
  };
}

// Flush queued entries for the chosen file, in queue order.
// save(name, lines, batch) performs one write; onFlushed(remaining) is
// awaited after success so the caller can persist the shrunken queue
// immediately. Locked/stale files stay queued (locked/stale flags set).
async function flushQueueEntries(queue, dirName, save, onFlushed) {
  let remaining = queue.slice();
  const flushed = [];
  let locked = false, stale = false;
  const names = [...new Set(remaining
    .filter(e => e.dirName === dirName).map(e => e.name))];
  for (const name of names) {
    const batch = remaining.filter(e => e.dirName === dirName && e.name === name);
    if (!batch.length) continue;
    let placement = null;
    try {
      placement = await save(name, batch.flatMap(e => e.lines), batch);
    } catch (e) {
      if (e.name === "FileLockedError") { locked = true; continue; }
      if (e.name === "StaleHandleError") { stale = true; continue; }
      throw e;
    }
    const ids = new Set(batch.map(e => e.id));
    remaining = remaining.filter(e => !ids.has(e.id));
    flushed.push({ name, count: batch.length, placement });
    await onFlushed?.(remaining);
  }
  return { queue: remaining, flushed, locked, stale };
}
