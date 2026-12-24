// NoteJump docx writing: append, queue while Word locks the file, and
// insert queued notes at their reserved position when Word closes.
const PLACEHOLDER = "[[NOTEJUMP]]";
const LOCK_ERRORS = ["NoModificationAllowedError", "NotReadableError", "NotFoundError"];
const sleep = ms => new Promise(r => setTimeout(r, ms));

const escXml = s => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const paragraphsXml = lines => lines.map(l =>
  `<w:p><w:r><w:t xml:space="preserve">${escXml(l)}</w:t></w:r></w:p>`).join("");

// Append before the body's final sectPr (page settings must stay last).
function appendPosition(xml) {
  const close = xml.lastIndexOf("</w:body>");
  if (close < 0) throw new Error("Unrecognised Word file");
  const sect = xml.lastIndexOf("<w:sectPr", close);
  const lastBlock = Math.max(xml.lastIndexOf("</w:p>", close),
                             xml.lastIndexOf("</w:tbl>", close));
  return sect > lastBlock ? sect : close;
}

const decodeXml = s => s
  .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d))
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">")
  .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

function blockText(xml) {
  let out = "", m;
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>/g;
  while ((m = re.exec(xml)))
    out += m[1] !== undefined ? decodeXml(m[1]) : (m[2] === "tab" ? "\t" : "\n");
  return out;
}

// Top-level paragraphs/tables only, so an anchor never lands in a table cell.
function bodyBlocks(xml) {
  const open = /<w:body(?:\s[^>]*)?>/.exec(xml);
  const close = xml.lastIndexOf("</w:body>");
  if (!open || close < 0) throw new Error("Unrecognised Word file");
  const start0 = open.index + open[0].length;
  const inner = xml.slice(start0, close);
  const tagRe = /<(\/?)([A-Za-z0-9_:-]+)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
  const blocks = [];
  let depth = 0, start = -1, tag = "", attrs = "", m;
  while ((m = tagRe.exec(inner))) {
    const [, closing, name, at, selfClose] = m;
    if (depth === 0 && !closing) {
      start = m.index; tag = name; attrs = at;
      if (selfClose) {
        blocks.push({ tag, attrs, start: start0 + start, end: start0 + m.index + m[0].length });
        start = -1;
      } else depth = 1;
    } else if (!closing && !selfClose) depth++;
    else if (closing && --depth === 0 && start >= 0) {
      blocks.push({ tag, attrs, start: start0 + start, end: start0 + m.index + m[0].length });
      start = -1;
    }
  }
  return blocks.filter(b => b.tag === "w:p" || b.tag === "w:tbl").map(b => {
    const bx = xml.slice(b.start, b.end);
    return { ...b, text: blockText(bx),
             paraId: /\bw(?:14)?:paraId="([^"]+)"/.exec(b.attrs)?.[1] || null };
  });
}

// Reserved position: when note B is queued while Word is open, remember
// the last saved paragraph A. On flush B goes right after A, before C
// typed in Word afterwards (A B C, not A C B). paraId identifies A when
// present; otherwise exact text + which occurrence of that text it was.
// A [[NOTEJUMP]] marker typed in Word beats anchors.
function captureAnchorFromXml(xml) {
  const blocks = bodyBlocks(xml);
  if (blocks.some(b => b.tag === "w:p" && b.text.includes(PLACEHOLDER)))
    return { type: "placeholder" };
  const pool = blocks.filter(b => b.text.trim());
  const b = (pool.length ? pool : blocks).at(-1);
  if (!b) return null;
  const same = blocks.filter(x => x.tag === b.tag && x.text === b.text);
  return { type: "anchor", tag: b.tag, text: b.text, paraId: b.paraId,
           occurrence: same.indexOf(b) + 1 };
}

function matchAnchor(blocks, anchor) {
  if (anchor?.type !== "anchor") return null;
  if (anchor.paraId) {
    const byId = blocks.find(b => b.paraId === anchor.paraId);
    if (byId) return byId;
  }
  const same = blocks.filter(b => b.tag === anchor.tag && b.text === anchor.text);
  return same[anchor.occurrence - 1] || null; // edited/deleted: append instead
}

// Insert entries ({lines, anchor}); returns placement counts for status.
function insertQueuedParagraphs(xml, entries) {
  const blocks = bodyBlocks(xml);
  const ph = blocks.find(b => b.tag === "w:p" && b.text.includes(PLACEHOLDER));
  if (ph) {
    const [before, after] = ph.text.split(PLACEHOLDER);
    const lines = [...(before.trim() ? [before.trim()] : []),
                   ...entries.flatMap(e => e.lines),
                   ...(after.trim() ? [after.trim()] : [])];
    return { xml: xml.slice(0, ph.start) + paragraphsXml(lines) + xml.slice(ph.end),
             anchored: 0, placeholder: entries.length, fallback: 0 };
  }
  const groups = new Map(); // insertion offset -> lines, queue order kept
  let anchored = 0, fallback = 0;
  for (const e of entries) {
    const hit = matchAnchor(blocks, e.anchor);
    const pos = hit ? hit.end : appendPosition(xml);
    hit ? anchored++ : fallback++;
    groups.set(pos, [...(groups.get(pos) || []), ...e.lines]);
  }
  let out = xml;
  for (const pos of [...groups.keys()].sort((a, b) => b - a)) // right-to-left
    out = out.slice(0, pos) + paragraphsXml(groups.get(pos)) + out.slice(pos);
  return { xml: out, anchored, placeholder: 0, fallback };
}

// Blank Word document parts, for a chosen 0-byte file.
function blankDocx(zip) {
  const x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const pkg = "http://schemas.openxmlformats.org/package/2006/";
  zip.file("[Content_Types].xml", `${x}<Types xmlns="${pkg}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file("_rels/.rels", `${x}<Relationships xmlns="${pkg}relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/document.xml", `${x}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body></w:body></w:document>`);
}

async function readDocument(file) { // latest on disk, incl. Word edits
  const data = await (await file.getFile()).arrayBuffer();
  let zip = new JSZip();
  if (data.byteLength) zip = await JSZip.loadAsync(data); else blankDocx(zip);
  const part = zip.file("word/document.xml");
  if (!part) throw new Error("Unrecognised Word file");
  return { zip, xml: await part.async("string"), empty: !data.byteLength };
}

async function captureAnchor(file) {
  try {
    const { xml, empty } = await readDocument(file);
    return empty ? null : captureAnchorFromXml(xml);
  } catch { return null; } // unreadable/stale: append, or use marker
}

function namedError(name, message, cause) {
  const e = new Error(message); e.name = name; e.cause = cause; return e;
}

// One write through the picked handle. Word open = locked write fails.
// Word saving replaces the file, which can stale the handle forever
// (InvalidStateError); only reselecting the same file fixes that.
async function saveNoteToFile(file, lines, opts = {}) {
  const tries = opts.tries ?? 3;
  let staleRetried = false;
  for (let i = 0; ; i++) {
    try {
      if (await file.requestPermission({ mode: "readwrite" }) !== "granted")
        throw new Error("Permission denied for the Word file");
      const { zip, xml } = await readDocument(file);
      const placed = insertQueuedParagraphs(xml,
        opts.entries?.length ? opts.entries : [{ lines, anchor: null }]);
      zip.file("word/document.xml", placed.xml);
      const out = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
      const writer = await file.createWritable({ keepExistingData: false });
      try { await writer.write(out); await writer.close(); }
      catch (e) { try { await writer.abort(); } catch {} throw e; }
      return placed;
    } catch (e) {
      if (e.name === "InvalidStateError") { // maybe changed mid-save: retry once
        if (!staleRetried) { staleRetried = true; await sleep(300); continue; }
        throw namedError("StaleHandleError",
          "Word replaced the file, so the old file link stopped working. " +
          "Reselect the same file and your note will save.", e);
      }
      if (!LOCK_ERRORS.includes(e?.name)) throw e;
      if (i >= tries - 1) throw namedError("FileLockedError",
        "That file is open in Word, so it can't be saved yet. Your note " +
        "is queued and will merge automatically once you close it there.", e);
      opts.onWait?.();
      await sleep([400, 800][Math.min(i, 1)]);
    }
  }
}

// Durable queue (stored by panel.js in IndexedDB). Entries leave only
// after a successful write, so reopening loses/duplicates nothing.
const makeQueueEntry = (name, lines, anchor) => ({ name, lines, anchor: anchor || null });

async function flushQueueEntries(queue, name, save, onFlushed) {
  const batch = queue.filter(e => e.name === name);
  if (!batch.length) return { queue, flushed: [], locked: false, stale: false };
  let placement;
  try {
    placement = await save(name, batch.flatMap(e => e.lines), batch);
  } catch (e) {
    if (e.name === "FileLockedError") return { queue, flushed: [], locked: true, stale: false };
    if (e.name === "StaleHandleError") return { queue, flushed: [], locked: false, stale: true };
    throw e;
  }
  const remaining = queue.filter(e => !batch.includes(e));
  await onFlushed?.(remaining);
  return { queue: remaining, locked: false, stale: false,
           flushed: [{ name, count: batch.length, placement }] };
}
