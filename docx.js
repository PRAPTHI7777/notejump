// NoteJump docx writing: append, queue while Word locks the file, and
// insert queued notes at their reserved position when Word closes.
const PLACEHOLDER = "[[NOTEJUMP]]";
const LOCK_ERRORS = ["NoModificationAllowedError", "NotReadableError", "NotFoundError"];
const sleep = ms => new Promise(r => setTimeout(r, ms));

const escXml = s => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const paragraphsXml = lines => lines.map(l =>
  `<w:p><w:r><w:t xml:space="preserve">${escXml(l)}</w:t></w:r></w:p>`).join("");

// Snapshot image (JPEG data URL from panel.js) as an inline drawing,
// scaled to fit the page content width, aspect preserved.
function imageParagraphXml(image, rid, xml) {
  const sect = /<w:sectPr[\s>][\s\S]*?<\/w:sectPr>/.exec(xml)?.[0] || "";
  const twips = (tag, attr, dflt) =>
    +(new RegExp(`<w:${tag}[^>]*w:${attr}="(\d+)"`).exec(sect)?.[1] || dflt);
  const contentTwips = Math.max(1440, twips("pgSz", "w", 12240) -
    twips("pgMar", "left", 1440) - twips("pgMar", "right", 1440));
  const maxCx = Math.round(contentTwips * 635); // twips -> EMU
  const cx = Math.min(maxCx, Math.round(image.width * 9525)); // px @96dpi -> EMU
  const cy = Math.max(1, Math.round(cx * image.height / image.width));
  return `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${image.docPr}" name="NoteJump snapshot"/>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:nvPicPr><pic:cNvPr id="0" name="snapshot.jpg"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}
const entryXml = (e, xml) => paragraphsXml(e.lines) +
  (e.image ? imageParagraphXml(e.image, e.image.rid, xml) : "");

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
    const body = (before.trim() ? paragraphsXml([before.trim()]) : "") +
      entries.map(e => entryXml(e, xml)).join("") +
      (after.trim() ? paragraphsXml([after.trim()]) : "");
    return { xml: xml.slice(0, ph.start) + body + xml.slice(ph.end),
             anchored: 0, placeholder: entries.length, fallback: 0 };
  }
  const groups = new Map(); // insertion offset -> lines, queue order kept
  let anchored = 0, fallback = 0;
  for (const e of entries) {
    const hit = matchAnchor(blocks, e.anchor);
    const pos = hit ? hit.end : appendPosition(xml);
    hit ? anchored++ : fallback++;
    groups.set(pos, [...(groups.get(pos) || []), entryXml(e, xml)]);
  }
  let out = xml;
  for (const pos of [...groups.keys()].sort((a, b) => b - a)) // right-to-left
    out = out.slice(0, pos) + groups.get(pos).join("") + out.slice(pos);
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


// Embed entry images into the package: word/media files, document rels,
// [Content_Types] default for jpg, and drawing namespaces on the root.
async function embedImages(zip, xml, entries) {
  const images = entries.filter(e => e.image);
  if (!images.length) return xml;
  const relsPart = zip.file("word/_rels/document.xml.rels");
  let rels = relsPart ? await relsPart.async("string")
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  let nextId = 1 + Math.max(0, ...[...rels.matchAll(/Id="rId(\d+)"/g)].map(m => +m[1]));
  const used = new Set(Object.keys(zip.files));
  let n = 1;
  for (const e of images) {
    while (used.has(`word/media/image${n}.jpg`)) n++;
    const name = `word/media/image${n}.jpg`; used.add(name);
    const base64 = e.image.dataUrl.split(",")[1];
    if (!base64) throw new Error("Snapshot image is damaged");
    zip.file(name, base64, { base64: true });
    e.image.rid = `rId${nextId}`;
    e.image.docPr = nextId;
    rels = rels.replace("</Relationships>",
      `<Relationship Id="rId${nextId++}" ` +
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
      `Target="media/image${n}.jpg"/></Relationships>`);
  }
  zip.file("word/_rels/document.xml.rels", rels);
  const ctPart = zip.file("[Content_Types].xml");
  let ct = await ctPart.async("string");
  if (!/Extension="jpg"/i.test(ct))
    ct = ct.replace("</Types>",
      '<Default Extension="jpg" ContentType="image/jpeg"/></Types>');
  zip.file("[Content_Types].xml", ct);
  // Drawing markup needs r/wp namespaces declared on the document root.
  return xml.replace(/<w:document([^>]*)>/, (m, attrs) => {
    if (!attrs.includes("xmlns:r="))
      attrs += ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    if (!attrs.includes("xmlns:wp="))
      attrs += ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
    return `<w:document${attrs}>`;
  });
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
    let stage = "checking file permission";
    try {
      // Callers that already hold permission (save click, queue poll)
      // pass permissionGranted; requesting here without a user gesture
      // can be refused by Chrome even for a previously chosen file.
      if (!opts.permissionGranted &&
          await file.requestPermission({ mode: "readwrite" }) !== "granted")
        throw new Error("Permission denied for the Word file");
      stage = "reading the Word file";
      const { zip, xml: rawXml } = await readDocument(file);
      const entries = opts.entries?.length ? opts.entries
        : [{ lines, anchor: null, image: opts.image || null }];
      stage = "adding the note to the document";
      const xml = await embedImages(zip, rawXml, entries);
      const placed = insertQueuedParagraphs(xml, entries);
      zip.file("word/document.xml", placed.xml);
      const out = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
      stage = "writing the Word file";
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
      if (!LOCK_ERRORS.includes(e?.name)) { e.stage = stage; throw e; }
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
const makeQueueEntry = (name, lines, anchor, image) =>
  ({ name, lines, anchor: anchor || null, image: image || null });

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
