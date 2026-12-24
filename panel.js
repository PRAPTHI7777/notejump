const $ = id => document.getElementById(id);
const say = msg => { $("status").textContent = msg; };
let file = null;        // the one chosen Word file
let started = null;     // video time when typing began
let queue = [];         // notes waiting for Word to close (durable)
let flushing = false;
let needReselect = false; // Word replaced the file; handle is stale
let attachments = [];     // [{dataUrl,width,height,kind}] for the next saved note
let pasteChain = Promise.resolve(); // keeps pasted images in paste order

// IndexedDB: file handle + queue survive panel close/reopen.
let dbP;
const idb = () => dbP ??= new Promise((res, rej) => {
  const r = indexedDB.open("notejump", 1);
  r.onupgradeneeded = () => r.result.createObjectStore("kv");
  r.onsuccess = () => res(r.result);
  r.onerror = () => rej(r.error);
});
async function kv(key, value) { // no value = get, value = put
  const db = await idb();
  return new Promise((res, rej) => {
    const tx = db.transaction("kv", value === undefined ? "readonly" : "readwrite");
    const q = value === undefined ? tx.objectStore("kv").get(key)
                                  : tx.objectStore("kv").put(value, key);
    tx.onerror = () => rej(tx.error);
    if (value === undefined) q.onsuccess = () => res(q.result ?? null);
    else tx.oncomplete = () => res(); // durable before input clears
  });
}
const kvGet = key => kv(key).catch(() => null);
const kvSet = (key, value) => kv(key, value);
const persistQueue = () => kvSet("queue", queue);
const queueReady = kvGet("queue").then(q => { queue = q || []; }).catch(() => {});

async function videoTime() {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.url?.startsWith("https://www.youtube.com/watch")) return null;
  const [r] = await chrome.scripting.executeScript({
    target: { tabId: tab.id },
    func: () => Math.floor(document.querySelector("video")?.currentTime || 0)
  });
  return r.result;
}
$("note").oninput = () => {
  if (!$("note").value) started = null;
  else if (!started) started = videoTime().catch(() => null);
};

// Snapshot: user drags a rectangle on the page; only that region is
// captured. pickRegion is injected into the page, so it must stay
// self-contained; it removes its overlay and waits two frames before
// resolving so the overlay is never in the screenshot.
function pickRegion() {
  return new Promise(resolve => {
    const video = document.querySelector("video");
    const at = video ? Math.floor(video.currentTime || 0) : null;
    const overlay = document.createElement("div");
    overlay.style.cssText = "position:fixed;inset:0;z-index:2147483647;" +
      "cursor:crosshair;touch-action:none;user-select:none";
    const hint = document.createElement("div");
    hint.textContent = "Drag to select the part to snapshot · Esc or right-click to cancel";
    hint.style.cssText = "position:absolute;top:12px;left:50%;transform:translateX(-50%);" +
      "background:rgba(0,0,0,.75);color:#fff;padding:6px 12px;border-radius:6px;" +
      "font:13px sans-serif;pointer-events:none;white-space:nowrap";
    const box = document.createElement("div");
    box.style.cssText = "position:absolute;display:none;border:2px solid #fff;" +
      "box-shadow:0 0 0 9999px rgba(0,0,0,.35);pointer-events:none";
    overlay.append(hint, box);
    document.body.append(overlay);
    let start = null, done = false;
    const finish = value => {
      if (done) return;
      done = true;
      document.removeEventListener("keydown", onKey, true);
      overlay.remove();
      // Let the page repaint without the overlay before capture.
      requestAnimationFrame(() => requestAnimationFrame(
        () => setTimeout(() => resolve(value), 30)));
    };
    const onKey = e => {
      if (e.key === "Escape") { e.preventDefault(); finish({ cancelled: true }); }
    };
    document.addEventListener("keydown", onKey, true);
    overlay.addEventListener("contextmenu", e => {
      e.preventDefault(); finish({ cancelled: true });
    });
    overlay.addEventListener("pointerdown", e => {
      if (e.button === 2) return finish({ cancelled: true });
      if (e.button !== 0) return;
      e.preventDefault();
      start = { x: e.clientX, y: e.clientY };
      overlay.setPointerCapture(e.pointerId);
      box.style.display = "block";
    });
    overlay.addEventListener("pointermove", e => {
      if (!start) return;
      const x = Math.min(start.x, e.clientX), y = Math.min(start.y, e.clientY);
      box.style.left = x + "px"; box.style.top = y + "px";
      box.style.width = Math.abs(e.clientX - start.x) + "px";
      box.style.height = Math.abs(e.clientY - start.y) + "px";
    });
    overlay.addEventListener("pointerup", e => {
      if (!start) return;
      const rect = { x: Math.min(start.x, e.clientX), y: Math.min(start.y, e.clientY),
        w: Math.abs(e.clientX - start.x), h: Math.abs(e.clientY - start.y) };
      if (rect.w < 8 || rect.h < 8) return finish({ cancelled: true, small: true });
      finish({ ...rect, viewW: innerWidth, viewH: innerHeight, at });
    });
    overlay.addEventListener("pointercancel", () => finish({ cancelled: true }));
  });
}

// CSS-pixel rect -> screenshot pixels. Scale comes from the actual
// image vs viewport size, so DPR and browser zoom are both covered.
function cropToPixels(rect, imgW, imgH) {
  const sx = Math.max(0, Math.round(rect.x * imgW / rect.viewW));
  const sy = Math.max(0, Math.round(rect.y * imgH / rect.viewH));
  return { sx, sy,
    sw: Math.max(1, Math.min(imgW - sx, Math.round(rect.w * imgW / rect.viewW))),
    sh: Math.max(1, Math.min(imgH - sy, Math.round(rect.h * imgH / rect.viewH))) };
}

const loadImage = src => new Promise((res, rej) => {
  const img = new Image();
  img.onload = () => res(img); img.onerror = rej; img.src = src;
});
// Any image source -> attachment: capped at 1280px wide, JPEG, flattened
// onto white so PNG transparency doesn't turn black.
function imageAttachment(img, sx, sy, sw, sh, kind) {
  const scale = Math.min(1, 1280 / sw);
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(sw * scale));
  canvas.height = Math.max(1, Math.round(sh * scale));
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(img, sx, sy, sw, sh, 0, 0, canvas.width, canvas.height);
  return { dataUrl: canvas.toDataURL("image/jpeg", 0.85),
           width: canvas.width, height: canvas.height, kind };
}

async function captureSnapshot() {
  let stage = "finding the active tab";
  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    if (!tab) throw new Error("No active tab to snapshot");
    if (tab.url && !/^(https?|file):/.test(tab.url))
      throw new Error("Chrome does not allow snapshots of this page. " +
                      "Open the video/page tab and try again.");
    stage = "showing the selection overlay on the page";
    const [r] = await chrome.scripting.executeScript(
      { target: { tabId: tab.id }, func: pickRegion });
    const rect = r?.result;
    if (!rect || rect.cancelled) return rect || { cancelled: true };
    stage = "capturing the selected region";
    const shot = await chrome.tabs.captureVisibleTab(tab.windowId,
      { format: "jpeg", quality: 92 });
    stage = "cropping the snapshot";
    const img = await loadImage(shot);
    const { sx, sy, sw, sh } = cropToPixels(rect, img.width, img.height);
    return { ...imageAttachment(img, sx, sy, sw, sh, "snapshot"), at: rect.at };
  } catch (e) { e.stage = stage; throw e; }
}

// Attached images (snapshots + pasted), previewed in order, each removable.
function showAttachments() {
  const box = $("attachments");
  box.replaceChildren(...attachments.map((a, i) => {
    const label = a.kind === "snapshot" ? "Snapshot" : "Image";
    const wrap = document.createElement("div");
    const img = document.createElement("img");
    img.src = a.dataUrl;
    img.alt = `${label} preview`;
    img.style.maxWidth = "100%";
    const remove = document.createElement("button");
    remove.textContent = `Remove ${label.toLowerCase()}`;
    remove.onclick = () => {
      attachments.splice(i, 1); showAttachments();
      say(`${label} removed.`);
    };
    wrap.append(img, remove);
    return wrap;
  }));
}
const plural = (n, word) => `${n} ${word}${n === 1 ? "" : "s"}`;
const attachedSay = () => say(
  `${plural(attachments.length, "image")} attached. ` +
  "They will save with your next note (or press Save now to save on their own).");
$("snapshot").onclick = async () => {
  // captureVisibleTab needs activeTab or <all_urls> (YouTube host
  // permission alone is not enough, activeTab dies on navigation), so
  // ask for the optional permission inside this click; if declined,
  // activeTab may still cover the tab, so capture is tried anyway.
  const permP = chrome.permissions.request({ origins: ["<all_urls>"] })
    .catch(() => false);
  $("snapshot").disabled = true;
  say("Drag on the page to select the part to snapshot. Esc or right-click cancels.");
  try {
    await permP;
    const picked = await captureSnapshot();
    if (picked.cancelled) {
      say(picked.small ? "Selection too small, snapshot cancelled."
        : "Snapshot cancelled." +
          (attachments.length ? " Attached images kept." : ""));
    } else {
      attachments.push(picked);
      if (!started && picked.at !== null) started = Promise.resolve(picked.at);
      showAttachments();
      attachedSay();
    }
  } catch (e) {
    say(`Snapshot failed while ${e.stage || "capturing"}: ${e.message}` +
        (/permission|activeTab|all_urls/i.test(e.message)
          ? " Allow the site-access prompt, or click the NoteJump icon " +
            "on this tab, then try Snapshot again." : ""));
  }
  $("snapshot").disabled = false;
};
// Paste (Ctrl+V) an image into the note box to attach it. Text-only
// paste is untouched; image+text keeps the text and attaches the image.
async function attachPastedImage(blob) {
  const url = URL.createObjectURL(blob);
  try {
    const img = await loadImage(url);
    attachments.push(imageAttachment(img, 0, 0, img.width, img.height, "paste"));
    showAttachments();
    attachedSay();
  } catch { say("That pasted image could not be read. Try copying it again."); }
  finally { URL.revokeObjectURL(url); }
}
$("note").addEventListener("paste", e => {
  const items = [...(e.clipboardData?.items || [])];
  const images = items.filter(i => i.kind === "file" && i.type.startsWith("image/"));
  if (!images.length) return; // plain text paste: leave it alone
  const hasText = items.some(i => i.kind === "string" && i.type === "text/plain");
  if (!hasText) e.preventDefault(); // image only: nothing to insert as text
  if (!started) started = videoTime().catch(() => null);
  for (const item of images) { // chained so paste order is kept
    const blob = item.getAsFile();
    if (blob) pasteChain = pasteChain.then(() => attachPastedImage(blob));
  }
});
const queuedMsg = () => `${plural(queue.length, "note")} queued. ` +
  "Keep editing in Word; they will merge into the document automatically " +
  "once you close it there.";
const reselectMsg = () => queuedMsg() + ` Word replaced the file, so click ` +
  `"Reselect ${file.name}" and choose the same file to finish saving.`;

function showReselect(show) {
  needReselect = show;
  $("reselect").hidden = !show;
  if (show && file) $("reselect").textContent = `Reselect ${file.name} to save your note`;
}

// Merge queued notes into the chosen file. Polled every 5s, no time
// limit, while the panel is open. Stale handle: stop and ask for one
// reselect of the same file, which then auto-flushes.
async function flushQueue(announce) {
  await queueReady;
  if (flushing || !file || !queue.length || needReselect) return;
  if (await file.queryPermission({ mode: "readwrite" }) !== "granted") return;
  flushing = true;
  try {
    const result = await flushQueueEntries(queue, file.name,
      batch => saveNoteToFile(file, null, { tries: 1, entries: batch }),
      async remaining => { queue = remaining; await persistQueue(); });
    if (result.stale) { showReselect(true); say(reselectMsg()); }
    else if (result.flushed.length) {
      const p = result.flushed[0].placement;
      const how = p?.placeholder ? " Placed at your [[NOTEJUMP]] marker."
        : p?.anchored && !p?.fallback
          ? " Inserted at the spot reserved when queued, before later Word edits."
          : p?.fallback ? " Added at the end (the reserved spot had been edited or removed)." : "";
      say(`Saved ${result.flushed[0].count} queued note(s) to ${file.name}.${how}` +
          (queue.length ? " " + queuedMsg() : ""));
    } else if (announce && queue.length) say(queuedMsg());
  } catch (e) {
    if (announce) say(`Queued notes not saved yet (${e.stage || "writing"}): ${e.message}`);
  } finally { flushing = false; }
}
setInterval(() => flushQueue(false), 5000);

function ready() {
  say(`Saving to ${file.name}` + (queue.length ? ". " + queuedMsg() : ""));
  if (queue.length) flushQueue(true);
}

async function restoreFile() {
  try {
    file = await kvGet("file");
    await queueReady;
    if (!file) {
      if (queue.length) say(queuedMsg() + " Choose the Word file to resume.");
    } else if (await file.queryPermission({ mode: "readwrite" }) === "granted") ready();
    else say(`Saving to ${file.name}. Click "Choose Word file" to reconnect it.` +
             (queue.length ? " " + queuedMsg() : ""));
  } catch (e) { say(`Could not restore the chosen file: ${e.message}. Choose it again.`); }
}

const pickFile = async () => (await showOpenFilePicker({ types: [{
  description: "Word document",
  accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"] }
}] }))[0];

async function adoptFile(picked) {
  file = picked;
  await kvSet("file", file).catch(() => {});
  showReselect(false);
  await queueReady;
  ready();
}

// Pick a file and adopt it; wrongMsg (if given) rejects a different
// filename so queued notes can't land in the wrong document.
async function chooseFile(verb, wrongMsg) {
  try {
    const picked = await pickFile();
    if (wrongMsg && file && picked.name !== file.name) return say(wrongMsg(picked));
    await adoptFile(picked);
  } catch (e) { if (e.name !== "AbortError") say(`${verb} the file failed: ${e.message}`); }
}

$("pick").onclick = async () => {
  // Reconnect the remembered file if Chrome just needs permission again;
  // otherwise open the picker (also how the file is changed).
  if (file && await file.queryPermission({ mode: "readwrite" }) !== "granted") {
    if (await file.requestPermission({ mode: "readwrite" }) === "granted") {
      showReselect(false); await queueReady; ready();
    } else {
      say(`Permission for ${file.name} was not granted. Click ` +
          '"Choose Word file" again to pick the file.');
    }
    return; // the permission prompt used up this click's gesture
  }
  await chooseFile("Choosing", queue.length
    ? () => `${queue.length} note(s) are queued for ${file.name}. ` +
            "Choose that same file so they save into it."
    : null);
};

$("reselect").onclick = () => chooseFile("Reselecting",
  picked => `That was ${picked.name}. Choose ${file.name} so your ` +
            "queued note saves into the right document.");

function clearInput(text, savedImages) {
  if (text && $("note").value.startsWith(text))
    $("note").value = $("note").value.slice(text.length);
  started = null;
  // Drop only the images just saved; any attached meanwhile stay.
  attachments = attachments.filter(a => !savedImages.includes(a));
  showAttachments();
}

// Queue durably (input clears only after), reserving the note's spot.
async function enqueue(lines, text, images) {
  const anchor = await captureAnchor(file);
  queue.push({ name: file.name, lines, anchor: anchor || null, images });
  await persistQueue();
  clearInput(text, images);
  return anchor;
}
const queuedSay = anchor => say(queuedMsg() + (anchor?.type === "placeholder"
  ? " It will land on your [[NOTEJUMP]] marker."
  : anchor ? " Its spot in the document is reserved."
  : " Couldn't reserve its spot, so it will go at the end, unless you " +
    "type [[NOTEJUMP]] in Word where it should land."));

$("save").onclick = async () => {
  const text = $("note").value;
  if (!text.trim() && !attachments.length) return;
  if (!file) return say("Choose a Word file first.");
  // Ask for file permission first, while this click still counts as a
  // user gesture; after other awaits Chrome may refuse the prompt and
  // the save fails even though the file was chosen before.
  const permP = file.requestPermission({ mode: "readwrite" })
    .catch(e => e);
  await queueReady;
  const perm = await permP;
  if (perm !== "granted")
    return say(`Not saved (file permission): ${perm?.message || perm}. ` +
               'Click "Choose Word file" to reconnect it, then Save again. ' +
               "Your note is kept above.");
  const s = started ? await Promise.race([
    started.catch(() => null),
    new Promise(r => setTimeout(() => r(null), 2000))]) : null;
  const stamp = s === null ? "no video" : [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60]
    .map(n => String(n).padStart(2, "0")).join(":");
  const label = attachments.length > 1 ? `Images (${attachments.length})`
    : attachments[0]?.kind === "snapshot" ? "Snapshot" : "Pasted image";
  const lines = (text.trim() ? `[${stamp}] ${text}` : `[${stamp}] ${label}`).split("\n");
  const images = [...attachments];
  $("save").disabled = true;
  try {
    if (needReselect || queue.some(e => e.name === file.name)) {
      const anchor = await enqueue(lines, text, images); // keep queue order
      if (needReselect) say(reselectMsg());
      else { queuedSay(anchor); flushQueue(false); }
    } else {
      await saveNoteToFile(file, lines, { images,
        onWait: () => say("File is busy, retrying…") });
      clearInput(text, images);
      say(`Saved to ${file.name}`);
    }
  } catch (e) {
    if (e.name === "FileLockedError" || e.name === "StaleHandleError") {
      try {
        const anchor = await enqueue(lines, text, images);
        if (e.name === "StaleHandleError") { showReselect(true); say(reselectMsg()); }
        else queuedSay(anchor);
      } catch (q) { say(`Not saved (queueing the note): ${q.message}. It is kept above.`); }
    } else say(`Not saved (${e.stage || "writing the file"}): ${e.message}. Your note is kept above.`);
  }
  $("save").disabled = false;
};

restoreFile();
