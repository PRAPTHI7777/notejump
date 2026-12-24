const $ = id => document.getElementById(id);
const say = msg => { $("status").textContent = msg; };
let file = null;        // the one chosen Word file
let started = null;     // video time when typing began
let queue = [];         // notes waiting for Word to close (durable)
let flushing = false;
let needReselect = false; // Word replaced the file; handle is stale
let snapshot = null;      // {dataUrl,width,height} for the next saved note

// IndexedDB: file handle + queue survive panel close/reopen.
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open("notejump", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("kv");
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function kvGet(key) {
  const db = await idb();
  return new Promise(res => {
    const q = db.transaction("kv").objectStore("kv").get(key);
    q.onsuccess = () => res(q.result ?? null);
    q.onerror = () => res(null);
  });
}
async function kvSet(key, value) {
  const db = await idb();
  return new Promise((res, rej) => {
    const tx = db.transaction("kv", "readwrite");
    tx.objectStore("kv").put(value, key);
    tx.oncomplete = () => res();
    tx.onerror = () => rej(tx.error);
  });
}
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


// Snapshot: the user drags a rectangle on the page; only that region
// is captured. pickRegion runs inside the page (injected), so it must
// stay self-contained. It removes its overlay and waits two frames
// before resolving, so the overlay is never in the screenshot.
// activeTab + scripting cover the tab the panel was opened from; no
// broad host access needed. The side panel is outside the page
// viewport, so coordinates map straight onto captureVisibleTab.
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
    const img = new Image();
    await new Promise((res, rej) => { img.onload = res; img.onerror = rej; img.src = shot; });
    const { sx, sy, sw, sh } = cropToPixels(rect, img.width, img.height);
    const scale = Math.min(1, 1280 / sw); // cap width, keep text readable
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(sw * scale);
    canvas.height = Math.round(sh * scale);
    canvas.getContext("2d").drawImage(img, sx, sy, sw, sh,
      0, 0, canvas.width, canvas.height);
    return { dataUrl: canvas.toDataURL("image/jpeg", 0.85),
             width: canvas.width, height: canvas.height, at: rect.at };
  } catch (e) { e.stage = stage; throw e; }
}

function showSnapshot() {
  $("snapbox").hidden = !snapshot;
  if (snapshot) $("snapimg").src = snapshot.dataUrl;
}
$("snapshot").onclick = async () => {
  // captureVisibleTab needs activeTab or <all_urls>; the YouTube host
  // permission alone is not enough, and activeTab is lost when the tab
  // navigates after the panel opens. Ask for the optional all-sites
  // permission here, inside the click gesture; if declined, activeTab
  // may still cover this tab, so try the capture anyway.
  const permP = chrome.permissions.request({ origins: ["<all_urls>"] })
    .catch(() => false);
  $("snapshot").disabled = true;
  say("Drag on the page to select the part to snapshot. Esc or right-click cancels.");
  try {
    await permP;
    const picked = await captureSnapshot();
    if (picked.cancelled) {
      say(picked.small ? "Selection too small, snapshot cancelled."
        : "Snapshot cancelled." + (snapshot ? " Previous snapshot kept." : ""));
    } else {
      snapshot = picked;
      if (!started && snapshot.at !== null) started = Promise.resolve(snapshot.at);
      showSnapshot();
      say("Snapshot attached. It will save with your next note " +
          "(or press Save now to save it on its own).");
    }
  } catch (e) {
    say(`Snapshot failed while ${e.stage || "capturing"}: ${e.message}` +
        (/permission|activeTab|all_urls/i.test(e.message)
          ? " Allow the site-access prompt, or click the NoteJump icon " +
            "on this tab, then try Snapshot again." : ""));
  }
  $("snapshot").disabled = false;
};
$("snapremove").onclick = () => { snapshot = null; showSnapshot(); say("Snapshot removed."); };

const queuedMsg = () => `${queue.length} note${queue.length === 1 ? "" : "s"} queued. ` +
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
      (name, lines, batch) => saveNoteToFile(file, lines,
        { tries: 1, entries: batch, permissionGranted: true }),
      async remaining => { queue = remaining; await persistQueue(); });
    queue = result.queue;
    await persistQueue();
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

$("pick").onclick = async () => {
  try {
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
    const picked = await pickFile();
    if (queue.length && file && picked.name !== file.name)
      return say(`${queue.length} note(s) are queued for ${file.name}. ` +
                 "Choose that same file so they save into it.");
    await adoptFile(picked);
  } catch (e) { if (e.name !== "AbortError") say(`Choosing the file failed: ${e.message}`); }
};

$("reselect").onclick = async () => {
  try {
    const picked = await pickFile();
    if (file && picked.name !== file.name)
      return say(`That was ${picked.name}. Choose ${file.name} so your ` +
                 "queued note saves into the right document.");
    await adoptFile(picked);
  } catch (e) { if (e.name !== "AbortError") say(`Reselecting the file failed: ${e.message}`); }
};

function clearInput(text) {
  if (text && $("note").value.startsWith(text))
    $("note").value = $("note").value.slice(text.length);
  started = null;
  snapshot = null; showSnapshot();
}

// Queue durably (input clears only after), reserving the note's spot.
async function enqueue(lines, text, image) {
  const anchor = await captureAnchor(file);
  queue.push(makeQueueEntry(file.name, lines, anchor, image));
  await persistQueue();
  clearInput(text);
  return anchor;
}
const queuedSay = anchor => say(queuedMsg() + (anchor?.type === "placeholder"
  ? " It will land on your [[NOTEJUMP]] marker."
  : anchor ? " Its spot in the document is reserved."
  : " Couldn't reserve its spot, so it will go at the end, unless you " +
    "type [[NOTEJUMP]] in Word where it should land."));

$("save").onclick = async () => {
  const text = $("note").value;
  if (!text.trim() && !snapshot) return;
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
  const lines = (text.trim() ? `[${stamp}] ${text}` : `[${stamp}] Snapshot`).split("\n");
  const image = snapshot;
  $("save").disabled = true;
  try {
    if (needReselect || queue.some(e => e.name === file.name)) {
      const anchor = await enqueue(lines, text, image); // keep queue order
      if (needReselect) say(reselectMsg());
      else { queuedSay(anchor); flushQueue(false); }
    } else {
      await saveNoteToFile(file, lines, { image, permissionGranted: true,
        onWait: () => say("File is busy, retrying…") });
      clearInput(text);
      say(`Saved to ${file.name}`);
    }
  } catch (e) {
    if (e.name === "FileLockedError" || e.name === "StaleHandleError") {
      try {
        const anchor = await enqueue(lines, text, image);
        if (e.name === "StaleHandleError") { showReselect(true); say(reselectMsg()); }
        else queuedSay(anchor);
      } catch (q) { say(`Not saved (queueing the note): ${q.message}. It is kept above.`); }
    } else say(`Not saved (${e.stage || "writing the file"}): ${e.message}. Your note is kept above.`);
  }
  $("save").disabled = false;
};

restoreFile();
