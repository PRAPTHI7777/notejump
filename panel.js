const $ = id => document.getElementById(id);
const say = msg => { $("status").textContent = msg; };
let file = null;        // the one chosen Word file
let started = null;     // video time when typing began
let queue = [];         // notes waiting for Word to close (durable)
let flushing = false;
let needReselect = false; // Word replaced the file; handle is stale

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
      (name, lines, batch) => saveNoteToFile(file, lines, { tries: 1, entries: batch }),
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
    if (announce) say(`Queued notes not saved yet: ${e.message}`);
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
  } catch {}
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
    if (file && await file.queryPermission({ mode: "readwrite" }) !== "granted" &&
        await file.requestPermission({ mode: "readwrite" }) === "granted") {
      showReselect(false); await queueReady; ready();
      return;
    }
    const picked = await pickFile();
    if (queue.length && file && picked.name !== file.name)
      return say(`${queue.length} note(s) are queued for ${file.name}. ` +
                 "Choose that same file so they save into it.");
    await adoptFile(picked);
  } catch (e) { if (e.name !== "AbortError") say(e.message); }
};

$("reselect").onclick = async () => {
  try {
    const picked = await pickFile();
    if (file && picked.name !== file.name)
      return say(`That was ${picked.name}. Choose ${file.name} so your ` +
                 "queued note saves into the right document.");
    await adoptFile(picked);
  } catch (e) { if (e.name !== "AbortError") say(e.message); }
};

function clearInput(text) {
  if ($("note").value.startsWith(text)) $("note").value = $("note").value.slice(text.length);
  started = null;
}

// Queue durably (input clears only after), reserving the note's spot.
async function enqueue(lines, text) {
  const anchor = await captureAnchor(file);
  queue.push(makeQueueEntry(file.name, lines, anchor));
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
  if (!text.trim()) return;
  if (!file) return say("Choose a Word file first.");
  await queueReady;
  const s = started ? await started.catch(() => null) : null;
  const stamp = s === null ? "no video" : [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60]
    .map(n => String(n).padStart(2, "0")).join(":");
  const lines = `[${stamp}] ${text}`.split("\n");
  $("save").disabled = true;
  try {
    if (needReselect || queue.some(e => e.name === file.name)) {
      const anchor = await enqueue(lines, text); // keep queue order
      if (needReselect) say(reselectMsg());
      else { queuedSay(anchor); flushQueue(false); }
    } else {
      await saveNoteToFile(file, lines, { onWait: () => say("File is busy, retrying…") });
      clearInput(text);
      say(`Saved to ${file.name}`);
    }
  } catch (e) {
    if (e.name === "FileLockedError" || e.name === "StaleHandleError") {
      try {
        const anchor = await enqueue(lines, text);
        if (e.name === "StaleHandleError") { showReselect(true); say(reselectMsg()); }
        else queuedSay(anchor);
      } catch { say("Not saved: could not queue the note. It is kept above."); }
    } else say(`Not saved: ${e.message}. Your note is kept above.`);
  }
  $("save").disabled = false;
};

restoreFile();
