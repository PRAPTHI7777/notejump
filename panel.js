const $ = id => document.getElementById(id);
let video = null; // { id, title, tabId }
let notes = [];

const clock = s => [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60]
  .map(n => String(n).padStart(2, "0")).join(":");

async function currentVideo() {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.url?.startsWith("https://www.youtube.com/watch")) return null;
  const id = new URL(tab.url).searchParams.get("v");
  return id && { id, tabId: tab.id, title: (tab.title || id).replace(/ - YouTube$/, "") };
}

// Runs code inside the YouTube page
async function inPage(tabId, func, args = []) {
  const [r] = await chrome.scripting.executeScript({ target: { tabId }, func, args });
  return r.result;
}

async function load() {
  const v = await currentVideo();
  const saved = v ? (await chrome.storage.local.get(v.id))[v.id] : null;
  video = v;
  notes = saved || [];
  render();
}

function render() {
  $("title").textContent = video ? video.title : "Open a YouTube video";
  $("list").replaceChildren(...notes.map((n, i) => {
    const li = document.createElement("li");
    const jump = document.createElement("button");
    jump.className = "time";
    jump.textContent = clock(n.t);
    jump.onclick = () => inPage(video.tabId, t => { document.querySelector("video").currentTime = t; }, [n.t]);
    const text = document.createElement("span");
    text.textContent = n.text;
    const del = document.createElement("button");
    del.textContent = "Delete";
    del.onclick = async () => { notes.splice(i, 1); await save(); };
    li.append(jump, text, del);
    return li;
  }));
}

async function save() {
  await chrome.storage.local.set({ [video.id]: notes });
  render();
}

async function add() {
  const text = $("note").value.trim();
  if (!text) return;
  await load(); // make sure we are on the video that is showing now
  if (!video) { $("status").textContent = "Open a YouTube video to add a note."; return; }
  const t = await inPage(video.tabId, () => Math.floor(document.querySelector("video")?.currentTime || 0));
  notes.push({ t, text });
  notes.sort((a, b) => a.t - b.t);
  await save();
  $("note").value = "";
  $("status").textContent = "";
}

function download(ext) {
  if (!video || !notes.length) { $("status").textContent = "Add a note first."; return; }
  const link = t => `https://youtu.be/${video.id}?t=${t}`;
  const lines = notes.map(n => ext === "md"
    ? `- [${clock(n.t)}](${link(n.t)}) ${n.text.replace(/\n/g, "\n  ")}`
    : `[${clock(n.t)}] ${n.text}`);
  const head = ext === "md" ? `# ${video.title}` : video.title;
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([`${head}\n\n${lines.join("\n")}\n`], { type: "text/plain" }));
  a.download = `${video.title.replace(/[\\/:*?"<>|]/g, "").slice(0, 60) || video.id}.${ext}`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

$("add").onclick = add;
$("note").onkeydown = e => { if (e.key === "Enter" && e.ctrlKey) add(); };
$("txt").onclick = () => download("txt");
$("md").onclick = () => download("md");
chrome.tabs.onActivated.addListener(load);
chrome.tabs.onUpdated.addListener((_, change, tab) => { if (tab.active && (change.url || change.title)) load(); });
load();
