const $ = id => document.getElementById(id);
const say = msg => { $("status").textContent = msg; };
let file = null;    // the chosen Word file
let started = null; // video time when typing began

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

$("pick").onclick = async () => {
  try {
    [file] = await showOpenFilePicker({ types: [{ description: "Word document",
      accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"] } }] });
    say(`Saving to ${file.name}`);
  } catch (e) {
    if (e.name !== "AbortError") say(e.message);
  }
};

$("save").onclick = async () => {
  const text = $("note").value;
  if (!text.trim()) return;
  if (!file) return say("Choose a Word file first.");
  $("save").disabled = true;
  try {
    if (await file.requestPermission({ mode: "readwrite" }) !== "granted") throw new Error("Permission denied");
    const s = await started;
    const stamp = s === null ? "no video" : [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60]
      .map(n => String(n).padStart(2, "0")).join(":");
    const zip = await JSZip.loadAsync(await file.getFile());
    const xml = await zip.file("word/document.xml").async("string");
    zip.file("word/document.xml", addParagraphs(xml, `[${stamp}] ${text}`.split("\n")));
    const out = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
    const writer = await file.createWritable();
    await writer.write(out);
    await writer.close();
    $("note").value = $("note").value.slice(text.length);
    started = null;
    say(`Saved to ${file.name}`);
  } catch (e) {
    say(`Not saved: ${e.message}. Close the file in Word and try again.`);
  }
  $("save").disabled = false;
};
