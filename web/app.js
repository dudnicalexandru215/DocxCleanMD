// Interfața versiunii web. Python (Pyodide) rulează în worker.js; aici doar
// alegem fișierele, trimitem octeții și arătăm rezultatul.
"use strict";

const $ = (id) => document.getElementById(id);
const worker = new Worker("worker.js", { type: "module" });
const pending = new Map();      // id cerere -> { resolve, reject, onProgress }
let nextId = 1;
let files = [];
let engineReady = false;
let busy = false;
// în aplicația Android (Capacitor) fișierele sunt deja pe telefon și un link
// <a download> nu funcționează în WebView: salvarea trece prin foaia „Trimite”
const NATIVE = window.Capacitor?.isNativePlatform?.() === true;
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const VERDICTS = {
  confirmed_programmatic: ["Risc ridicat", "high"],
  likely_programmatic: ["Risc ridicat", "high"],
  suspect_programmatic: ["Risc mediu", "mid"],
  weak_fingerprint: ["Risc scăzut", "low"],
  none: ["Nicio amprentă de generator", "none"],
};

function request(type, file, options, onProgress) {
  return file.arrayBuffer().then((buffer) => new Promise((resolve, reject) => {
    const id = nextId++;
    pending.set(id, { resolve, reject, onProgress });
    worker.postMessage({ id, type, name: file.name, bytes: buffer, options }, [buffer]);
  }));
}

worker.onmessage = (event) => {
  const msg = event.data;
  if (msg.type === "status") {
    $("engine").textContent = msg.text + "...";
    return;
  }
  if (msg.type === "ready") {
    engineReady = true;
    $("engine").textContent = NATIVE ? "Gata." : "Gata. Poți lucra și fără internet după prima încărcare.";
    $("engine").className = "engine ready";
    refreshButtons();
    return;
  }
  if (msg.type === "fatal") {
    $("engine").textContent = "Nu s-a putut încărca motorul de procesare. Verifică internetul și reîncarcă pagina.";
    $("engine").className = "engine error";
    console.error(msg.text);
    return;
  }
  const job = pending.get(msg.id);
  if (!job) return;
  if (msg.type === "progress") {
    job.onProgress?.(msg.step, msg.label);
    return;
  }
  pending.delete(msg.id);
  if (msg.type === "error") job.reject(new Error(msg.text));
  else job.resolve(msg);
};

function refreshButtons() {
  const can = engineReady && files.length > 0 && !busy;
  $("clean").disabled = !can;
  $("scan").disabled = !(engineReady && files.length === 1 && !busy);
}

function el(tag, text, className) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function setFiles(list) {
  files = Array.from(list).filter((f) => f.name.toLowerCase().endsWith(".docx"));
  const skipped = list.length - files.length;
  const ul = $("files");
  ul.replaceChildren();
  for (const f of files) {
    const li = el("li");
    li.append(el("span", f.name, "name"), el("span", `${Math.max(1, Math.round(f.size / 1024))} KB`, "state"));
    ul.append(li);
  }
  $("drop-title").textContent = files.length ? "Alege alte documente" : "Alege documentele .docx";
  $("result").replaceChildren();
  if (skipped) {
    const what = skipped === 1 ? "1 fișier ignorat" : `${skipped} fișiere ignorate`;
    $("result").append(el("p", `${what}: se acceptă doar .docx.`, "warn"));
  }
  refreshButtons();
}

function rowState(index, text, kind) {
  const state = $("files").children[index]?.querySelector(".state");
  if (state) {
    state.textContent = text;
    state.className = "state" + (kind ? " " + kind : "");
  }
}

function options() {
  return {
    preset: $("preset").value,
    ai: $("opt-ai").checked,
    deep: $("opt-deep").checked,
    rm: $("opt-rm").checked,
    toc: $("opt-toc").checked,
    header: $("header").value,
  };
}

function list(items, className) {
  const ul = el("ul", undefined, className);
  for (const item of items) ul.append(el("li", item));
  return ul;
}

async function cleanAll() {
  const opts = options();
  if (!opts.ai && !opts.rm) {
    $("result").replaceChildren(el("p", "Pornește cel puțin o opțiune în „Setări avansate”.", "warn"));
    return;
  }
  localStorage.setItem("docxclean-options", JSON.stringify(opts));
  busy = true;
  refreshButtons();
  const result = $("result");
  result.replaceChildren();
  $("progress").hidden = false;
  const total = files.length;
  for (const [i, file] of files.entries()) {
    rowState(i, "se procesează");
    try {
      const msg = await request("clean", file, opts, (step, label) => {
        const prefix = total > 1 ? `Documentul ${i + 1} din ${total}. ` : "";
        $("progress-label").textContent = `${prefix}Pasul ${step} din 4: ${label}`;
        $("progress-bar").value = (i + step / 4) / total;
      });
      rowState(i, "salvat", "ok");
      showCleaned(msg);
    } catch (err) {
      rowState(i, "eroare", "err");
      result.append(el("h2", file.name), el("p", err.message, "err"));
    }
  }
  $("progress").hidden = true;
  busy = false;
  refreshButtons();
}

function toBase64(bytes) {
  let binary = "";
  const CHUNK = 0x8000;   // String.fromCharCode are limită de argumente
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  }
  return btoa(binary);
}

async function shareNative(name, bytes) {
  const { Filesystem, Share } = window.Capacitor.Plugins;
  const { uri } = await Filesystem.writeFile({ path: name, data: toBase64(bytes), directory: "CACHE" });
  await Share.share({ title: name, url: uri, dialogTitle: "Salvează sau trimite documentul" });
}

function saveButton(msg) {
  if (!NATIVE) {
    const link = el("a", `Descarcă ${msg.name}`, "download");
    link.href = URL.createObjectURL(new Blob([msg.bytes], { type: DOCX_MIME }));
    link.download = msg.name;
    return link;
  }
  const button = el("button", `Salvează sau trimite ${msg.name}`, "primary");
  button.type = "button";
  const bytes = new Uint8Array(msg.bytes);
  button.addEventListener("click", () => shareNative(msg.name, bytes).catch((err) => {
    // închiderea foii fără alegere vine tot ca eroare: nu e nimic de arătat
    if (!/cancel/i.test(String(err?.message))) {
      console.error(err);
      button.after(el("p", "Nu am putut salva fișierul. Încearcă din nou.", "err"));
    }
  }));
  return button;
}

function showCleaned(msg) {
  const section = el("div");
  section.append(el("h2", msg.name, "ok"), saveButton(msg));
  if (msg.result.changes.length) section.append(el("p", "Ce s-a schimbat:"), list(msg.result.changes));
  else section.append(el("p", "Documentul era deja curat.", "muted"));
  if (msg.result.issues.length) {
    section.append(el("p", `De verificat manual (${msg.result.issues.length}):`, "warn"),
      list(msg.result.issues, "warn"));
  }
  $("result").append(section);
}

async function scanOne() {
  busy = true;
  refreshButtons();
  const result = $("result");
  result.replaceChildren(el("p", "Se scanează...", "muted"));
  try {
    const { result: r } = await request("scan", files[0], {});
    const [title, level] = VERDICTS[r.verdict_code] || VERDICTS.none;
    const details = el("details");
    details.append(el("summary", "Arată raportul complet"), el("pre", r.report));
    const facts = [
      r.technical ? `${r.technical} caractere invizibile sau fragmente ascunse (se elimină la curățare)`
        : "Nu s-au găsit caractere invizibile sau text ascuns",
      `Scor amprentă: ${r.points} puncte`,
    ];
    if (r.chat_residue) facts.push(`${r.chat_residue} resturi de chat sau șabloane necompletate: corectează-le manual`);
    result.replaceChildren(el("p", title, `verdict ${level}`), el("p", r.verdict_ro), list(facts), details);
  } catch (err) {
    result.replaceChildren(el("p", err.message, "err"));
  }
  busy = false;
  refreshButtons();
}

// --- evenimente ---
$("file").addEventListener("change", (e) => setFiles(e.target.files));
const drop = $("drop");
drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
drop.addEventListener("dragleave", () => drop.classList.remove("over"));
drop.addEventListener("drop", (e) => {
  e.preventDefault();
  drop.classList.remove("over");
  setFiles(e.dataTransfer.files);
});
$("clean").addEventListener("click", cleanAll);
$("scan").addEventListener("click", scanOne);

// setările de data trecută
try {
  const saved = JSON.parse(localStorage.getItem("docxclean-options") || "{}");
  if (saved.preset) $("preset").value = saved.preset;
  for (const key of ["ai", "deep", "rm", "toc"]) {
    if (typeof saved[key] === "boolean") $("opt-" + key).checked = saved[key];
  }
  if (saved.header) $("header").value = saved.header;
} catch {
  localStorage.removeItem("docxclean-options");
}

if (NATIVE) {
  document.querySelector("footer").textContent =
    "Documentul se procesează pe telefon și nu se trimite nicăieri. Exportul PDF există doar în versiunea pentru PC.";
} else if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("sw.js").catch((err) => console.warn("fără mod offline:", err));
}
