// Interfața versiunii pentru telefon. Python (Pyodide) rulează în worker.js; aici
// alegem fișierele, trimitem octeții și arătăm rezultatul. Aceleași pagini ca la PC:
// Acasă, Curățare, Verificare, Grupe, Activitate, Reguli și Setări, cu navigarea jos.
"use strict";

const $ = (id) => document.getElementById(id);
const worker = new Worker("worker.js", { type: "module" });
const pending = new Map();      // id cerere -> { resolve, reject, onProgress }
let nextId = 1;
let files = [];
let mode = "clean";
let engineReady = false;
let busy = false;
let profiles = null;            // profilurile incluse, de la Python
let lastClean = null;           // { original: File, name, bytes } pentru „Înainte și după”
// în aplicația Android (Capacitor) un link <a download> nu funcționează în
// WebView: salvarea trece prin foaia „Trimite”
const NATIVE = window.Capacitor?.isNativePlatform?.() === true;
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
// .pdf și .pptx se citesc doar la PC (pypdf și python-pptx nu sunt în Pyodide)
const EXTS = [".docx", ".txt", ".md", ".markdown"];
// verificarea și compararea iau doar textul, deci și din formatele astea (docxclean/core/formats.py);
// .ppt și scanările cer PowerPoint sau Tesseract, care sunt doar pe PC
const CODE_EXTS = [".py", ".cs", ".js", ".ts", ".jsx", ".tsx", ".java", ".kt", ".c", ".h", ".cpp",
  ".hpp", ".php", ".sql", ".css", ".scss", ".go", ".rb", ".vb", ".swift", ".dart", ".pas", ".xaml", ".sh", ".ps1"];
const CHECK_EXTS = [...EXTS, ".pdf", ".pptx", ".odt", ".odp", ".html", ".htm", ".epub", ".ipynb", ".tex",
  ".zip", ...CODE_EXTS];
const extsFor = (forCheck) => (forCheck ? CHECK_EXTS : EXTS);
const hasExt = (name, exts) => exts.some((ext) => name.toLowerCase().endsWith(ext));
const CUSTOM = "custom";

const VERDICTS = {
  confirmed_programmatic: ["Risc ridicat", "high"],
  likely_programmatic: ["Risc ridicat", "high"],
  suspect_programmatic: ["Risc mediu", "mid"],
  weak_fingerprint: ["Risc scăzut", "low"],
  none: ["Nicio amprentă de generator", "none"],
  na: ["Fără amprentă: nu e .docx", "low"],
};
const RISK_ORDER = ["confirmed_programmatic", "likely_programmatic", "suspect_programmatic", "weak_fingerprint", "na", "none"];
const KIND_LABELS = { ai: "Urmă AI", ai_style: "Stil tipic AI", copy: "Semn de copiere", typo: "Greșeală de scriere" };
// la fel ca HIGH_SHARE și MIN_SHOWN din docxclean/compare/similarity.py
const HIGH_SHARE = 30;
const MIN_SHOWN = 5;
// la fel ca SUGGESTED din docxclean/ui/pages/rules.py
const SUGGESTED = ["este important de menționat", "în concluzie", "joacă un rol crucial",
  "în era digitală", "nu în ultimul rând", "în lumea de astăzi", "un aspect esențial", "merită subliniat"];
const HISTORY_MAX = 50;         // ca MAX_ENTRIES din docxclean/workspace/history.py
const HISTORY_KINDS = { clean: "Curățare", check: "Verificare", compare: "Comparare", title: "Foaia de titlu", group: "Grupe" };

// --- setări ---
const DEFAULTS = {
  style: "win11", theme: "light", accent: "stil",
  ai: true, deep: true, rm: true, toc: true, header: "",
  profile: "ctf", custom: null, kinds: Object.keys(KIND_LABELS), phrases: [], words: [], spelling: true, web: false, min_words: 300,
};
const STYLES = ["win11", "win10", "win7", "xp"];
const ACCENTS = ["stil", "verde", "albastru", "turcoaz", "grafit"];
let settings = loadSettings();

function loadSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem("docxclean-settings") || "null");
    if (saved) return { ...DEFAULTS, ...saved };
    // pagina veche ținea doar opțiunile de curățare, sub alt nume
    const old = JSON.parse(localStorage.getItem("docxclean-options") || "{}");
    localStorage.removeItem("docxclean-options");
    return { ...DEFAULTS, ...old, profile: old.preset || DEFAULTS.profile };
  } catch {
    localStorage.removeItem("docxclean-settings");
    return { ...DEFAULTS };
  }
}

function saveSettings() {
  localStorage.setItem("docxclean-settings", JSON.stringify(settings));
  applyTheme();
  updateSummary();
}

const darkQuery = window.matchMedia("(prefers-color-scheme: dark)");
function applyTheme() {
  const root = document.documentElement;
  const dark = settings.theme === "dark" || (settings.theme === "system" && darkQuery.matches);
  root.dataset.theme = dark ? "dark" : "light";
  root.dataset.style = STYLES.includes(settings.style) ? settings.style : "win11";
  root.dataset.accent = ACCENTS.includes(settings.accent) ? settings.accent : "stil";
  // bara de stare a telefonului ia culoarea barei de sus
  const bg = getComputedStyle(root).getPropertyValue("--bg").trim();
  if (bg) document.querySelector('meta[name="theme-color"]').content = bg;
}
darkQuery.addEventListener("change", applyTheme);
applyTheme();

// iconițele: fiecare <span class="icon" data-icon="..."> primește fișierul ca mască
function paintIcons(root = document) {
  for (const node of root.querySelectorAll(".icon[data-icon]")) {
    node.style.setProperty("--src", `url("icons/${node.dataset.icon}.svg")`);
    node.setAttribute("aria-hidden", "true");
  }
}

// --- istoricul (pagina Activitate), pe telefon ---
function loadHistory() {
  try {
    const items = JSON.parse(localStorage.getItem("docxclean-history") || "[]");
    return Array.isArray(items) ? items : [];
  } catch {
    return [];
  }
}

function addHistory(kind, names, summary) {
  const items = loadHistory();
  items.unshift({ kind, files: names, summary, when: Date.now() });
  localStorage.setItem("docxclean-history", JSON.stringify(items.slice(0, HISTORY_MAX)));
  renderRecent();
}

// „Azi”, „Ieri” sau data, ca day_label din docxclean/workspace/history.py
function dayLabel(when) {
  const day = new Date(when);
  const today = new Date();
  const start = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  const diff = Math.round((start(today) - start(day)) / 86400000);
  if (diff === 0) return "Azi";
  if (diff === 1) return "Ieri";
  return day.toLocaleDateString("ro-MD", { day: "numeric", month: "long", year: "numeric" });
}

const timeOf = (when) => new Date(when).toLocaleTimeString("ro-MD", { hour: "2-digit", minute: "2-digit" });

function historyRow(item) {
  const li = el("li");
  const text = el("span", undefined, "name");
  text.append(el("span", item.files.join(", ")),
    el("span", `${HISTORY_KINDS[item.kind] || item.kind}, ${timeOf(item.when)}. ${item.summary}`, "muted small block"));
  li.append(text);
  return li;
}

function renderRecent() {
  const items = loadHistory().slice(0, 5);
  $("recent").replaceChildren(...items.map(historyRow));
  $("recent-empty").hidden = items.length > 0;
}

function renderActivity() {
  const items = loadHistory();
  const box = $("activity");
  box.replaceChildren();
  let day = null;
  let ul = null;
  for (const item of items) {
    const label = dayLabel(item.when);
    if (label !== day) {
      day = label;
      ul = el("ul", undefined, "list");
      box.append(el("p", label, "day"), ul);
    }
    ul.append(historyRow(item));
  }
  $("activity-empty").hidden = items.length > 0;
  $("activity-clear").hidden = items.length === 0;
}

// --- legătura cu workerul ---
async function request(type, { file, files: many, options, onProgress } = {}) {
  const payload = { type, options };
  const transfer = [];
  if (file) {
    payload.name = file.name;
    payload.bytes = await file.arrayBuffer();
    transfer.push(payload.bytes);
  }
  if (many) {
    payload.files = [];
    for (const f of many) {
      const bytes = await f.arrayBuffer();
      payload.files.push({ name: f.name, bytes });
      transfer.push(bytes);
    }
  }
  return new Promise((resolve, reject) => {
    payload.id = nextId++;
    pending.set(payload.id, { resolve, reject, onProgress });
    worker.postMessage(payload, transfer);
  });
}

worker.onmessage = (event) => {
  const msg = event.data;
  if (msg.type === "status") {
    $("engine").textContent = msg.text + "...";
    return;
  }
  if (msg.type === "ready") {
    engineReady = true;
    $("engine").textContent = NATIVE ? "Gata de lucru." : "Gata de lucru. Merge și fără internet după prima încărcare.";
    $("engine").className = "engine ready";
    refreshButtons();
    buildTitleForm();
    loadProfiles();
    if (current === "student") renderStudent();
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

// --- mici ajutoare ---
function el(tag, text, className) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function button(text, className, onClick) {
  const b = el("button", text, className);
  b.type = "button";
  b.addEventListener("click", onClick);
  return b;
}

function icon(name) {
  const span = el("span", undefined, "icon");
  span.dataset.icon = name;
  span.style.setProperty("--src", `url("icons/${name}.svg")`);
  span.setAttribute("aria-hidden", "true");
  return span;
}

function list(items, className) {
  const ul = el("ul", undefined, className);
  for (const item of items) ul.append(el("li", item));
  return ul;
}

// „1 fișier”, „3 fișiere”, „21 de fișiere”: în română „de” apare de la 20 în sus
function count(n, one, many) {
  if (n === 1) return `1 ${one}`;
  const rest = n % 100;
  return rest === 0 || rest >= 20 ? `${n} de ${many}` : `${n} ${many}`;
}

const isDocx = (f) => f.name.toLowerCase().endsWith(".docx");
const verdictOf = (code) => VERDICTS[code] || VERDICTS.none;

// --- navigarea: file de jos și pagini interioare. Butonul „înapoi” al telefonului
// (și săgeata din bara de sus) întoarce la pagina de dinainte
const TITLES = {
  home: "DocxClean MD", work: "Curățare", review: "Înainte și după", report: "Raport",
  groups: "Grupe", group: "Grupa", student: "Student", more: "Mai mult",
  activity: "Activitate", rules: "Reguli", settings: "Setări",
};
const TAB_OF = { home: "home", groups: "groups", group: "groups", student: "groups",
  more: "more", activity: "more", rules: "more", settings: "more" };
let current = "home";
let basePage = "home";          // pagina filei de jos, sub paginile interioare
let depth = 0;                  // câte pagini interioare sunt deschise peste o filă
// grupa, tema aleasă în ea (null = toate, "" = fără temă) și studentul deschise
const view = { group: null, theme: null, student: null };
const ALL_THEMES = "*";
let reportTitle = "";

function render(page, title) {
  current = page;
  for (const section of document.querySelectorAll(".page")) section.hidden = section.dataset.page !== page;
  // raportul și „Înainte și după” țin de fila din care s-au deschis
  const tab = basePage === "work" ? mode : TAB_OF[basePage];
  for (const b of document.querySelectorAll(".tabs button")) {
    if (b.dataset.tab === tab) b.setAttribute("aria-current", "page");
    else b.removeAttribute("aria-current");
  }
  $("page-title").textContent = title || (page === "work" ? (mode === "clean" ? "Curățare" : "Verificare") : TITLES[page]);
  $("back").hidden = depth === 0;
  window.scrollTo(0, 0);
  if (page === "home") renderRecent();
  if (page === "activity") renderActivity();
  if (page === "rules") renderRules();
  if (page === "groups") renderGroups();
  if (page === "group") renderGroup();
  if (page === "student") renderStudent();
}

function titleOf(page) {
  if (page === "group") return view.group?.name;
  if (page === "student") return view.student?.name;
  if (page === "report") return reportTitle;
  return undefined;
}

// o filă de jos: istoricul paginilor interioare se golește
function openTab(tab) {
  if (busy && (tab === "clean" || tab === "check") && tab !== mode) return;
  if (depth > 0) {
    const steps = depth;
    depth = 0;
    ignorePop = true;
    history.go(-steps);
  }
  if (tab === "clean" || tab === "check") {
    setMode(tab);
    basePage = "work";
  } else {
    basePage = tab;
  }
  render(basePage);
}

function openPage(page) {
  depth += 1;
  history.pushState({ page, group: view.group?.id, student: view.student?.id }, "");
  render(page, titleOf(page));
}

let ignorePop = false;
window.addEventListener("popstate", (e) => {
  if (ignorePop) {
    ignorePop = false;
    return;
  }
  depth = Math.max(0, depth - 1);
  const page = e.state?.page;
  if (page) render(page, titleOf(page));
  else render(basePage);
});
$("back").addEventListener("click", () => history.back());

function go(target) {
  if (target === "clean" || target === "check" || target === "groups" || target === "home") {
    openTab(target);
  } else if (target === "title") {
    openTab("clean");
    $("title-panel").hidden = false;
    if (!files.length) $("result").replaceChildren(el("p", "Alege documentul la care adaugi foaia de titlu.", "muted"));
  } else {
    openPage(target);
  }
}
for (const node of document.querySelectorAll("[data-go]")) {
  node.addEventListener("click", () => go(node.dataset.go));
}
for (const b of document.querySelectorAll(".tabs button")) {
  b.addEventListener("click", () => openTab(b.dataset.tab));
}

function showReport(title, verdict, html, actions) {
  reportTitle = title;
  $("report-verdict").textContent = verdict.text;
  $("report-verdict").className = "report-verdict " + (verdict.kind || "");
  // raportul are doar HTML și CSS; sandbox fără scripturi, ca un document străin
  $("report-frame").srcdoc = html;
  $("report-actions").replaceChildren(...actions);
  openPage("report");
}

// --- mod și listă de fișiere ---
function setMode(next) {
  if (mode === next) return;
  mode = next;
  $("secondary-clean").hidden = mode !== "clean";
  $("secondary-check").hidden = mode !== "check";
  $("archive").hidden = mode !== "check";
  $("title-panel").hidden = true;
  $("result").replaceChildren();
  updateSummary();
  refreshButtons();
}

function setFiles(chosen) {
  const all = Array.from(chosen);
  const exts = extsFor(mode === "check");
  files = all.filter((f) => hasExt(f.name, exts));
  const skipped = all.length - files.length;
  const ul = $("files");
  ul.replaceChildren();
  for (const f of files) {
    const li = el("li");
    li.append(el("span", f.name, "name"), el("span", `${Math.max(1, Math.round(f.size / 1024))} KB`, "state"));
    ul.append(li);
  }
  $("files-box").hidden = files.length === 0;
  $("files-title").textContent = count(files.length, "document", "documente");
  $("drop-title").textContent = files.length ? "Alege alte documente" : "Alege documentele";
  $("result").replaceChildren();
  lastClean = null;
  if (skipped) {
    $("result").append(el("p",
      `${count(skipped, "fișier ignorat", "fișiere ignorate")}: ${mode === "check"
        ? "pe telefon se verifică .docx, .pdf, .pptx, .odt, .html, .ipynb, .tex, .zip și codul sursă (.ppt și scanările doar pe PC)"
        : "pe telefon se curăță .docx, .txt și .md"}.`, "warn"));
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

function refreshButtons() {
  const idle = engineReady && !busy;
  const n = files.length;
  const docx = files.filter(isDocx).length;
  $("primary").textContent = mode === "clean"
    ? (n > 1 ? "Curăță documentele" : "Curăță documentul")
    : (n > 1 ? "Găsește greșelile în toate" : "Găsește greșelile");
  $("primary").disabled = !idle || n === 0;
  $("scan").disabled = !idle || n !== 1 || docx !== 1;
  $("title-open").disabled = !idle || n !== 1 || docx !== 1;
  $("title-make").disabled = !idle || n !== 1 || docx !== 1;
  $("group").disabled = !idle || n < 2;
  $("versions").disabled = !idle || n !== 2;
  $("archive").disabled = !idle || n !== 1;
  $("clear").disabled = busy;
  $("group-compare").disabled = !idle;
  $("student-check").disabled = !idle || !studentHasNew;
}

function startBusy() {
  busy = true;
  refreshButtons();
}

function endBusy() {
  busy = false;
  $("progress").hidden = true;
  refreshButtons();
}

// --- rezumatul setărilor sub listă, cu „Schimbă” ---
function currentProfile() {
  if (settings.profile === CUSTOM && settings.custom) return settings.custom;
  return profiles?.builtin.find((p) => p.id === settings.profile) || null;
}

function updateSummary() {
  const parts = [];
  if (mode === "clean") {
    const p = currentProfile();
    if (settings.rm) parts.push(p ? `Profil ${p.name}` : "Formatare academică");
    if (settings.ai) parts.push("urme AI");
    if (settings.rm && settings.toc) parts.push("cuprins");
    if (settings.header.trim()) parts.push("antet propriu");
    $("summary").textContent = parts.length ? parts.join(", ") : "Nicio curățare pornită";
  } else {
    const kinds = settings.kinds.filter((k) => k in KIND_LABELS);
    let text = kinds.length === 4 ? "Se marchează toate tipurile"
      : "Se marchează: " + kinds.map((k) => KIND_LABELS[k].toLowerCase()).join(", ");
    if (settings.phrases.length) text += `, plus ${count(settings.phrases.length, "expresie proprie", "expresii proprii")}`;
    $("summary").textContent = text;
  }
}

const checkOptions = () => ({ kinds: settings.kinds, phrases: settings.phrases,
  spelling: settings.spelling !== false, words: settings.words || [], min_words: settings.min_words ?? 300 });

// căutarea pe internet: câteva bucăți din lucrare, exact, în Wikipedia (docxclean/check/web_check.py).
// Python alege bucățile, pagina face cererile (din worker nu se poate ieși pe internet mereu).
async function wikiTitle(phrase, lang) {
  const query = new URLSearchParams({ action: "query", list: "search", format: "json", origin: "*",
    srsearch: `"${phrase}"`, srlimit: "1", srprop: "" });
  const res = await fetch(`https://${lang}.wikipedia.org/w/api.php?${query}`);
  if (!res.ok) throw new Error(`Wikipedia a răspuns ${res.status}`);
  const hits = (await res.json()).query?.search || [];
  return hits.length ? hits[0].title : "";
}

async function webFor(file, lang) {
  if (!settings.web) return undefined;
  const { result } = await request("web_samples", { file, options: { lang } });
  let error = "";
  for (const item of result.samples) {
    if (error) break;
    try {
      item.title = await wikiTitle(item.phrase, result.lang);
    } catch (err) {
      error = `Wikipedia nu răspunde (${err.message}); bucățile se pot căuta manual în Google.`;
    }
  }
  return { samples: result.samples, error };
}

// --- Curățare ---
function cleanOptions() {
  const opts = { ai: settings.ai, deep: settings.deep, rm: settings.rm, toc: settings.toc, header: settings.header };
  opts.profile = settings.profile === CUSTOM && settings.custom ? settings.custom : settings.profile;
  return opts;
}

async function cleanAll() {
  const opts = cleanOptions();
  if (!opts.ai && !opts.rm) {
    $("result").replaceChildren(el("p", "Pornește cel puțin o curățare în Setări.", "warn"));
    return;
  }
  startBusy();
  const result = $("result");
  result.replaceChildren();
  $("progress").hidden = false;
  const total = files.length;
  const done = [];
  for (const [i, file] of files.entries()) {
    rowState(i, "se procesează");
    try {
      const msg = await request("clean", {
        file, options: opts,
        onProgress: (step, label) => {
          const prefix = total > 1 ? `Documentul ${i + 1} din ${total}. ` : "";
          $("progress-label").textContent = `${prefix}Pasul ${step} din 4: ${label}`;
          $("progress-bar").value = (i + step / 4) / total;
        },
      });
      rowState(i, "gata", "ok");
      done.push({ file, msg });
    } catch (err) {
      rowState(i, "eroare", "err");
      done.push({ file, error: err.message });
    }
  }
  endBusy();
  const ok = done.filter((d) => !d.error).length;
  if (ok) addHistory("clean", files.map((f) => f.name), count(ok, "document curățat", "documente curățate"));
  if (total === 1) showCleaned(done[0]);
  else showCleanBatch(done);
}

function showCleaned({ file, msg, error }) {
  const result = $("result");
  if (error) {
    result.replaceChildren(el("h3", file.name), el("p", error, "err"));
    return;
  }
  const r = msg.result;
  lastClean = { original: file, name: r.out_name, bytes: new Uint8Array(msg.bytes) };
  result.replaceChildren(el("h3", r.out_name, "ok"), saveButton(r.out_name, lastClean.bytes),
    button("Înainte și după", "secondary", openReview));
  if (r.changes.length) result.append(el("p", "Ce s-a schimbat:"), list(r.changes));
  else result.append(el("p", "Documentul era deja curat.", "muted"));
  if (r.issues.length) {
    result.append(el("p", `De verificat manual (${r.issues.length}):`, "warn"), list(r.issues, "warn"));
  }
}

// mai multe fișiere: întâi erorile, apoi cele cu cele mai multe lucruri de
// verificat, ca la PC
function showCleanBatch(done) {
  const failed = done.filter((d) => d.error);
  const ok = done.filter((d) => !d.error).sort((a, b) => b.msg.result.issues.length - a.msg.result.issues.length);
  const result = $("result");
  const head = failed.length
    ? `${count(ok.length, "document curățat", "documente curățate")}, ${count(failed.length, "eroare", "erori")}`
    : `${count(ok.length, "document curățat", "documente curățate")}`;
  result.replaceChildren(el("h3", head, failed.length ? "warn" : "ok"));
  for (const d of failed) result.append(el("p", `${d.file.name}: ${d.error}`, "err"));
  for (const d of ok) {
    const r = d.msg.result;
    const n = r.issues.length;
    const note = n === 0 ? "fără probleme" : n === 1 ? "un lucru de verificat manual"
      : count(n, "lucru de verificat manual", "lucruri de verificat manual");
    const block = el("details");
    block.append(el("summary", `${r.out_name}: ${note}`));
    if (r.changes.length) block.append(list(r.changes));
    if (n) block.append(list(r.issues, "warn"));
    block.append(saveButton(r.out_name, d.msg.bytes, DOCX_MIME, "secondary"));
    result.append(block);
  }
}

async function scanOne() {
  startBusy();
  const result = $("result");
  result.replaceChildren(el("p", "Se scanează...", "muted"));
  try {
    const { result: r } = await request("scan", { file: files[0] });
    const [title, level] = verdictOf(r.verdict_code);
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
  endBusy();
}

// --- Înainte și după: fiecare schimbare a curățării se poate respinge ---
const CHANGE_KINDS = { changed: "Paragraf schimbat", removed: "Paragraf șters", added: "Paragraf adăugat" };
let reviewChanges = [];
const rejected = new Set();

async function openReview() {
  if (!lastClean) return;
  startBusy();
  try {
    const cleaned = new File([lastClean.bytes], lastClean.name, { type: DOCX_MIME });
    const { result: r } = await request("review", { files: [lastClean.original, cleaned] });
    reviewChanges = r.changes;
    rejected.clear();
    renderReview();
    openPage("review");
  } catch (err) {
    $("result").append(el("p", err.message, "err"));
  }
  endBusy();
}

function renderReview() {
  const ul = $("review-list");
  ul.replaceChildren();
  $("review-note").textContent = reviewChanges.length
    ? `${count(reviewChanges.length, "schimbare", "schimbări")} în text. Respinge ce nu vrei să păstrezi; formatarea nu se arată aici.`
    : "Curățarea nu a schimbat textul, doar formatarea.";
  for (const c of reviewChanges) {
    const li = el("li");
    li.append(el("span", CHANGE_KINDS[c.kind], "kind"));
    if (c.old) li.append(el("del", c.old));
    if (c.new) li.append(el("ins", c.new));
    const toggle = button("Respinge", "secondary", () => {
      if (rejected.has(c.id)) rejected.delete(c.id);
      else rejected.add(c.id);
      const off = rejected.has(c.id);
      li.classList.toggle("rejected", off);
      toggle.textContent = off ? "Păstrează" : "Respinge";
      toggle.setAttribute("aria-pressed", String(off));
      renderReviewActions();
    });
    toggle.setAttribute("aria-pressed", "false");
    li.append(toggle);
    ul.append(li);
  }
  renderReviewActions();
}

function renderReviewActions() {
  const box = $("review-actions");
  if (!reviewChanges.length) {
    box.replaceChildren();
    return;
  }
  const apply = button(rejected.size ? `Pune la loc ${count(rejected.size, "schimbare", "schimbări")}` : "Nimic de pus la loc",
    "primary", applyReview);
  apply.disabled = rejected.size === 0 || busy;
  box.replaceChildren(apply);
}

async function applyReview() {
  startBusy();
  try {
    const cleaned = new File([lastClean.bytes], lastClean.name, { type: DOCX_MIME });
    const { result: r, bytes } = await request("review_apply", {
      files: [lastClean.original, cleaned], options: { rejected: [...rejected] } });
    lastClean.bytes = new Uint8Array(bytes);
    $("review-actions").replaceChildren(
      el("p", `${count(r.undone, "schimbare pusă", "schimbări puse")} la loc.`, "ok"),
      saveButton(lastClean.name, lastClean.bytes));
    $("result").replaceChildren(el("h3", lastClean.name, "ok"), saveButton(lastClean.name, lastClean.bytes),
      el("p", `După „Înainte și după”: ${count(r.undone, "schimbare respinsă", "schimbări respinse")}.`, "muted"));
  } catch (err) {
    $("review-actions").append(el("p", err.message, "err"));
  }
  endBusy();
}

// --- Verificare ---
async function checkAll() {
  if (!await confirmShort(files)) return;
  startBusy();
  const result = $("result");
  result.replaceChildren();
  $("progress").hidden = false;
  const reports = [];
  for (const [i, file] of files.entries()) {
    rowState(i, "se verifică");
    $("progress-label").textContent = files.length > 1
      ? `Verific documentul ${i + 1} din ${files.length}` : "Caut greșelile și urmele AI";
    $("progress-bar").value = i / files.length;
    try {
      const web = await webFor(file);
      const msg = await request("check", { file, options: { ...checkOptions(), web } });
      rowState(i, count(msg.result.total, "loc", "locuri"), msg.result.total ? "" : "ok");
      reports.push({ file, msg });
    } catch (err) {
      rowState(i, "eroare", "err");
      reports.push({ file, error: err.message });
    }
  }
  endBusy();
  const ok = reports.filter((r) => !r.error);
  if (ok.length) {
    const risky = ok.filter((r) => verdictOf(r.msg.result.verdict_code)[1] === "high").length;
    addHistory("check", files.map((f) => f.name),
      count(ok.length, "document verificat", "documente verificate") + (risky ? `, ${risky} cu risc ridicat` : ""));
  }
  if (files.length === 1) {
    if (reports[0].error) result.replaceChildren(el("p", reports[0].error, "err"));
    else openCheckReport(reports[0].file.name, reports[0].msg.result, reports[0].msg.bytes);
    return;
  }
  showCheckBatch(reports);
}

function openCheckReport(name, r, bytes) {
  const stem = (r.out_name || name).replace(/\.\w+$/, "").replace(/_Verificare$/, "");
  const reportName = `${stem}_Verificare.html`;
  const actions = [];
  if (bytes) actions.push(saveButton(r.out_name, bytes));
  actions.push(saveButton(reportName, new TextEncoder().encode(r.html), "text/html", bytes ? "secondary" : "primary"));
  if (bytes) actions.push(el("p", "Copia .docx are aceleași locuri evidențiate, cu comentarii pe margine.", "muted small"));
  showReport(name, { text: r.verdict, kind: verdictOf(r.verdict_code)[1] }, r.html, actions);
}

// mai multe lucrări: un tabel, cele mai riscante primele (ca rezumatul de la PC)
function showCheckBatch(reports) {
  const ok = reports.filter((r) => !r.error).sort((a, b) =>
    RISK_ORDER.indexOf(a.msg.result.verdict_code) - RISK_ORDER.indexOf(b.msg.result.verdict_code)
    || b.msg.result.total - a.msg.result.total);
  const table = el("table");
  const head = el("tr");
  head.append(el("th", "Document"), el("th", "Verdict"), el("th", "Locuri", "num"));
  table.append(head);
  for (const rep of ok) {
    const r = rep.msg.result;
    const row = el("tr");
    const name = el("td");
    name.append(button(rep.file.name, "link", () => openCheckReport(rep.file.name, r, rep.msg.bytes)));
    const [title, level] = verdictOf(r.verdict_code);
    row.append(name, el("td", title, level === "high" ? "err" : level === "mid" ? "warn" : ""),
      el("td", String(r.total), "num"));
    table.append(row);
  }
  const result = $("result");
  result.replaceChildren(el("h3", count(ok.length, "document verificat", "documente verificate")),
    el("p", "Apasă pe un document ca să vezi raportul.", "muted small"), table);
  for (const rep of reports.filter((r) => r.error)) {
    result.append(el("p", `${rep.file.name}: ${rep.error}`, "err"));
  }
}

function groupVerdict(r) {
  const shown = r.pairs.filter((p) => p.share >= MIN_SHOWN);
  const high = shown.filter((p) => p.share >= HIGH_SHARE).length;
  const text = shown.length === 0
    ? "Nicio pereche cu text comun peste " + MIN_SHOWN + "%"
    : `${count(shown.length, "pereche are", "perechi au")} text comun` + (high ? `, ${high} peste ${HIGH_SHARE}%` : "");
  return { text, kind: high ? "high" : "", high };
}

const GROUP_NOTE = "Procentul arată ce parte din lucrarea mai scurtă se regăsește în cealaltă. Textul comun tuturor (cerințe, citate) nu se numără.";

async function compareGroup() {
  startBusy();
  $("result").replaceChildren(el("p", `Compar ${count(files.length, "lucrare", "lucrări")} între ele...`, "muted"));
  try {
    const { result: r } = await request("compare_group", { files });
    const verdict = groupVerdict(r);
    $("result").replaceChildren();
    for (const e of r.errors) $("result").append(el("p", `${e.name}: ${e.error}`, "err"));
    addHistory("compare", files.map((f) => f.name), verdict.text);
    showReport("Comparare între lucrări", verdict, r.html, [
      saveButton("Comparare_grup.html", new TextEncoder().encode(r.html), "text/html", "secondary"),
      el("p", GROUP_NOTE, "muted small"),
    ]);
  } catch (err) {
    $("result").replaceChildren(el("p", err.message, "err"));
  }
  endBusy();
}

async function compareVersions() {
  // versiunea veche e fișierul modificat mai demult, ca la PC
  const [old, recent] = [...files].sort((a, b) => a.lastModified - b.lastModified);
  startBusy();
  $("result").replaceChildren(el("p", `Compar ${old.name} cu ${recent.name}...`, "muted"));
  try {
    const { result: r, bytes } = await request("compare_versions", { files: [old, recent] });
    const changes = r.inserted + r.deleted;
    const text = changes === 0 ? "Versiunile au același text."
      : `${count(r.inserted, "cuvânt adăugat", "cuvinte adăugate")}, ${count(r.deleted, "cuvânt șters", "cuvinte șterse")}.`;
    addHistory("compare", [old.name, recent.name], text);
    $("result").replaceChildren(el("h3", r.out_name, "ok"), el("p", text),
      el("p", `Veche: ${old.name}. Nouă: ${recent.name}. Deschide fișierul în Word: diferențele apar ca modificări urmărite.`, "muted small"),
      saveButton(r.out_name, bytes));
  } catch (err) {
    $("result").replaceChildren(el("p", err.message, "err"));
  }
  endBusy();
}

// --- salvare ---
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

function saveButton(name, bytes, mime = DOCX_MIME, kind = "primary") {
  if (!NATIVE) {
    const link = el("a", `Descarcă ${name}`, kind === "primary" ? "download" : "download secondary");
    link.href = URL.createObjectURL(new Blob([bytes], { type: mime }));
    link.download = name;
    return link;
  }
  bytes = new Uint8Array(bytes);
  const b = button(`Salvează sau trimite ${name}`, kind, () => shareNative(name, bytes).catch((err) => {
    // închiderea foii fără alegere vine tot ca eroare: nu e nimic de arătat
    if (!/cancel/i.test(String(err?.message))) {
      console.error(err);
      b.after(el("p", "Nu am putut salva fișierul. Încearcă din nou.", "err"));
    }
  }));
  return b;
}

// --- foaia de titlu ---
async function buildTitleForm() {
  const { result: fields } = await request("title_fields");
  const saved = JSON.parse(localStorage.getItem("docxclean-title") || "{}");
  const box = $("title-fields");
  box.replaceChildren();
  for (const f of fields) {
    const wrap = el("div", undefined, "field");
    const label = el("label", f.label + (f.required ? " *" : ""));
    label.htmlFor = "tf-" + f.key;
    const input = el("input");
    input.type = "text";
    input.id = "tf-" + f.key;
    input.name = f.key;
    input.required = f.required;
    input.value = saved[f.key] ?? f.default;
    wrap.append(label, input);
    box.append(wrap);
  }
}

async function makeTitle(event) {
  event.preventDefault();
  const values = Object.fromEntries(new FormData($("title-form")).entries());
  localStorage.setItem("docxclean-title", JSON.stringify(values));
  startBusy();
  const result = $("result");
  result.replaceChildren(el("p", "Se adaugă foaia de titlu...", "muted"));
  try {
    const { result: r, bytes } = await request("title", { file: files[0], options: values });
    const note = r.replaced ? "Foaia de titlu veche a fost înlocuită." : "Foaia de titlu a fost adăugată la început.";
    addHistory("title", [files[0].name], note);
    result.replaceChildren(el("h3", r.out_name, "ok"), saveButton(r.out_name, bytes), el("p", note, "muted"));
    $("title-panel").hidden = true;
  } catch (err) {
    result.replaceChildren(el("p", err.message, "err"));
  }
  endBusy();
}

// --- Grupe: grupe, studenți și dosarul fiecărui student, în IndexedDB ---
// Lucrările stau pe telefon ca Blob, cu rezultatul ultimei verificări lângă ele.
const DB_NAME = "docxclean";
const DB_VERSION = 1;
let dbPromise = null;

function db() {
  dbPromise ??= new Promise((resolve, reject) => {
    const open = indexedDB.open(DB_NAME, DB_VERSION);
    open.onupgradeneeded = () => {
      const base = open.result;
      base.createObjectStore("groups", { keyPath: "id", autoIncrement: true });
      base.createObjectStore("students", { keyPath: "id", autoIncrement: true }).createIndex("group", "groupId");
      base.createObjectStore("docs", { keyPath: "id", autoIncrement: true }).createIndex("student", "studentId");
    };
    open.onsuccess = () => resolve(open.result);
    open.onerror = () => reject(open.error);
  });
  return dbPromise;
}

async function tx(store, mode, work) {
  const base = await db();
  return new Promise((resolve, reject) => {
    const t = base.transaction(store, mode);
    const req = work(t.objectStore(store));
    t.oncomplete = () => resolve(req?.result);
    t.onerror = () => reject(t.error);
    t.onabort = () => reject(t.error || new Error("Spațiul de pe telefon s-a umplut."));
  });
}

const dbAll = (store) => tx(store, "readonly", (s) => s.getAll());
const dbBy = (store, index, key) => tx(store, "readonly", (s) => s.index(index).getAll(key));
const dbPut = (store, value) => tx(store, "readwrite", (s) => s.put(value));
const dbDelete = (store, id) => tx(store, "readwrite", (s) => s.delete(id));

const byName = (a, b) => a.name.localeCompare(b.name, "ro");
const newestFirst = (a, b) => b.added - a.added;
const docFile = (doc, name = doc.name) => new File([doc.blob], name, { lastModified: doc.lastModified });

function navRow(text, note, iconName, onClick, extra) {
  const li = el("li");
  const b = button("", "", onClick);
  const body = el("span", undefined, "grow");
  body.append(el("span", text), el("span", note, "muted small block"));
  b.append(icon(iconName), body);
  if (extra) b.append(extra);
  b.append(icon("chevron_right"));
  li.append(b);
  return li;
}

async function renderGroups() {
  const all = (await dbAll("groups")).sort(byName);
  const groups = all.filter((g) => !g.archived);
  const archived = all.filter((g) => g.archived);
  const students = await dbAll("students");
  $("archived-groups").hidden = archived.length === 0;
  $("archived-title").textContent = `Grupe arhivate (${archived.length})`;
  $("archived-list").replaceChildren(...archived.map((g) => navRow(g.name,
    count(students.filter((s) => s.groupId === g.id).length, "student", "studenți"), "history", () => {
      view.group = g;
      view.theme = null;
      openPage("group");
    })));
  $("group-list").replaceChildren(...groups.map((g) => {
    const n = students.filter((s) => s.groupId === g.id).length;
    const note = count(n, "student", "studenți") + (g.lang === "ru" ? " · RU" : "");
    return navRow(g.name, note, "people_team", () => {
      view.group = g;
      view.theme = null;
      openPage("group");
    });
  }));
  $("groups-empty").hidden = groups.length > 0;
}

// cel mai mare risc din dosarul studentului, ca insignă în listă
function worstPill(docs) {
  const checked = docs.filter((d) => d.result);
  if (!checked.length) return null;
  const worst = checked.map((d) => d.result.verdict_code)
    .sort((a, b) => RISK_ORDER.indexOf(a) - RISK_ORDER.indexOf(b))[0];
  const [title, level] = verdictOf(worst);
  return el("span", title, "pill " + (level === "none" ? "ok" : level));
}

// temele sunt ale grupei (ca la PC, docxclean/workspace/groups.py); fiecare lucrare are tema ei, "" = fără temă
const themesOf = (group) => (Array.isArray(group?.themes) ? group.themes : []);
const docTheme = (doc) => doc.theme || "";
const inTheme = (docs, theme) => (theme === null ? docs : docs.filter((d) => docTheme(d) === theme));

function themeOptions(select, themes, withAll, value) {
  const options = [...(withAll ? [[ALL_THEMES, "Toate lucrările"]] : []), ["", "Fără temă"],
    ...themes.map((t) => [t, t])];
  select.replaceChildren(...options.map(([v, text]) => {
    const option = el("option", text);
    option.value = v;
    return option;
  }));
  select.value = value;
}

async function renderGroup() {
  if (!view.group) return;
  $("group-lang-edit").value = view.group.lang === "ru" ? "ru" : "ro";
  $("group-archive").textContent = view.group.archived ? "Readu grupa în lucru" : "Arhivează grupa";
  const themes = themesOf(view.group);
  if (view.theme && !themes.includes(view.theme)) view.theme = null;
  themeOptions($("group-theme"), themes, true, view.theme === null ? ALL_THEMES : view.theme);
  $("theme-remove").hidden = !view.theme;
  const students = (await dbBy("students", "group", view.group.id)).sort(byName);
  const rows = [];
  for (const s of students) {
    const all = await dbBy("docs", "student", s.id);
    const docs = inTheme(all, view.theme);
    const sub = view.theme === null ? count(all.length, "lucrare", "lucrări")
      : docs.length ? count(docs.length, "lucrare", "lucrări") : "nepredată";
    rows.push(navRow(s.name, sub, "person", () => {
      view.student = s;
      openPage("student");
    }, worstPill(docs)));
  }
  $("student-list").replaceChildren(...rows);
  $("students-empty").hidden = students.length > 0;
  $("group-result").replaceChildren();
}

let studentHasNew = false;

async function renderStudent() {
  if (!view.student) return;
  const group = (await dbAll("groups")).find((g) => g.id === view.student.groupId);
  const select = $("student-theme");
  const keep = select.value;
  themeOptions(select, themesOf(group), false, themesOf(group).includes(keep) ? keep : (view.theme || ""));
  const docs = (await dbBy("docs", "student", view.student.id)).sort(newestFirst);
  studentHasNew = docs.some((d) => !d.result);
  // stilul scrisului: lucrarea care nu seamănă cu celelalte ale aceluiași student
  let outliers = new Set();
  const metrics = Object.fromEntries(docs.filter((d) => d.result?.style && Object.keys(d.result.style).length)
    .map((d) => [String(d.id), d.result.style]));
  if (engineReady && Object.keys(metrics).length >= 3) {
    try {
      const { result } = await request("style_check", { options: { metrics } });
      outliers = new Set(result.outliers);
    } catch (err) {
      console.warn("stilul nu s-a putut compara:", err);
    }
  }
  $("doc-list").replaceChildren(...docs.map((d) => docRow(d, outliers.has(String(d.id)))));
  $("docs-empty").hidden = docs.length > 0;
  const checked = docs.filter((d) => d.result).length;
  $("student-note").textContent = !docs.length ? ""
    : checked < 3 ? "De la trei lucrări verificate se compară și stilul scrisului între ele."
    : outliers.size ? `${count(outliers.size, "lucrare e scrisă", "lucrări sunt scrise")} altfel decât restul: merită citite cu atenție.`
    : "Lucrările verificate au un stil asemănător.";
  refreshButtons();
}

function docRow(doc, outlier) {
  const li = el("li");
  const body = el("span", undefined, "name");
  const date = new Date(doc.added).toLocaleDateString("ro-MD", { day: "numeric", month: "short", year: "numeric" });
  body.append(el("span", doc.name));
  const note = el("span", undefined, "muted small block");
  note.append(date);
  if (doc.theme) note.append(`, tema „${doc.theme}”`);
  if (doc.result) note.append(`, ${count(doc.result.total, "loc marcat", "locuri marcate")}`);
  body.append(note);
  if (outlier) body.append(el("span", "Stil diferit de celelalte lucrări", "warn small block"));
  if (doc.result?.short) body.append(el("span", "Text scurt: semnele sunt mai puțin sigure", "muted small block"));
  for (const w of doc.result?.file_warnings || []) body.append(el("span", w, "warn small block"));
  const found = doc.result?.archive;
  if (found?.matches.length) {
    body.append(el("span", `În arhivă ${found.total}%, cel mai mult cu ${found.matches[0].name}`,
      (Math.max(found.total, found.fuzzy_total ?? 0) >= ARCHIVE_HIGH ? "err" : "muted") + " small block"));
  }
  const side = el("span", undefined, "state");
  if (doc.result) {
    const [title, level] = verdictOf(doc.result.verdict_code);
    side.append(button(title, "pill " + (level === "none" ? "ok" : level), () =>
      openCheckReport(doc.name, doc.result, null)));
  } else {
    side.textContent = "neverificată";
  }
  const remove = button("", "icon-btn", async () => {
    if (!confirm(`Ștergi „${doc.name}” din dosarul lui ${view.student.name}?`)) return;
    await dbDelete("docs", doc.id);
    renderStudent();
  });
  remove.setAttribute("aria-label", `Șterge ${doc.name}`);
  remove.append(icon("delete"));
  side.append(remove);
  li.append(body, side);
  return li;
}

async function addStudentDocs(chosen) {
  const usable = Array.from(chosen).filter((f) => hasExt(f.name, CHECK_EXTS));
  const theme = $("student-theme").value;
  const have = new Set((await dbBy("docs", "student", view.student.id)).map((d) => `${docTheme(d)}|${d.name}`));
  try {
    for (const f of usable) {
      if (have.has(`${theme}|${f.name}`)) continue;      // aceeași lucrare adăugată de două ori
      await dbPut("docs", { studentId: view.student.id, theme, name: f.name, size: f.size, lastModified: f.lastModified,
        added: Date.now(), blob: new Blob([await f.arrayBuffer()], { type: f.type }), result: null });
    }
  } catch (err) {
    $("student-note").textContent = err.message || "Lucrarea nu s-a putut salva pe telefon.";
    return;
  }
  $("student-file").value = "";
  renderStudent();
}

// limba lucrărilor vine de la grupa studentului (grupele rusofone)
async function studentLang(student) {
  const group = (await dbAll("groups")).find((g) => g.id === student.groupId);
  return group?.lang === "ru" ? "ru" : "ro";
}

// textul prea scurt: întreabă înainte, ca la PC (docxclean/ui/pages/documents.py, confirm_short)
async function confirmShort(files) {
  const limit = settings.min_words ?? 300;
  if (!limit) return true;
  const short = [];
  for (const file of files) {
    try {
      const { result } = await request("word_count", { file });
      if (result.words < limit) short.push(`${file.name}: ${result.words} cuvinte`);
    } catch (err) {
      console.warn("cuvintele nu s-au numărat:", err);   // verificarea va spune ce nu merge
    }
  }
  return !short.length || confirm(`Sub ${limit} de cuvinte:\n${short.slice(0, 8).join("\n")}\n\n`
    + "Pe un text atât de scurt semnele de stil și comparațiile sunt mai puțin sigure. Verific oricum?");
}

async function checkStudent() {
  const docs = (await dbBy("docs", "student", view.student.id)).filter((d) => !d.result);
  const lang = await studentLang(view.student);
  if (!await confirmShort(docs.map((d) => docFile(d)))) return;
  startBusy();
  let done = 0;
  for (const doc of docs) {
    $("student-note").textContent = `Verific ${doc.name} (${done + 1} din ${docs.length})...`;
    try {
      // arhiva fără dosarul studentului: versiunile lui de dinainte nu sunt copiere
      const found = await archiveFor(docFile(doc), doc.studentId);
      const web = await webFor(docFile(doc), lang);
      const { result: r } = await request("check", { file: docFile(doc),
        options: { ...checkOptions(), archive: found, lang, web, student: view.student.name } });
      doc.result = { verdict_code: r.verdict_code, verdict: r.verdict, total: r.total, html: r.html,
        style: r.style, out_name: r.out_name, archive: found, file_warnings: r.file_warnings, short: r.short };
      await dbPut("docs", doc);
      done += 1;
    } catch (err) {
      $("student-note").textContent = `${doc.name}: ${err.message}`;
    }
  }
  endBusy();
  if (done) addHistory("group", docs.map((d) => d.name), `${view.student.name}: ${count(done, "lucrare verificată", "lucrări verificate")}`);
  renderStudent();
}

// matricea grupei: cea mai nouă lucrare a fiecărui student, fiecare cu fiecare
async function compareWholeGroup() {
  const students = (await dbBy("students", "group", view.group.id)).sort(byName);
  const latest = [];
  for (const s of students) {
    const docs = inTheme(await dbBy("docs", "student", s.id), view.theme).sort(newestFirst);
    if (docs.length) latest.push({ student: s, doc: docs[0] });
  }
  const box = $("group-result");
  if (latest.length < 2) {
    box.replaceChildren(el("p", "Trebuie cel puțin doi studenți cu lucrări în dosar.", "warn"));
    return;
  }
  startBusy();
  box.replaceChildren(el("p", `Compar ${count(latest.length, "lucrare", "lucrări")}...`, "muted"));
  // fișierul primește numele studentului: perechile vin înapoi cu numele lui
  const names = latest.map((_x, i) => `${i + 1}`);
  try {
    const ext = (name) => name.slice(name.lastIndexOf("."));
    const { result: r } = await request("compare_group", {
      files: latest.map((x, i) => docFile(x.doc, names[i] + ext(x.doc.name))) });
    const share = new Map();
    const stem = (n) => n.slice(0, n.lastIndexOf("."));
    for (const p of r.pairs) {
      share.set(`${stem(p.a)}|${stem(p.b)}`, p.share);
      share.set(`${stem(p.b)}|${stem(p.a)}`, p.share);
    }
    const table = el("table", undefined, "matrix");
    const head = el("tr");
    head.append(el("th", ""));
    for (const n of names) head.append(el("th", n));
    table.append(head);
    for (const [i, x] of latest.entries()) {
      const row = el("tr");
      const th = el("th", `${names[i]}. ${x.student.name}`);
      th.scope = "row";
      row.append(th);
      for (const n of names) {
        if (n === names[i]) {
          row.append(el("td", "", "self"));
          continue;
        }
        const v = share.get(`${names[i]}|${n}`) ?? 0;
        row.append(el("td", v >= MIN_SHOWN ? `${Math.round(v)}%` : "", v >= HIGH_SHARE ? "high" : v >= MIN_SHOWN ? "mid" : ""));
      }
      table.append(row);
    }
    const verdict = groupVerdict(r);
    const wrap = el("div", undefined, "matrix-wrap");
    wrap.append(table);
    box.replaceChildren(el("p", verdict.text, verdict.high ? "err" : ""), wrap,
      el("p", GROUP_NOTE, "muted small"),
      button("Raportul complet", "secondary", () => showReport(`Grupa ${view.group.name}`, verdict,
        r.html, [saveButton(`Comparare_${view.group.name}.html`, new TextEncoder().encode(r.html), "text/html", "secondary")])));
    for (const e of r.errors) box.append(el("p", `${e.name}: ${e.error}`, "err"));
    addHistory("group", [view.group.name], verdict.text);
  } catch (err) {
    box.replaceChildren(el("p", err.message, "err"));
  }
  endBusy();
}

async function deleteStudent(student) {
  for (const d of await dbBy("docs", "student", student.id)) await dbDelete("docs", d.id);
  await dbDelete("students", student.id);
}

// --- arhiva: lucrarea față de toate lucrările din Grupe, ca la PC (docxclean/compare/archive.py)
const ARCHIVE_HIGH = 30;        // ca HIGH_SHARE din docxclean/compare/archive.py

async function archiveFor(file, skipStudentId) {
  const groups = new Map((await dbAll("groups")).map((g) => [g.id, g.name]));
  const students = new Map((await dbAll("students")).map((s) => [s.id, s]));
  const docs = (await dbAll("docs")).filter((d) => d.studentId !== skipStudentId);
  if (!docs.length) return null;
  const { result } = await request("compare_archive", { files: [file, ...docs.map((d) => docFile(d))] });
  const nameOf = (d) => {
    const s = students.get(d.studentId);
    return [groups.get(s?.groupId), s?.name, d.name].filter(Boolean).join("/");
  };
  return { total: result.total, fuzzy_total: result.fuzzy_total, checked: result.checked,
    matches: result.matches.map((m) => ({ name: nameOf(docs[m.index]), share: m.share, fuzzy: m.fuzzy })) };
}

function archiveLines(found) {
  if (!found.matches.length) return [`Nicio asemănare peste 5% cu cele ${count(found.checked, "lucrare", "lucrări")} din arhivă.`];
  return [`${found.total}% din lucrare apare în arhivă, ${found.fuzzy_total ?? found.total}% cu textul reformulat (${count(found.checked, "lucrare", "lucrări")}).`,
    ...found.matches.slice(0, 5).map((m) => `${m.share}% (reformulat ${m.fuzzy ?? m.share}%): ${m.name}`)];
}

async function searchArchive() {
  startBusy();
  const result = $("result");
  result.replaceChildren(el("p", "Caut în lucrările din Grupe...", "muted"));
  try {
    const found = await archiveFor(files[0], null);
    if (!found) {
      result.replaceChildren(el("p", "Arhiva e goală: adaugă lucrări studenților în Grupe.", "muted"));
    } else {
      const [head, ...rest] = archiveLines(found);
      result.replaceChildren(el("h3", head, Math.max(found.total, found.fuzzy_total ?? 0) >= ARCHIVE_HIGH ? "err" : "ok"), list(rest),
        el("p", "Se compară doar cu lucrările de pe acest telefon, nu cu internetul.", "muted small"));
      addHistory("compare", [files[0].name], head);
    }
  } catch (err) {
    result.replaceChildren(el("p", err.message, "err"));
  }
  endBusy();
}

// --- Reguli: ce marchează verificarea și expresiile proprii ---
function renderRules() {
  const box = $("kinds");
  box.replaceChildren();
  for (const [key, label] of Object.entries(KIND_LABELS)) {
    const row = el("label", undefined, "check");
    const input = el("input");
    input.type = "checkbox";
    input.checked = settings.kinds.includes(key);
    input.addEventListener("change", () => {
      const chosen = Object.keys(KIND_LABELS).filter((k) =>
        k === key ? input.checked : settings.kinds.includes(k));
      if (chosen.length === 0) {   // fără niciun tip verificarea nu are ce arăta
        input.checked = true;
        return;
      }
      settings.kinds = chosen;
      saveSettings();
    });
    row.append(input, label);
    box.append(row);
  }
  // ortografia face parte din „Greșeală de scriere”; pentru lucrări în rusă sau engleză se oprește
  const spell = el("label", undefined, "check");
  const spellInput = el("input");
  spellInput.type = "checkbox";
  spellInput.checked = settings.spelling !== false;
  spellInput.addEventListener("change", () => {
    settings.spelling = spellInput.checked;
    saveSettings();
  });
  spell.append(spellInput, "Ortografia (dicționarul românesc)");
  box.append(spell);
  // trimite câteva propoziții din lucrare la Wikipedia: de aceea e oprită până o pornește profesorul
  const web = el("label", undefined, "check");
  const webInput = el("input");
  webInput.type = "checkbox";
  webInput.checked = settings.web === true;
  webInput.addEventListener("change", () => {
    settings.web = webInput.checked;
    saveSettings();
  });
  web.append(webInput, "Caută bucăți din lucrare în Wikipedia (pleacă pe internet)");
  box.append(web);
  // sub atâtea cuvinte verificarea întreabă înainte; 0 oprește întrebarea
  const minField = el("div", undefined, "field");
  const minLabel = el("label", "Text prea scurt: sub câte cuvinte întreb înainte (0 = nu întreb)");
  const minInput = el("input");
  minInput.type = "number";
  minInput.id = "min-words";
  minInput.min = "0";
  minInput.max = "5000";
  minLabel.htmlFor = "min-words";
  minInput.value = String(settings.min_words ?? 300);
  minInput.addEventListener("change", () => {
    const n = Math.round(Number(minInput.value));
    settings.min_words = Number.isFinite(n) ? Math.min(Math.max(n, 0), 5000) : 300;
    minInput.value = String(settings.min_words);
    saveSettings();
  });
  minField.append(minLabel, minInput);
  box.append(minField);
  const select = $("phrase-kind");
  if (!select.options.length) {
    for (const [key, label] of Object.entries(KIND_LABELS)) select.append(new Option(label, key));
    select.value = "ai_style";
  }
  $("phrases").replaceChildren(...settings.phrases.map((p, i) => {
    const li = el("li");
    const body = el("span", undefined, "name");
    body.append(el("span", p.text), el("span", KIND_LABELS[p.kind] || p.kind, "muted small block"));
    const remove = button("", "icon-btn", () => {
      settings.phrases.splice(i, 1);
      saveSettings();
      renderRules();
    });
    remove.setAttribute("aria-label", `Scoate „${p.text}”`);
    remove.append(icon("dismiss"));
    li.append(body, remove);
    return li;
  }));
  const have = new Set(settings.phrases.map((p) => p.text.toLowerCase()));
  const rest = SUGGESTED.filter((s) => !have.has(s));
  $("suggested").replaceChildren(...(rest.length ? [el("span", "Sugestii:", "muted small")] : []),
    ...rest.map((s) => button(s, "", () => addPhrase(s, "ai_style"))));
}

// la fel ca clean_phrases din docxclean/workspace/settings.py: text nevid, fără dubluri
function addPhrase(text, kind) {
  const clean = text.split(/\s+/).filter(Boolean).join(" ");
  if (!clean || settings.phrases.some((p) => p.text.toLowerCase() === clean.toLowerCase())) return false;
  settings.phrases.push({ text: clean, kind: kind in KIND_LABELS ? kind : "ai_style" });
  saveSettings();
  renderRules();
  return true;
}

// --- ecranul Setări ---
const CUSTOM_FIELDS = ["size", "line_spacing", "indent_cm", "table_size",
  "margin_left", "margin_right", "margin_top", "margin_bottom"];

async function loadProfiles() {
  const { result } = await request("profiles");
  profiles = result;
  if (result.version) $("version").textContent = `DocxClean MD ${result.version}`;
  const select = $("profile");
  select.replaceChildren();
  for (const p of profiles.builtin) select.append(new Option(p.label, p.id));
  select.append(new Option("Profil propriu", CUSTOM));
  if (settings.profile !== CUSTOM && !profiles.builtin.some((p) => p.id === settings.profile)) {
    settings.profile = profiles.default;
  }
  for (const key of CUSTOM_FIELDS) {
    const [min, max] = profiles.limits[key];
    Object.assign($("cp-" + key), { min, max });
  }
  fillSettings();
  updateSummary();
}

function fillSettings() {
  $("style").value = settings.style;
  $("theme").value = settings.theme;
  $("accent").value = settings.accent;
  for (const key of ["ai", "deep", "rm", "toc"]) $("opt-" + key).checked = settings[key];
  $("header").value = settings.header;
  if (profiles) {
    $("profile").value = settings.profile;
    showProfile();
  }
}

function showProfile() {
  const custom = settings.profile === CUSTOM;
  $("custom-profile").hidden = !custom;
  const base = currentProfile() || profiles.builtin.find((p) => p.id === profiles.default);
  $("profile-desc").textContent = custom ? "Valorile tale. Se folosesc la curățare."
    : `${base.font} ${base.size} pt, interlinie ${base.line_spacing}, alineat ${base.indent_cm} cm.`;
  if (custom) {
    $("cp-font").value = base.font;
    for (const key of CUSTOM_FIELDS) $("cp-" + key).value = base[key];
  }
}

function readCustomProfile() {
  const base = currentProfile() || profiles.builtin.find((p) => p.id === profiles.default);
  const custom = { ...base, id: CUSTOM, name: "Propriu", font: $("cp-font").value.trim() || base.font };
  for (const key of CUSTOM_FIELDS) {
    const input = $("cp-" + key);
    // o valoare în afara limitelor nu se salvează: câmpul se înroșește
    if (input.value !== "" && input.checkValidity()) custom[key] = Number(input.value);
  }
  delete custom.label;
  return custom;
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
$("clear").addEventListener("click", () => {
  $("file").value = "";
  setFiles([]);
});
$("primary").addEventListener("click", () => (mode === "clean" ? cleanAll() : checkAll()));
$("scan").addEventListener("click", scanOne);
$("title-open").addEventListener("click", () => { $("title-panel").hidden = !$("title-panel").hidden; });
$("title-form").addEventListener("submit", makeTitle);
$("group").addEventListener("click", compareGroup);
$("versions").addEventListener("click", compareVersions);
$("archive").addEventListener("click", searchArchive);
$("summary-link").addEventListener("click", () => go(mode === "clean" ? "settings" : "rules"));

$("group-form").addEventListener("submit", async (e) => {
  e.preventDefault();
  const name = $("group-name").value.trim();
  if (!name) return;
  await dbPut("groups", { name, lang: $("group-lang").value, added: Date.now() });
  $("group-name").value = "";
  renderGroups();
});
// grupa arhivată iese din lucru, dar lucrările ei rămân în arhiva comparată (archiveFor)
$("group-archive").addEventListener("click", async () => {
  view.group.archived = !view.group.archived;
  await dbPut("groups", view.group);
  history.back();
});
$("group-lang-edit").addEventListener("change", async (e) => {
  view.group.lang = e.target.value;
  await dbPut("groups", view.group);
});
$("group-theme").addEventListener("change", (e) => {
  view.theme = e.target.value === ALL_THEMES ? null : e.target.value;
  renderGroup();
});
$("theme-form").addEventListener("submit", async (e) => {
  e.preventDefault();
  const name = $("theme-name").value.trim().replace(/\s+/g, " ");
  const themes = themesOf(view.group);
  if (!name || themes.some((t) => t.toLowerCase() === name.toLowerCase())) return;
  view.group.themes = [...themes, name];
  await dbPut("groups", view.group);
  view.theme = name;
  $("theme-name").value = "";
  renderGroup();
});
// tema cu lucrări rămâne: altfel lucrările ar rămâne la o temă pe care nu o mai arată nimeni
$("theme-remove").addEventListener("click", async () => {
  let used = false;
  for (const s of await dbBy("students", "group", view.group.id)) {
    if (inTheme(await dbBy("docs", "student", s.id), view.theme).length) used = true;
  }
  if (used) {
    alert(`Tema „${view.theme}” are lucrări: șterge-le întâi din dosarele studenților.`);
    return;
  }
  view.group.themes = themesOf(view.group).filter((t) => t !== view.theme);
  await dbPut("groups", view.group);
  view.theme = null;
  renderGroup();
});
$("student-form").addEventListener("submit", async (e) => {
  e.preventDefault();
  const name = $("student-name").value.trim();
  if (!name) return;
  await dbPut("students", { groupId: view.group.id, name, added: Date.now() });
  $("student-name").value = "";
  renderGroup();
});
$("student-file").addEventListener("change", (e) => addStudentDocs(e.target.files));
$("student-check").addEventListener("click", checkStudent);
$("group-compare").addEventListener("click", compareWholeGroup);
$("student-delete").addEventListener("click", async () => {
  if (!confirm(`Ștergi dosarul lui ${view.student.name}, cu toate lucrările din el?`)) return;
  await deleteStudent(view.student);
  history.back();
});
$("group-delete").addEventListener("click", async () => {
  if (!confirm(`Ștergi grupa ${view.group.name}, cu toți studenții și lucrările lor?`)) return;
  for (const s of await dbBy("students", "group", view.group.id)) await deleteStudent(s);
  await dbDelete("groups", view.group.id);
  history.back();
});

$("activity-clear").addEventListener("click", () => {
  if (!confirm("Golești istoricul? Documentele nu se șterg.")) return;
  localStorage.removeItem("docxclean-history");
  renderActivity();
});
// „Cuvintele mele”: curățarea finală o face Python (settings.clean_words)
$("own-words").value = (settings.words || []).join(" ");
$("own-words").addEventListener("change", (e) => {
  const seen = new Set();
  settings.words = e.target.value.split(/[\s,;]+/).map((w) => w.trim()).filter((w) => {
    const key = w.toLowerCase();
    if (!w || seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  saveSettings();
});
$("phrase-form").addEventListener("submit", (e) => {
  e.preventDefault();
  if (addPhrase($("phrase-text").value, $("phrase-kind").value)) $("phrase-text").value = "";
});

for (const key of ["style", "theme", "accent"]) {
  $(key).addEventListener("change", (e) => { settings[key] = e.target.value; saveSettings(); });
}
for (const key of ["ai", "deep", "rm", "toc"]) {
  $("opt-" + key).addEventListener("change", (e) => { settings[key] = e.target.checked; saveSettings(); });
}
$("header").addEventListener("input", (e) => { settings.header = e.target.value; saveSettings(); });
$("profile").addEventListener("change", (e) => {
  if (e.target.value === CUSTOM && !settings.custom) {
    // profilul propriu pornește de la cel ales până acum
    settings.custom = { ...currentProfile(), id: CUSTOM, name: "Propriu" };
    delete settings.custom.label;
  }
  settings.profile = e.target.value;
  showProfile();
  saveSettings();
});
for (const input of document.querySelectorAll("#custom-profile input")) {
  input.addEventListener("change", () => { settings.custom = readCustomProfile(); saveSettings(); });
}

paintIcons();
fillSettings();
updateSummary();
refreshButtons();
render("home");

// document primit din altă aplicație („Deschide cu” / „Trimite”), vezi
// mobile/android/.../IncomingFilePlugin.java
function base64ToBytes(data) {
  const binary = atob(data);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

if (NATIVE && window.Capacitor.Plugins.IncomingFile) {
  window.Capacitor.Plugins.IncomingFile.addListener("fileOpened", (event) => {
    if (event.error) {
      openTab("clean");
      $("result").replaceChildren(el("p", event.error, "err"));
      return;
    }
    openTab(mode);
    setFiles([new File([base64ToBytes(event.data)], event.name, { type: DOCX_MIME })]);
  });
}

if (NATIVE) {
  $("footer").textContent =
    "Documentul se procesează pe telefon și nu se trimite nicăieri. Exportul PDF există doar în versiunea pentru PC.";
} else if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("sw.js").catch((err) => console.warn("fără mod offline:", err));
}
