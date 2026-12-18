// Interfața versiunii pentru telefon. Python (Pyodide) rulează în worker.js; aici
// alegem fișierele, trimitem octeții și arătăm rezultatul. Aceleași moduri ca la
// PC: „Curățare” și „Verificare”, fiecare cu un singur buton principal.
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
// în aplicația Android (Capacitor) un link <a download> nu funcționează în
// WebView: salvarea trece prin foaia „Trimite”
const NATIVE = window.Capacitor?.isNativePlatform?.() === true;
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
// .pdf și .pptx se citesc doar la PC (pypdf și python-pptx nu sunt în Pyodide)
const EXTS = [".docx", ".txt", ".md", ".markdown"];
const CUSTOM = "custom";

const VERDICTS = {
  confirmed_programmatic: ["Risc ridicat", "high"],
  likely_programmatic: ["Risc ridicat", "high"],
  suspect_programmatic: ["Risc mediu", "mid"],
  weak_fingerprint: ["Risc scăzut", "low"],
  none: ["Nicio amprentă de generator", "none"],
  na: ["Fără amprentă: nu e .docx", "low"],
};
const KIND_LABELS = { ai: "Urmă AI", ai_style: "Stil tipic AI", copy: "Semn de copiere", typo: "Greșeală de scriere" };
// la fel ca HIGH_SHARE și MIN_SHOWN din docxclean/compare.py
const HIGH_SHARE = 30;
const MIN_SHOWN = 5;

// --- setări ---
const DEFAULTS = {
  theme: "light", ai: true, deep: true, rm: true, toc: true, header: "",
  profile: "ctf", custom: null, kinds: Object.keys(KIND_LABELS),
};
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
  const dark = settings.theme === "dark" || (settings.theme === "system" && darkQuery.matches);
  document.documentElement.dataset.theme = dark ? "dark" : "light";
  document.querySelector('meta[name="theme-color"]').content = dark ? "#161917" : "#f4f5f2";
}
darkQuery.addEventListener("change", applyTheme);
applyTheme();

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

// --- ecrane: principal, raport, setări. Butonul „înapoi” al telefonului le închide
function showScreen(name) {
  $("home").hidden = name !== "home";
  $("report-view").hidden = name !== "report";
  $("settings-view").hidden = name !== "settings";
  window.scrollTo(0, 0);
}

function openScreen(name) {
  history.pushState({ screen: name }, "");
  showScreen(name);
}

window.addEventListener("popstate", (e) => showScreen(e.state?.screen || "home"));
for (const back of document.querySelectorAll("[data-back]")) {
  back.addEventListener("click", () => history.back());
}

function showReport(title, verdict, html, actions) {
  $("report-title").textContent = title;
  $("report-verdict").textContent = verdict.text;
  $("report-verdict").className = "report-verdict " + (verdict.kind || "");
  // raportul are doar HTML și CSS; sandbox fără scripturi, ca un document străin
  $("report-frame").srcdoc = html;
  $("report-actions").replaceChildren(...actions);
  openScreen("report");
}

// --- mod și listă de fișiere ---
function setMode(next) {
  mode = next;
  for (const b of document.querySelectorAll(".modes button")) {
    b.setAttribute("aria-checked", String(b.dataset.mode === mode));
  }
  $("secondary-clean").hidden = mode !== "clean";
  $("secondary-check").hidden = mode !== "check";
  $("title-panel").hidden = true;
  $("result").replaceChildren();
  updateSummary();
  refreshButtons();
}

function setFiles(chosen) {
  const all = Array.from(chosen);
  files = all.filter((f) => EXTS.some((ext) => f.name.toLowerCase().endsWith(ext)));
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
  if (skipped) {
    $("result").append(el("p",
      `${count(skipped, "fișier ignorat", "fișiere ignorate")}: pe telefon se deschid ${EXTS.slice(0, 3).join(", ")}.`, "warn"));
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
  $("clear").disabled = busy;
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
    $("summary").textContent = kinds.length === 4 ? "Se marchează toate tipurile"
      : "Se marchează: " + kinds.map((k) => KIND_LABELS[k].toLowerCase()).join(", ");
  }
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
  result.replaceChildren(el("h3", r.out_name, "ok"), saveButton(r.out_name, msg.bytes));
  if (r.changes.length) result.append(el("p", "Ce s-a schimbat:"), list(r.changes));
  else result.append(el("p", "Documentul era deja curat.", "muted"));
  if (r.issues.length) {
    result.append(el("p", `De verificat manual (${r.issues.length}):`, "warn"), list(r.issues, "warn"));
  }
}

// mai multe fișiere: întâi erorile, apoi cele cu cele mai multe lucruri de
// verificat, ca la PC (_batch_clean_lines din docxclean/ui/main_window.py)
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
  endBusy();
}

// --- Verificare ---
async function checkAll() {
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
      const msg = await request("check", { file, options: { kinds: settings.kinds } });
      rowState(i, count(msg.result.total, "loc", "locuri"), msg.result.total ? "" : "ok");
      reports.push({ file, msg });
    } catch (err) {
      rowState(i, "eroare", "err");
      reports.push({ file, error: err.message });
    }
  }
  endBusy();
  if (files.length === 1) {
    if (reports[0].error) result.replaceChildren(el("p", reports[0].error, "err"));
    else openCheckReport(reports[0]);
    return;
  }
  showCheckBatch(reports);
}

function openCheckReport({ file, msg }) {
  const r = msg.result;
  const reportName = r.out_name.replace(/\.docx$/i, ".html");
  const level = (VERDICTS[r.verdict_code] || VERDICTS.none)[1];
  showReport(file.name, { text: r.verdict, kind: level }, r.html, [
    saveButton(r.out_name, msg.bytes),
    saveButton(reportName, new TextEncoder().encode(r.html), "text/html", "secondary"),
    el("p", "Copia .docx are aceleași locuri evidențiate, cu comentarii pe margine.", "muted small"),
  ]);
}

// mai multe lucrări: un tabel, cele mai riscante primele (ca rezumatul de la PC)
const RISK_ORDER = ["confirmed_programmatic", "likely_programmatic", "suspect_programmatic", "weak_fingerprint", "na", "none"];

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
    const open = el("button", rep.file.name, "link");
    open.type = "button";
    open.addEventListener("click", () => openCheckReport(rep));
    const name = el("td");
    name.append(open);
    const [title, level] = VERDICTS[r.verdict_code] || VERDICTS.none;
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

async function compareGroup() {
  startBusy();
  $("result").replaceChildren(el("p", `Compar ${count(files.length, "lucrare", "lucrări")} între ele...`, "muted"));
  try {
    const { result: r } = await request("compare_group", { files });
    const shown = r.pairs.filter((p) => p.share >= MIN_SHOWN);
    const high = shown.filter((p) => p.share >= HIGH_SHARE).length;
    const text = shown.length === 0
      ? "Nicio pereche cu text comun peste " + MIN_SHOWN + "%"
      : `${count(shown.length, "pereche are", "perechi au")} text comun` + (high ? `, ${high} peste ${HIGH_SHARE}%` : "");
    $("result").replaceChildren();
    for (const e of r.errors) $("result").append(el("p", `${e.name}: ${e.error}`, "err"));
    showReport("Comparare între lucrări", { text, kind: high ? "err" : "" }, r.html, [
      saveButton("Comparare_grup.html", new TextEncoder().encode(r.html), "text/html", "secondary"),
      el("p", "Procentul arată ce parte din lucrarea mai scurtă se regăsește în cealaltă. Textul comun tuturor (cerințe, citate) nu se numără.", "muted small"),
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
  const button = el("button", `Salvează sau trimite ${name}`, kind);
  button.type = "button";
  bytes = new Uint8Array(bytes);
  button.addEventListener("click", () => shareNative(name, bytes).catch((err) => {
    // închiderea foii fără alegere vine tot ca eroare: nu e nimic de arătat
    if (!/cancel/i.test(String(err?.message))) {
      console.error(err);
      button.after(el("p", "Nu am putut salva fișierul. Încearcă din nou.", "err"));
    }
  }));
  return button;
}

// --- foaia de titlu ---
async function buildTitleForm() {
  const { result: fields } = await request("title_fields");
  const saved = JSON.parse(localStorage.getItem("docxclean-title") || "{}");
  const box = $("title-fields");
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
    result.replaceChildren(el("h3", r.out_name, "ok"), saveButton(r.out_name, bytes), el("p", note, "muted"));
    $("title-panel").hidden = true;
  } catch (err) {
    result.replaceChildren(el("p", err.message, "err"));
  }
  endBusy();
}

// --- ecranul Setări ---
const CUSTOM_FIELDS = ["size", "line_spacing", "indent_cm", "table_size",
  "margin_left", "margin_right", "margin_top", "margin_bottom"];

async function loadProfiles() {
  const { result } = await request("profiles");
  profiles = result;
  const select = $("profile");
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
  $("theme").value = settings.theme;
  for (const key of ["ai", "deep", "rm", "toc"]) $("opt-" + key).checked = settings[key];
  $("header").value = settings.header;
  if (profiles) {
    $("profile").value = settings.profile;
    showProfile();
  }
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
for (const b of document.querySelectorAll(".modes button")) {
  b.addEventListener("click", () => setMode(b.dataset.mode));
}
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
$("open-settings").addEventListener("click", () => openScreen("settings"));
$("summary-link").addEventListener("click", () => openScreen("settings"));

$("theme").addEventListener("change", (e) => { settings.theme = e.target.value; saveSettings(); });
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

fillSettings();
updateSummary();
refreshButtons();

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
      $("result").replaceChildren(el("p", event.error, "err"));
      return;
    }
    showScreen("home");
    setFiles([new File([base64ToBytes(event.data)], event.name, { type: DOCX_MIME })]);
  });
}

if (NATIVE) {
  $("footer").textContent =
    "Documentul se procesează pe telefon și nu se trimite nicăieri. Exportul PDF există doar în versiunea pentru PC.";
} else if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("sw.js").catch((err) => console.warn("fără mod offline:", err));
}
