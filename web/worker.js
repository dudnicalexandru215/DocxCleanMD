// Python (Pyodide) rulează aici, într-un Web Worker: pagina nu îngheață cât
// se procesează documentul, iar fișierul nu pleacă de pe telefon.
"use strict";

// Pyodide 314.0.8, copiat lângă pagină de build_site.py (nu de pe CDN).
// Pyodide nou merge doar în worker de tip modul (new Worker(..., {type: "module"})).
import { loadPyodide } from "./pyodide/pyodide.mjs";

const PYODIDE_URL = new URL("pyodide/", self.location.href).href;


let pyodide = null;

function send(type, data, transfer = []) {
  self.postMessage({ type, ...data }, transfer);
}

async function init() {
  send("status", { text: "Se încarcă Python (prima dată durează mai mult)" });
  pyodide = await loadPyodide({ indexURL: PYODIDE_URL });
  await pyodide.loadPackage(["lxml", "typing-extensions", "micropip"]);
  // python-docx nu e în distribuția Pyodide; roata e pusă lângă pagină de
  // build_site.py, ca să meargă și offline (din cache), fără PyPI
  const site = await (await fetch("py/files.json")).json();
  send("status", { text: "Se încarcă python-docx" });
  const micropip = pyodide.pyimport("micropip");
  for (const wheel of site.wheels) {
    await micropip.install(new URL(`py/${wheel}`, self.location.href).href, { deps: false });
  }
  micropip.destroy();
  // dicționarul românesc (docxclean/check/spelling.py îl caută în <proiect>/assets/dict)
  pyodide.FS.mkdirTree("/app/assets/dict");
  for (const name of site.dict) {
    const bytes = new Uint8Array(await (await fetch(`py/dict/${name}`)).arrayBuffer());
    pyodide.FS.writeFile(`/app/assets/dict/${name}`, bytes);
  }

  // codul aplicației: aceleași module ca în versiunea de PC
  send("status", { text: "Se încarcă DocxClean MD" });
  // modulele vin cu subpachetele lor: core/config.py, check/finder.py ...
  for (const name of site.modules) {
    const code = await (await fetch(`py/docxclean/${name}`)).text();
    const path = `/app/docxclean/${name}`;
    pyodide.FS.mkdirTree(path.slice(0, path.lastIndexOf("/")));
    pyodide.FS.writeFile(path, code);
  }
  pyodide.runPython(`
import sys
sys.path.insert(0, "/app")
from docxclean import web_api  # noqa: F401
`);
  send("ready", {});
}

const ready = init().catch((err) => {
  send("fatal", { text: String(err) });
  throw err;
});

// funcțiile din docxclean/web_api.py pe care le poate cere pagina
const API = new Set(["clean", "scan", "check", "title", "title_fields", "profiles",
  "compare_group", "compare_versions", "review", "review_apply", "style_check", "compare_archive",
  "web_samples", "word_count"]);

function runPython(name, args) {
  const fn = pyodide.globals.get("web_api")[name];
  try {
    return JSON.parse(fn(...args));
  } finally {
    fn.destroy();
  }
}

// review_apply scrie peste documentul primit: el e și ieșirea, deja citită și ștearsă
function removeFile(path) {
  if (pyodide.FS.analyzePath(path).exists) pyodide.FS.unlink(path);
}

// un fișier creat de Python -> octeți pentru pagină (și șters din memoria worker-ului)
function takeFile(path) {
  const bytes = pyodide.FS.readFile(path);
  pyodide.FS.unlink(path);
  return bytes;
}

self.onmessage = async (event) => {
  const msg = event.data;
  await ready;
  if (!API.has(msg.type)) return;
  let inPath = null;
  const many = [];
  if (msg.bytes) {
    inPath = `/tmp/in/${msg.name}`;
    pyodide.FS.mkdirTree("/tmp/in");
    pyodide.FS.writeFile(inPath, new Uint8Array(msg.bytes));
  }
  // comparările primesc mai multe fișiere; fiecare în dosarul lui, ca două
  // lucrări cu același nume să nu se suprascrie
  for (const [i, f] of (msg.files || []).entries()) {
    const dir = `/tmp/in/${msg.id}-${i}`;
    pyodide.FS.mkdirTree(dir);
    pyodide.FS.writeFile(`${dir}/${f.name}`, new Uint8Array(f.bytes));
    many.push(`${dir}/${f.name}`);
  }
  try {
    const args = [];
    if (inPath) args.push(inPath);
    if (many.length) args.push(JSON.stringify(many));
    if (msg.options !== undefined) args.push(JSON.stringify(msg.options));
    if (msg.type === "clean") {
      args.push((step, label) => send("progress", { id: msg.id, step, label }));
    }
    const result = runPython(msg.type, args);
    if (result.error) {
      send("error", { id: msg.id, text: result.error });
      return;
    }
    const transfer = [];
    let bytes;
    if (result.out_path) {
      bytes = takeFile(result.out_path);
      transfer.push(bytes.buffer);
    }
    send("done", { id: msg.id, result, bytes }, transfer);
  } catch (err) {
    // erorile așteptate vin ca result.error; aici ajung doar cele neprevăzute
    console.error(err);
    send("error", { id: msg.id, text: "Nu am putut procesa documentul. Încearcă din nou." });
  } finally {
    if (inPath) removeFile(inPath);
    for (const path of many) {
      removeFile(path);
      pyodide.FS.rmdir(path.slice(0, path.lastIndexOf("/")));
    }
  }
};
