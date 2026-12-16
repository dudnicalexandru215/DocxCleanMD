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
  await micropip.install(new URL(`py/${site.wheel}`, self.location.href).href, { deps: false });
  micropip.destroy();

  // codul aplicației: aceleași module ca în versiunea de PC
  send("status", { text: "Se încarcă DocxClean MD" });
  pyodide.FS.mkdirTree("/app/docxclean");
  for (const name of site.modules) {
    const code = await (await fetch(`py/docxclean/${name}`)).text();
    pyodide.FS.writeFile(`/app/docxclean/${name}`, code);
  }
  pyodide.runPython(`
import sys
sys.path.insert(0, "/app")
from docxclean.web_api import clean, scan  # noqa: F401
`);
  send("ready", {});
}

const ready = init().catch((err) => {
  send("fatal", { text: String(err) });
  throw err;
});

self.onmessage = async (event) => {
  const msg = event.data;
  await ready;
  const inPath = `/tmp/in/${msg.name}`;
  pyodide.FS.mkdirTree("/tmp/in");
  pyodide.FS.writeFile(inPath, new Uint8Array(msg.bytes));
  try {
    if (msg.type === "clean") {
      const progress = (step, label) => send("progress", { id: msg.id, step, label });
      const clean = pyodide.globals.get("clean");
      const result = JSON.parse(clean(inPath, JSON.stringify(msg.options), progress));
      clean.destroy();
      if (result.error) {
        send("error", { id: msg.id, text: result.error });
        return;
      }
      const bytes = pyodide.FS.readFile(result.out_path);
      pyodide.FS.unlink(result.out_path);
      send("cleaned", { id: msg.id, name: result.out_name, bytes, result }, [bytes.buffer]);
    } else if (msg.type === "scan") {
      const scan = pyodide.globals.get("scan");
      const result = JSON.parse(scan(inPath));
      scan.destroy();
      if (result.error) {
        send("error", { id: msg.id, text: result.error });
        return;
      }
      send("scanned", { id: msg.id, result });
    }
  } catch (err) {
    // erorile așteptate vin ca result.error; aici ajung doar cele neprevăzute
    console.error(err);
    send("error", { id: msg.id, text: "Nu am putut procesa documentul. Încearcă din nou." });
  } finally {
    pyodide.FS.unlink(inPath);
  }
};
