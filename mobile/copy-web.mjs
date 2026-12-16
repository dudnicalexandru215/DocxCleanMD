// Copiază site-ul construit (web/_site) în mobile/www, de unde îl ia Capacitor.
// Service worker-ul nu e nevoie în aplicație: fișierele sunt deja pe telefon.
import { cpSync, rmSync } from "node:fs";

rmSync("www", { recursive: true, force: true });
cpSync("../web/_site", "www", { recursive: true, filter: (src) => !src.endsWith("sw.js") });
console.log("www gata");
