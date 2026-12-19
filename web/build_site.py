"""Construiește site-ul static pentru telefon în web/_site.

Rulare:  python web/build_site.py   (are nevoie de Pillow și pip, din requirements-dev.txt)
Apoi, pentru probă locală:  python -m http.server -d web/_site 8000
"""
import hashlib
import json
import os
import shutil
import subprocess
import sys
import time
import urllib.request

from PIL import Image

WEB = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(WEB)
SITE = os.path.join(WEB, "_site")
PYTHON_DOCX = "python-docx==1.2.0"
SPYLLS = "spylls==0.1.7"          # ortografia; aceeași versiune ca în requirements.txt
PYPDF = "pypdf==7.4.0"            # textul din .pdf; Python pur, merge în Pyodide
DICT_FILES = ["ro_RO.dic", "ro_RO.aff", "ru_RU.dic", "ru_RU.aff", "terms_tech.txt",
              "README_EN.txt", "COPYING.MPL", "README_ru_RU.txt", "LICENSE_cspell.txt"]
DICT_USED = DICT_FILES[:5]       # ce încarcă worker.js; restul sunt licențele
# Pyodide se găzduiește lângă pagină, nu de pe CDN: merge offline, de pe o
# singură origine, și versiunea nu se schimbă sub picioarele aplicației.
# La actualizare: schimbă versiunea aici și în worker.js / app.js.
PYODIDE_VERSION = "314.0.8"
PYODIDE_CDN = f"https://cdn.jsdelivr.net/pyodide/v{PYODIDE_VERSION}/full/"
PYODIDE_CORE = ["pyodide.mjs", "pyodide.asm.mjs", "pyodide.asm.wasm", "python_stdlib.zip",
                "pyodide-lock.json"]
PYODIDE_PACKAGES = ["lxml", "typing-extensions", "micropip"]
DOWNLOAD_CACHE = os.path.join(WEB, ".cache", f"pyodide-{PYODIDE_VERSION}")
FONTS = ["IBMPlexSans-Regular.ttf", "IBMPlexSans-SemiBold.ttf", "OFL.txt"]
STATIC = ["index.html", "style.css", "app.js", "worker.js", "manifest.webmanifest"]
# module care au nevoie de Tk sau de Windows: nu au sens în browser (căi față de docxclean/)
SKIP_MODULES = {"gui.py", "clean/pdf_export.py", "integration.py", "single_instance.py"}
SKIP_DIRS = {"ui", "__pycache__"}
ICONS = os.path.join(ROOT, "assets", "icons")


def _download(name: str, sha256: str = "") -> str:
    """Descarcă un fișier Pyodide în cache-ul local (o singură dată) și verifică
    sha256 când lockfile-ul îl dă."""
    os.makedirs(DOWNLOAD_CACHE, exist_ok=True)
    path = os.path.join(DOWNLOAD_CACHE, name)
    if not os.path.isfile(path):
        with urllib.request.urlopen(PYODIDE_CDN + name, timeout=120) as res, \
                open(path + ".part", "wb") as out:
            shutil.copyfileobj(res, out)
        os.replace(path + ".part", path)
    if sha256:
        with open(path, "rb") as f:
            if hashlib.sha256(f.read()).hexdigest() != sha256:
                os.remove(path)
                raise SystemExit(f"sha256 greșit pentru {name}; fișierul a fost șters")
    return path


def copy_pyodide(dest: str):
    os.makedirs(dest)
    for name in PYODIDE_CORE:
        shutil.copy(_download(name), dest)
    with open(os.path.join(dest, "pyodide-lock.json"), encoding="utf-8") as f:
        lock = json.load(f)["packages"]
    todo, done = list(PYODIDE_PACKAGES), set()
    while todo:
        pkg = todo.pop()
        if pkg in done:
            continue
        done.add(pkg)
        info = lock[pkg]
        shutil.copy(_download(info["file_name"], info.get("sha256", "")), dest)
        todo.extend(info.get("depends", []))


def python_modules(package: str) -> list:
    """Modulele pachetului cu subpachetele lor (core/config.py ...), fără interfața de PC."""
    found = []
    for folder, dirs, names in os.walk(package):
        dirs[:] = sorted(d for d in dirs if d not in SKIP_DIRS)
        rel = os.path.relpath(folder, package).replace(os.sep, "/")
        for name in names:
            path = name if rel == "." else f"{rel}/{name}"
            if name.endswith(".py") and path not in SKIP_MODULES:
                found.append(path)
    return sorted(found)


def main():
    shutil.rmtree(SITE, ignore_errors=True)
    os.makedirs(os.path.join(SITE, "py"))
    for name in STATIC:
        shutil.copy(os.path.join(WEB, name), SITE)
    copy_pyodide(os.path.join(SITE, "pyodide"))
    # același font ca la PC (cele două grosimi din style.css) și licența lui
    os.makedirs(os.path.join(SITE, "fonts"))
    for name in FONTS:
        shutil.copy(os.path.join(ROOT, "assets", "fonts", name), os.path.join(SITE, "fonts"))

    # iconițele Fluent ale paginii (aceleași ca la PC) și licența lor
    os.makedirs(os.path.join(SITE, "icons"))
    for name in os.listdir(os.path.join(ICONS, "svg")):
        shutil.copy(os.path.join(ICONS, "svg", name), os.path.join(SITE, "icons"))
    shutil.copy(os.path.join(ICONS, "LICENSE-fluentui-system-icons.txt"), os.path.join(SITE, "icons"))

    icon = Image.open(os.path.join(ROOT, "assets", "icon.png")).convert("RGBA")
    for size in (192, 512):
        icon.resize((size, size), Image.LANCZOS).save(os.path.join(SITE, f"icon-{size}.png"))

    modules = python_modules(os.path.join(ROOT, "docxclean"))
    for name in modules:
        target = os.path.join(SITE, "py", "docxclean", *name.split("/"))
        os.makedirs(os.path.dirname(target), exist_ok=True)
        shutil.copy(os.path.join(ROOT, "docxclean", *name.split("/")), target)

    subprocess.run([sys.executable, "-m", "pip", "download", "--no-deps", "--only-binary=:all:",
                    "-q", "-d", os.path.join(SITE, "py"), PYTHON_DOCX, SPYLLS, PYPDF], check=True)
    wheels = sorted(n for n in os.listdir(os.path.join(SITE, "py")) if n.endswith(".whl"))

    # dicționarul pentru ortografie; worker.js îl pune în /app/assets/dict
    os.makedirs(os.path.join(SITE, "py", "dict"))
    for name in DICT_FILES:
        shutil.copy(os.path.join(ROOT, "assets", "dict", name), os.path.join(SITE, "py", "dict"))

    with open(os.path.join(SITE, "py", "files.json"), "w", encoding="utf-8") as f:
        json.dump({"modules": modules, "wheels": wheels, "dict": DICT_USED}, f)
    # sw.js la urmă: are nevoie de lista completă a fișierelor; cache nou la
    # fiecare build, ca telefonul să ia versiunea nouă
    files = ["./"] + sorted(
        os.path.relpath(os.path.join(d, n), SITE).replace(os.sep, "/")
        for d, _dirs, names in os.walk(SITE) for n in names)
    build_id = os.environ.get("GITHUB_SHA", "")[:8] or time.strftime("%Y%m%d%H%M%S")
    with open(os.path.join(WEB, "sw.js"), encoding="utf-8") as f:
        sw = f.read().replace("__BUILD__", build_id).replace("__FILES__", json.dumps(files))
    with open(os.path.join(SITE, "sw.js"), "w", encoding="utf-8", newline="\n") as f:
        f.write(sw)
    print(f"site: {SITE} ({len(modules)} module, {', '.join(wheels)}, cache {build_id})")


if __name__ == "__main__":
    main()
