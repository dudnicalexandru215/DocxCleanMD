"""Transformă iconițele Fluent UI System Icons (SVG, licență MIT, Microsoft)
din assets/icons/svg în PNG-uri de 40 px: negru pe transparent.

Tk 8.6 nu desenează SVG, iar Pillow nici el. SVG-urile le desenează Microsoft
Edge în mod headless (e pe orice Windows 10/11), apoi se taie pe bucăți.
Culoarea se pune la rulare (ui/icons.py), deci e un singur PNG pe iconiță.

Rulare (doar când se adaugă iconițe noi):  python tools/make_fluent_icons.py
"""

import glob
import os
import re
import subprocess
import sys
import tempfile

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "assets", "icons", "svg")
OUT = os.path.join(ROOT, "assets", "icons")
SIZE = 40          # 20 px la 200% scalare
PER_ROW = 10
EDGE = [r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"]


def main():
    edge = next((p for p in EDGE if os.path.isfile(p)), None)
    if not edge:
        sys.exit("Nu găsesc Microsoft Edge.")
    files = sorted(glob.glob(os.path.join(SRC, "*.svg")))
    cells = []
    for path in files:
        svg = open(path, encoding="utf-8").read()
        svg = re.sub(r'fill="#[0-9a-fA-F]{6}"', 'fill="#000000"', svg)
        svg = re.sub(r'width="20" height="20"', f'width="{SIZE}" height="{SIZE}"', svg, count=1)
        cells.append(f'<div>{svg}</div>')
    rows = -(-len(cells) // PER_ROW)
    page = ("<!doctype html><html><body style='margin:0;background:transparent'>"
            f"<div style='display:grid;grid-template-columns:repeat({PER_ROW},{SIZE}px);"
            f"grid-auto-rows:{SIZE}px'>" + "".join(cells) + "</div></body></html>")
    with tempfile.TemporaryDirectory() as tmp:
        html_path = os.path.join(tmp, "icons.html")
        png_path = os.path.join(tmp, "icons.png")
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(page)
        subprocess.run([edge, "--headless=new", "--disable-gpu", "--hide-scrollbars",
                        "--force-device-scale-factor=1", "--default-background-color=00000000",
                        f"--window-size={SIZE * PER_ROW},{SIZE * rows}",
                        f"--screenshot={png_path}", "file:///" + html_path.replace("\\", "/")],
                       check=True, capture_output=True, timeout=120)
        sheet = Image.open(png_path).convert("RGBA")
    for i, path in enumerate(files):
        x, y = (i % PER_ROW) * SIZE, (i // PER_ROW) * SIZE
        icon = sheet.crop((x, y, x + SIZE, y + SIZE))
        name = os.path.splitext(os.path.basename(path))[0]
        icon.save(os.path.join(OUT, name + ".png"))
    print(f"{len(files)} iconite in {OUT}")


if __name__ == "__main__":
    main()
