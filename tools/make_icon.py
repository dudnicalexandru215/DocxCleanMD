#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genereaza din assets/icon.png :
  - assets/icon.ico       (multi-rezolutie, pentru exe + installer + fereastra aplicatiei)
  - assets/img_small.png  (55x58, imaginea mica din coltul wizard-ului Inno Setup)

Rulat automat de build.bat. Nu da eroare daca assets/icon.png lipseste.
"""

import os
import sys

try:
    from PIL import Image
except ImportError:
    print("[EROARE] Pillow nu este instalat. Ruleaza: pip install Pillow")
    sys.exit(1)

SIZES = [(16, 16), (24, 24), (32, 32), (48, 48),
         (64, 64), (128, 128), (256, 256)]


ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "assets")


def main():
    # tolerant la duble extensii: icon.png, icon.png.png, icon.jpg etc.
    src = None
    if os.path.isdir(ASSETS):
        for name in sorted(os.listdir(ASSETS)):
            low = name.lower()
            if low.startswith("icon") and (".png" in low or ".jpg" in low
                                            or ".jpeg" in low or ".webp" in low):
                src = name
                break
    if src is None:
        print("[SKIP] assets/icon.png nu exista — se continua fara icon custom.")
        return 0
    if src != "icon.png":
        print(f"[INFO] Am gasit imaginea ca 'assets/{src}' — o folosesc pe aceasta.")

    img = Image.open(os.path.join(ASSETS, src)).convert("RGBA")

    # .ico cu toate rezolutiile necesare Windows (bara de sarcini, desktop, ALT+TAB)
    img.save(os.path.join(ASSETS, "icon.ico"), format="ICO", sizes=SIZES)
    print("[OK] assets/icon.ico generat (16/24/32/48/64/128/256 px).")

    # imagine mica pentru wizard-ul installer-ului (55x58, standard Inno Setup)
    small = img.resize((55, 58), Image.LANCZOS)
    small.save(os.path.join(ASSETS, "img_small.png"))
    print("[OK] assets/img_small.png generat (wizard Inno Setup).")

    return 0


if __name__ == "__main__":
    sys.exit(main())
