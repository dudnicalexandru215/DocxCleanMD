# -*- mode: python ; coding: utf-8 -*-
# Build:  pyinstaller --noconfirm DocxCleanMD.spec   (build.bat face asta)
import os

from PyInstaller.utils.hooks import collect_all

ICON = os.path.join("assets", "icon.ico")
datas = [(ICON, ".")] if os.path.isfile(ICON) else []
# IBM Plex Sans (licență OFL): se încarcă la pornire doar pentru program (ui/theme.py)
FONTS = os.path.join("assets", "fonts")
datas += [(os.path.join(FONTS, name), FONTS) for name in os.listdir(FONTS)]
# iconițele Fluent (PNG) și licența lor; SVG-urile sursă nu intră în exe
ICONS = os.path.join("assets", "icons")
datas += [(os.path.join(ICONS, name), ICONS) for name in os.listdir(ICONS)
          if name.endswith((".png", ".txt"))]
# dicționarul românesc Rospell pentru ortografie (docxclean/check/spelling.py) și licența lui
DICT = os.path.join("assets", "dict")
datas += [(os.path.join(DICT, name), DICT) for name in os.listdir(DICT)]
binaries = []
hiddenimports = []
for package in ("customtkinter", "tkinterdnd2"):
    pkg_datas, pkg_binaries, pkg_hidden = collect_all(package)
    datas += pkg_datas
    binaries += pkg_binaries
    hiddenimports += pkg_hidden

a = Analysis(
    ["main.py"],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["pytest", "ruff"],
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="DocxCleanMD",
    debug=False,
    strip=False,
    # fără UPX: exe-urile comprimate cu UPX sunt des marcate fals de antivirus
    upx=False,
    runtime_tmpdir=None,
    console=False,
    icon=[ICON] if os.path.isfile(ICON) else None,
)
