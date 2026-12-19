"""Iconițele interfeței: Fluent UI System Icons (Microsoft, licență MIT).

PNG-urile din assets/icons sunt negru pe transparent (tools/make_fluent_icons.py).
Culoarea se pune aici: se păstrează doar transparența și se umple cu culoarea
temei, câte o imagine pentru tema luminoasă și una pentru cea întunecată.
"""

import os
import sys

import customtkinter as ctk
from PIL import Image

from ..core.config import PROJECT_DIR, log
from . import theme

# numele din interfață -> fișierul Fluent
NAMES = {
    "home": "home", "clean": "broom", "check": "document_search",
    "compare": "column_double_compare", "title": "document_header", "history": "history",
    "settings": "settings", "add": "add", "folder": "folder", "folder_open": "folder_open",
    "doc": "document", "group": "people_team", "rules": "text_bullet_list",
    "filter": "filter", "play": "play", "pause": "pause", "x": "dismiss", "warn": "warning",
    "ok": "checkmark", "ok_circle": "checkmark_circle", "error": "error_circle",
    "pin": "pin", "bell": "alert", "eye": "eye", "search": "search", "paint": "paint_brush",
    "download": "arrow_download", "text": "document_text", "undo": "arrow_undo",
    "open": "open", "delete": "delete", "person": "person", "person_add": "person_add",
    "chevron": "chevron_right", "info": "info", "window": "window", "window_new": "window_new",
    "back": "arrow_left", "edit": "edit", "save": "save", "sort": "arrow_sort", "note": "note",
    "stop": "stop", "import": "arrow_import", "grammar": "text_grammar_error",
    "folder_add": "folder_add", "sync": "arrow_sync", "copy": "copy", "desktop": "desktop",
    "checkbox": "checkbox_checked",
}

_masks = {}
_cache = {}


def _icons_dir():
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)
    return os.path.join(base, "assets", "icons")


def _mask(name):
    if name not in _masks:
        path = os.path.join(_icons_dir(), NAMES.get(name, name) + ".png")
        try:
            _masks[name] = Image.open(path).convert("RGBA").getchannel("A")
        except OSError:
            log.warning("Iconița lipsește: %s", path)
            _masks[name] = Image.new("L", (40, 40), 0)
    return _masks[name]


def _tint(mask, color):
    img = Image.new("RGBA", mask.size, color)
    img.putalpha(mask)
    return img


def icon(name, size=16, color="text"):
    """CTkImage colorată. color: cheie din theme.C (pereche luminos/întunecat)
    sau o pereche explicită."""
    pair = theme.C[color] if isinstance(color, str) else color
    key = (name, size, tuple(pair))
    if key not in _cache:
        mask = _mask(name)
        _cache[key] = ctk.CTkImage(light_image=_tint(mask, pair[0]),
                                   dark_image=_tint(mask, pair[1]), size=(size, size))
    return _cache[key]


def clear_cache():
    """După schimbarea stilului culorile sunt altele."""
    _cache.clear()
