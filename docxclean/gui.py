"""Punctul de intrare al interfeței grafice.

Interfața stă în pachetul ui/: theme.py (culori, fonturi, butoane),
main_window.py (fereastra principală), settings_window.py („Setări”),
dialogs.py (raportul AI, foaia de titlu). Aici rămân main() și numele
importate de main.py și de teste.
"""

import os
import sys
import tkinter as tk

from .batch import friendly_error
from .config import PROJECT_DIR, __version__, log, setup_logging
from .pipeline import expand_input_paths
from .summary import summarize_changes
from .ui.main_window import DndCTk, DocxCleanApp

__all__ = ["DndCTk", "DocxCleanApp", "friendly_error", "main", "summarize_changes"]


def _patch_plain_tk_windows_dpi():
    """CustomTkinter ScalingTracker.check_dpi_scaling(): la schimbarea DPI
    pune fereastra la alpha=0.15, apelează window.block_update_dimensions_
    event() și abia apoi revine la alpha=1. Ferestrele tk obișnuite
    (Toplevel-uri interne tkdnd, rădăcina TkinterDnD.Tk din teste) NU au
    metodele block/unblock (le au doar CTk/CTkToplevel), deci fereastra ar
    rămâne semi-transparentă. Metode no-op pe tk.Tk/tk.Toplevel repară asta."""
    for cls in (tk.Tk, tk.Toplevel):
        if not hasattr(cls, "block_update_dimensions_event"):
            cls.block_update_dimensions_event = lambda self: None
            cls.unblock_update_dimensions_event = lambda self: None


_patch_plain_tk_windows_dpi()


def _resource_path(name: str):
    """Găsește un fișier inclus în exe (--onefile) sau lângă script."""
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)
    path = os.path.join(base, name)
    return path if os.path.exists(path) else None


def main(argv=None):
    """argv: căi primite din linia de comandă sau din meniul Explorer
    „Curăță cu DocxClean MD” (instalatorul trimite fișierul ca argument)."""
    setup_logging()
    log.info("Pornire DocxClean MD %s", __version__)
    root = DndCTk()
    icon = _resource_path("icon.ico")
    if icon:
        try:
            root.iconbitmap(icon)
        except tk.TclError:
            log.warning("Iconul nu s-a încărcat: %s", icon, exc_info=True)
    app = DocxCleanApp(root)
    app.start_update_check()
    paths, _skipped = expand_input_paths(
        [p for p in (sys.argv[1:] if argv is None else argv) if os.path.exists(p)])
    if paths:
        app._set_files(paths)
    root.mainloop()
