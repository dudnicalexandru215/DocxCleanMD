"""Punctul de intrare al interfeței grafice.

Interfața stă în pachetul ui/: theme.py (culori, fonturi, butoane),
main_window.py (fereastra și coada de lucru), pages/ (paginile), mini.py
și tray.py (fereastra mini, tava). Aici rămân main() și numele importate de
main.py și de teste.
"""

import os
import sys
import tkinter as tk

from .clean.batch import friendly_error
from .clean.pipeline import expand_input_paths
from .clean.summary import summarize_changes
from .core.config import PROJECT_DIR, __version__, log, setup_logging
from .single_instance import InstanceServer, send_to_running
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


ACTIONS = {"--clean": "clean", "--check": "check", "--title": "title"}


def parse_args(argv):
    """Opțiunile din meniul Explorer și din pornirea cu Windows:
    --clean/--check/--title <fișier>, --tray (pornire ascunsă), --mini."""
    action = next((ACTIONS[a] for a in argv if a in ACTIONS), None)
    flags = {a for a in argv if a.startswith("--")}
    paths = [a for a in argv if not a.startswith("--") and os.path.exists(a)]
    return action, "--tray" in flags, "--mini" in flags, paths


def apply_args(app, argv):
    """Fișierele și acțiunea primite la pornire sau de la a doua pornire."""
    action, _tray, _mini, raw_paths = parse_args(argv)
    paths, _skipped = expand_input_paths(raw_paths)
    if not paths:
        return
    app.add_paths(paths)
    if action in ("clean", "check"):
        app.show_page(action)
        (app.start_clean if action == "clean" else app.start_check)(paths)
    elif action == "title":
        app.current = paths[0]
        app.show_page("title")
    else:
        app.show_page("check" if app.settings.get("page") == "check" else "clean")


POLL_INSTANCE_MS = 300


def _poll_instance(app, server):
    for argv in server.poll():
        _action, tray, mini, _paths = parse_args(argv)
        if mini:
            app.open_mini()
        elif not tray:
            app.restore()
        apply_args(app, argv)
    app.root.after(POLL_INSTANCE_MS, lambda: _poll_instance(app, server))


def main(argv=None):
    """argv: căile și opțiunile primite din linia de comandă, din meniul
    Explorer sau din pornirea cu Windows."""
    setup_logging()
    argv = sys.argv[1:] if argv is None else list(argv)
    # programul e deja deschis (de exemplu lângă ceas): primește el fișierele
    if send_to_running(argv):
        log.info("Argumentele au fost trimise programului deschis")
        return
    log.info("Pornire DocxClean MD %s", __version__)
    _action, tray, mini, _paths = parse_args(argv)
    root = DndCTk()
    icon = _resource_path("icon.ico")
    if icon:
        try:
            root.iconbitmap(icon)
        except tk.TclError:
            log.warning("Iconul nu s-a încărcat: %s", icon, exc_info=True)
    app = DocxCleanApp(root)
    app.start_update_check()
    from .ui.mini import FolderWatch
    FolderWatch.apply(app)
    apply_args(app, argv)
    _poll_instance(app, InstanceServer())
    if tray:
        root.after(50, app.hide_to_tray)
    elif mini:
        root.after(50, lambda: (app.hide_to_tray(), app.open_mini()))
    root.mainloop()
