"""Fereastra mini și folderul urmărit.

Fereastra mini e o zonă mică, deasupra altor programe: documentul tras în
stânga se curăță, cel din dreapta se verifică. Rezultatele intră în aceeași
coadă ca în fereastra mare (pagina Activitate).

Folderul urmărit: la câteva secunde se uită ce documente noi au apărut și
le curăță. Merge cât timp programul e pornit, și când e ascuns în tavă.
"""

import os
import tkinter as tk

import customtkinter as ctk
from tkinterdnd2 import DND_FILES

from ..core.config import log
from ..core.readers import SUPPORTED_EXTS
from . import theme
from .icons import icon
from .theme import C, label

WATCH_MS = 3000
SIZE = "340x210"


class MiniWindow:
    def __init__(self, app):
        self.app = app
        fonts = app.fonts
        self.win = ctk.CTkToplevel(app.root, fg_color=C["bg"])
        self.win.title("DocxClean MD")
        self.win.geometry(SIZE)
        self.win.resizable(False, False)
        self.win.attributes("-topmost", bool(app.settings.get("mini", "topmost")))
        self.win.protocol("WM_DELETE_WINDOW", self.hide)
        zones = ctk.CTkFrame(self.win, fg_color="transparent")
        zones.pack(fill="both", expand=True, padx=10, pady=(10, 4))
        zones.grid_columnconfigure((0, 1), weight=1, uniform="z")
        zones.grid_rowconfigure(0, weight=1)
        for col, (mode, text, name) in enumerate((("clean", "Curăță", "clean"),
                                                  ("check", "Verifică", "check"))):
            zone = ctk.CTkFrame(zones, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                                border_width=1, border_color=C["border_ctrl"])
            zone.grid(row=0, column=col, sticky="nsew", padx=(0, 4) if col == 0 else (4, 0))
            ctk.CTkLabel(zone, text="", image=icon(name, 24, "accent_text")).pack(pady=(22, 4))
            title = label(zone, fonts, text, kind="strong")
            title.configure(anchor="center")
            title.pack()
            hint = label(zone, fonts, "trage documentele aici", kind="small")
            hint.configure(anchor="center")
            hint.pack()
            for widget in (zone, *zone.winfo_children()):
                self._drop(widget, mode)
        bottom = ctk.CTkFrame(self.win, fg_color="transparent")
        bottom.pack(fill="x", padx=10, pady=(0, 8))
        self.status = label(bottom, fonts, "", kind="small")
        self.status.pack(side="left")
        theme.button(bottom, fonts, "Fereastra mare", self.to_main, kind="link",
                     height=24).pack(side="right")

    def _drop(self, widget, mode):
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", lambda e: self.on_drop(e, mode))
        except (tk.TclError, AttributeError):
            pass

    def on_drop(self, event, mode):
        paths = [p.strip("{}") for p in self.app.root.tk.splitlist(event.data)]
        files = [p for p in paths if os.path.isfile(p)]
        if not files:
            return
        self.app.add_paths(files)
        job = self.app.start_clean(files) if mode == "clean" else self.app.start_check(files)
        if job is not None:
            self.status.configure(text=f"{len(files)} în coadă: {job.title.split(':')[0]}")

    def alive(self):
        try:
            return bool(self.win.winfo_exists())
        except tk.TclError:
            return False

    def show(self):
        self.win.attributes("-topmost", bool(self.app.settings.get("mini", "topmost")))
        self.win.deiconify()
        self.win.lift()

    def hide(self):
        self.win.withdraw()

    def to_main(self):
        self.hide()
        self.app.restore()


class FolderWatch:
    """Curăță documentele noi dintr-un folder. O singură instanță pe fereastră."""

    def __init__(self, app, folder):
        self.app = app
        self.folder = folder
        self.seen = self._scan()
        self.pending = {}         # fișier nou -> mtime; se curăță când nu se mai schimbă
        self.after_id = app.root.after(WATCH_MS, self.tick)
        log.info("Urmăresc folderul %s", folder)

    @classmethod
    def apply(cls, app):
        """Pornește sau oprește urmărirea după setări."""
        current = getattr(app, "watch", None)
        if current is not None:
            current.stop()
            app.watch = None
        folder = app.settings.get("mini", "watch_folder")
        if app.settings.get("mini", "watch") and folder and os.path.isdir(folder):
            app.watch = cls(app, folder)

    def _is_source(self, name):
        suffix = self.app.settings.get("output", "suffix") or "_Curat"
        stem, ext = os.path.splitext(name)
        return (ext.lower() in SUPPORTED_EXTS and not name.startswith("~$")
                and not stem.endswith(suffix) and not stem.endswith("_Verificare"))

    def _scan(self):
        try:
            return {e.name: e.stat().st_mtime for e in os.scandir(self.folder)
                    if e.is_file() and self._is_source(e.name)}
        except OSError:
            return {}

    def tick(self):
        """Un fișier încă în copiere își schimbă ora: se ia abia când rămâne la fel
        două verificări la rând."""
        now = self._scan()
        ready = [n for n, t in self.pending.items() if now.get(n) == t]
        self.pending = {n: t for n, t in now.items()
                        if self.seen.get(n) != t and n not in ready}
        self.seen.update({n: now[n] for n in ready})
        new = [os.path.join(self.folder, n) for n in ready]
        if new:
            self.app.add_paths(new)
            self.app.start_clean(new)
        self.after_id = self.app.root.after(WATCH_MS, self.tick)

    def stop(self):
        try:
            self.app.root.after_cancel(self.after_id)
        except (tk.TclError, ValueError):
            pass
