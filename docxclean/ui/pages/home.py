"""Pagina „Acasă”: cele patru acțiuni, documentele recente și ce rulează acum."""

import os

import customtkinter as ctk

from ...workspace import history
from .. import theme
from ..icons import icon
from ..theme import PAD_PAGE, C, label
from ..widgets import card, icon_button, page_title
from .base import Page

TILES = (("clean", "Curăță", "Scoate urmele AI și aplică standardul", "clean"),
         ("check", "Verifică", "Marchează urmele AI și greșelile", "check"),
         ("compare", "Compară", "Lucrările unei grupe sau două versiuni", "compare"),
         ("title", "Foaia de titlu", "Din datele salvate, cu previzualizare", "title"))
MAX_RECENT_SHOWN = 6


def short_dir(path, keep=2):
    """Ultimele foldere din cale: „...\\Grupe\\TI-2241” în loc de calea întreagă."""
    parts = os.path.normpath(os.path.dirname(path)).split(os.sep)
    return os.sep.join(parts) if len(parts) <= keep + 1 else "...\\" + os.sep.join(parts[-keep:])


class HomePage(Page):
    def build(self):
        page_title(self.frame, self.fonts, "Acasă",
                   "Trage un document oriunde în fereastră sau alege ce vrei să faci.")
        tiles = ctk.CTkFrame(self.frame, fg_color="transparent")
        tiles.pack(fill="x", padx=PAD_PAGE, pady=(4, 8))
        for col, (key, title, sub, name) in enumerate(TILES):
            tiles.grid_columnconfigure(col, weight=1, uniform="tile")
            self._tile(tiles, key, title, sub, name).grid(
                row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
        self.body = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.body.pack(fill="x")

    def _tile(self, parent, key, title, sub, name):
        """Țiglă cu acțiune: tot dreptunghiul e apăsabil, textul aliniat la stânga."""
        box = ctk.CTkFrame(parent, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                           border_width=1, border_color=C["border"], cursor="hand2")
        img = ctk.CTkLabel(box, text="", image=icon(name, 24, "accent_text"))
        img.pack(anchor="w", padx=16, pady=(16, 8))
        head = label(box, self.fonts, title, kind="strong")
        head.pack(fill="x", padx=16)
        text = label(box, self.fonts, sub, kind="small", wraplength=180)
        text.pack(fill="x", padx=16, pady=(2, 16))

        def go(_e=None):
            self.app.show_page(key)

        def hover(on):
            box.configure(fg_color=C["surface_alt"] if on else C["surface"])

        for widget in (box, img, head, text):
            widget.bind("<Button-1>", go)
            widget.bind("<Enter>", lambda e: hover(True))
            widget.bind("<Leave>", lambda e: hover(False))
        return box

    def refresh(self):
        self.clear(self.body)
        cols = ctk.CTkFrame(self.body, fg_color="transparent")
        cols.pack(fill="x")
        cols.grid_columnconfigure(0, weight=1)
        cols.grid_columnconfigure(1, weight=0, minsize=320)
        left = ctk.CTkFrame(cols, fg_color="transparent")
        left.grid(row=0, column=0, sticky="new")
        right = ctk.CTkFrame(cols, fg_color="transparent")
        right.grid(row=0, column=1, sticky="new")

        label(left, self.fonts, "Recente", kind="strong").pack(fill="x", padx=PAD_PAGE, pady=(16, 6))
        recent = [p for p in self.settings.get("recent") if os.path.isfile(p)][:MAX_RECENT_SHOWN]
        if not recent:
            label(left, self.fonts, "Documentele adăugate apar aici.", kind="small").pack(
                fill="x", padx=PAD_PAGE)
        for path in recent:
            row = card(left, self.fonts, os.path.basename(path), short_dir(path),
                       icon_name="doc")
            icon_button(row.right, self.fonts, "Curăță", lambda p=path: self._open(p, "clean"),
                        height=28).pack(side="left")
            icon_button(row.right, self.fonts, "Verifică", lambda p=path: self._open(p, "check"),
                        height=28).pack(side="left", padx=(6, 0))

        label(right, self.fonts, "Acum", kind="strong").pack(fill="x", padx=(0, PAD_PAGE),
                                                            pady=(16, 6))
        job = self.app.running
        if job:
            row = card(right, self.fonts, job.title, job.step_text, pack=False)
            row.pack(fill="x", padx=(0, PAD_PAGE), pady=(0, 4))
            icon_button(row.right, self.fonts, "Vezi", lambda: self.app.show_page("activity"),
                        height=28).pack()
        entries = history.load()[:3]
        if not job and not entries:
            label(right, self.fonts, "Nimic în lucru.", kind="small").pack(fill="x")
        for entry in entries:
            when = history.local_time(entry)
            sub = f"{history.day_label(when)}, {when:%H:%M} · {entry.get('summary', '')}"
            row = card(right, self.fonts, history.KINDS.get(entry["kind"], entry["kind"]), sub,
                       pack=False)
            row.pack(fill="x", padx=(0, PAD_PAGE), pady=(0, 4))
        if self.app.update_info:
            version, url = self.app.update_info
            row = card(right, self.fonts, f"Versiune nouă: {version}",
                       "Descarcă instalatorul de pe GitHub.", icon_name="download", pack=False)
            row.pack(fill="x", padx=(0, PAD_PAGE), pady=(8, 4))
            import webbrowser
            icon_button(row.right, self.fonts, "Deschide", lambda: webbrowser.open(url),
                        height=28).pack()
        groups = self.settings.get("groups_dir")
        if groups:
            row = card(right, self.fonts, "Grupele tale", groups, icon_name="group", pack=False)
            row.pack(fill="x", padx=(0, PAD_PAGE), pady=(8, 4))
            icon_button(row.right, self.fonts, "Deschide", lambda: self.app.show_page("groups"),
                        height=28).pack()

    def _open(self, path, mode):
        self.app.add_paths([path])
        self.app.current = os.path.normpath(path)
        self.app.show_page(mode)
