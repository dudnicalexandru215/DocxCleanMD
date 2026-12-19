"""„Înainte și după”: schimbările curățării pe paragrafe, fiecare cu
„Păstrează” / „Respinge”. „Aplică” pune la loc în documentul curățat ce a
fost respins; originalul nu se atinge niciodată."""

import os
import queue
import threading

import customtkinter as ctk

from ...clean.batch import friendly_error
from ...compare.review import apply_review, diff_documents
from ...core.config import log
from .. import theme
from ..theme import PAD_PAGE, C, label
from ..widgets import empty_state, icon_button
from .base import Page

KIND_TEXT = {"changed": "Schimbat", "removed": "Șters", "added": "Adăugat"}
MAX_SHOWN = 200
PREVIEW = 400        # caractere din paragraf arătate în card


class ReviewPage(Page):
    scroll = False

    def build(self):
        self.original = self.cleaned = None
        self.changes = []
        self.rejected = set()
        self._q = queue.Queue()
        self.frame.grid_columnconfigure(0, weight=1)
        self.frame.grid_rowconfigure(2, weight=1)
        head = ctk.CTkFrame(self.frame, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=PAD_PAGE, pady=(16, 4))
        icon_button(head, self.fonts, "Înapoi", lambda: self.app.show_page("clean"), "back",
                    kind="link").pack(side="left")
        label(head, self.fonts, "Înainte și după", kind="title").pack(side="left", padx=(8, 0))
        self.apply_btn = icon_button(head, self.fonts, "Aplică", self.apply, "ok",
                                     kind="primary")
        self.apply_btn.pack(side="right")
        icon_button(head, self.fonts, "Respinge tot", lambda: self.set_all(True), "x").pack(
            side="right", padx=(0, 6))
        icon_button(head, self.fonts, "Păstrează tot", lambda: self.set_all(False), "ok").pack(
            side="right", padx=(0, 6))
        self.info = label(self.frame, self.fonts, "", kind="small", wraplength=760)
        self.info.grid(row=1, column=0, sticky="ew", padx=PAD_PAGE, pady=(0, 8))
        self.list = ctk.CTkScrollableFrame(self.frame, fg_color="transparent", corner_radius=0)
        self.list.grid(row=2, column=0, sticky="nsew", padx=(PAD_PAGE - 8, PAD_PAGE),
                       pady=(0, PAD_PAGE))

    def show(self, original=None, cleaned=None, **_kw):
        if original and cleaned and (original, cleaned) != (self.original, self.cleaned):
            self.original, self.cleaned = original, cleaned
            self.changes, self.rejected = [], set()
            self.info.configure(text="Compar documentele...")
            self.clear(self.list)
            threading.Thread(target=self._diff, daemon=True).start()
            self.app.root.after(100, self._poll)
            return
        self.refresh()

    def _diff(self):
        try:
            self._q.put((True, diff_documents(self.original, self.cleaned)))
        except Exception as e:
            log.exception("Compararea înainte/după a eșuat")
            self._q.put((False, friendly_error(e)))

    def _poll(self):
        try:
            ok, value = self._q.get_nowait()
        except queue.Empty:
            self.app.root.after(100, self._poll)
            return
        if not ok:
            self.info.configure(text=value)
            return
        self.changes = value
        self.refresh()

    def refresh(self):
        self.clear(self.list)
        if not self.cleaned:
            empty_state(self.list, self.fonts, "Alege un document curățat",
                        "La Curățare, în panoul din dreapta, apasă „Înainte și după”.")
            self.apply_btn.configure(state="disabled")
            return
        n = len(self.changes)
        self.info.configure(text=f"{os.path.basename(self.original)} și "
                            f"{os.path.basename(self.cleaned)}: "
                            + ("textul e la fel, s-a schimbat doar formatarea." if not n else
                               f"{n} schimbări de text, {len(self.rejected)} respinse."))
        self.apply_btn.configure(state="normal" if self.rejected else "disabled")
        for change in self.changes[:MAX_SHOWN]:
            self._card(change)
        if n > MAX_SHOWN:
            label(self.list, self.fonts, f"și încă {n - MAX_SHOWN} schimbări", kind="small").pack(
                fill="x", padx=8, pady=6)

    def _card(self, change):
        rejected = change["id"] in self.rejected
        box = ctk.CTkFrame(self.list, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                           border_width=1, border_color=C["border_ctrl"] if rejected else C["border"])
        box.pack(fill="x", padx=8, pady=(0, 6))
        top = ctk.CTkFrame(box, fg_color="transparent")
        top.pack(fill="x", padx=14, pady=(10, 4))
        label(top, self.fonts, KIND_TEXT[change["kind"]] + (" · respins" if rejected else ""),
              kind="strong").pack(side="left")
        icon_button(top, self.fonts, "Păstrează" if rejected else "Respinge",
                    lambda c=change: self.toggle(c), "ok" if rejected else "undo",
                    height=28).pack(side="right")
        cols = ctk.CTkFrame(box, fg_color="transparent")
        cols.pack(fill="x", padx=14, pady=(0, 12))
        cols.grid_columnconfigure((0, 1), weight=1, uniform="c")
        for col, (title, text, color) in enumerate(
                (("Înainte", change["old"], C["danger"] if change["old"] else C["muted"]),
                 ("După", change["new"], C["success"] if change["new"] else C["muted"]))):
            cell = ctk.CTkFrame(cols, fg_color=C["surface_alt"], corner_radius=theme.RADIUS_CTRL)
            cell.grid(row=0, column=col, sticky="nsew", padx=(0, 6) if col == 0 else (6, 0))
            label(cell, self.fonts, title, kind="small").pack(fill="x", padx=10, pady=(6, 0))
            body = text if len(text) <= PREVIEW else text[:PREVIEW] + "..."
            ctk.CTkLabel(cell, text=body or "(nimic)", font=self.fonts.body,
                         text_color=C["text"] if text else color, anchor="w", justify="left",
                         wraplength=340).pack(fill="x", padx=10, pady=(0, 8))

    def toggle(self, change):
        self.rejected ^= {change["id"]}
        self.refresh()

    def set_all(self, reject):
        self.rejected = {c["id"] for c in self.changes} if reject else set()
        self.refresh()

    def apply(self):
        try:
            done = apply_review(self.cleaned, self.changes, self.rejected)
        except PermissionError:
            self.app.set_status("Documentul e deschis în Word. Închide-l și încearcă din nou.",
                                kind="error")
            return
        self.app.set_status(f"Am pus la loc {done} schimbări în {os.path.basename(self.cleaned)}.",
                            kind="success")
        original, cleaned = self.original, self.cleaned
        self.original = self.cleaned = None
        self.show(original=original, cleaned=cleaned)
