"""Pagina „Activitate”: coada de lucru (cu pauză și anulare) și istoricul."""

import os

import customtkinter as ctk

from ...workspace import history
from ..theme import PAD_PAGE, C
from ..widgets import card, empty_state, icon_button, page_title, section
from .base import Page

STATE_TEXT = {"waiting": "În așteptare", "running": "Rulează", "paused": "Pe pauză"}


class ActivityPage(Page):
    def build(self):
        head = page_title(self.frame, self.fonts, "Activitate")
        icon_button(head, self.fonts, "Golește istoricul", self.clear_history, "delete").pack(
            side="right")
        self.queue_box = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.queue_box.pack(fill="x")
        self.history_box = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.history_box.pack(fill="x", pady=(0, PAD_PAGE))
        self.bars = {}

    def refresh(self):
        self.clear(self.queue_box)
        self.bars = {}
        if self.app.jobs:
            section(self.queue_box, self.fonts, "În lucru")
        for job in self.app.jobs:
            row = card(self.queue_box, self.fonts, job.title,
                       f"{STATE_TEXT[job.state]} · {job.step_text}")
            if job.state != "waiting":
                bar = ctk.CTkProgressBar(row, height=4, corner_radius=2,
                                         fg_color=C["surface_alt"], progress_color=C["accent"])
                bar.set(job.progress)
                bar.place(relx=0, rely=1.0, relwidth=1.0, anchor="sw", y=-1)
                self.bars[id(job)] = (bar, row.sub)
                icon_button(row.right, self.fonts,
                            "Continuă" if job.state == "paused" else "Pauză",
                            lambda j=job: self.app.pause_job(j),
                            "play" if job.state == "paused" else "pause",
                            height=28).pack(side="left", padx=(0, 6))
            icon_button(row.right, self.fonts, "Anulează", lambda j=job: self.app.cancel_job(j),
                        "stop", height=28).pack(side="left")
        self.clear(self.history_box)
        entries = history.load()
        if not entries and not self.app.jobs:
            empty_state(self.history_box, self.fonts, "Nimic încă",
                        "Aici apar curățările, verificările și comparările, cu fișierele "
                        "rezultate.")
            return
        day = None
        for entry in entries:
            when = history.local_time(entry)
            label_ = history.day_label(when)
            if label_ != day:
                day = label_
                section(self.history_box, self.fonts, day)
            files = entry.get("files", [])
            name = os.path.basename(files[0]) if len(files) == 1 else f"{len(files)} documente"
            row = card(self.history_box, self.fonts,
                       f"{history.KINDS.get(entry['kind'], entry['kind'])}: {name}",
                       f"{when:%H:%M} · {entry.get('summary', '')}")
            outputs = [p for p in entry.get("outputs", []) if os.path.exists(p)]
            if outputs:
                icon_button(row.right, self.fonts, "Deschide",
                            lambda p=outputs[-1]: self.app.open_path(p), height=28).pack(
                    side="left", padx=(0, 6))
                icon_button(row.right, self.fonts, "Folderul",
                            lambda p=outputs[-1]: self.app.show_in_folder(p), "folder",
                            height=28).pack(side="left", padx=(0, 6))
            sources = [p for p in files if os.path.isfile(p)]
            if sources:
                icon_button(row.right, self.fonts, "Din nou",
                            lambda e=entry, s=sources: self.again(e, s), "sync",
                            height=28).pack(side="left")

    def on_progress(self, job):
        pair = self.bars.get(id(job))
        if pair and job.state in ("running", "paused"):
            bar, sub = pair
            bar.set(job.progress)
            sub.configure(text=f"{STATE_TEXT[job.state]} · {job.step_text}")
        elif job.state in ("done", "cancelled"):
            self.refresh()

    def again(self, entry, sources):
        self.app.add_paths(sources)
        if entry["kind"] == "clean":
            self.app.start_clean(sources)
            self.app.show_page("clean")
        elif entry["kind"] == "check":
            self.app.start_check(sources)
            self.app.show_page("check")
        else:
            self.app.show_page("compare")

    def clear_history(self):
        history.clear()
        self.refresh()
        self.app.refresh_pages("home")
