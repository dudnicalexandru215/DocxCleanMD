"""Pagina „Foaia de titlu”: formularul în stânga, pagina A4 în dreapta,
desenată din aceleași rânduri care intră în document (title_page_lines)."""

import os
import tkinter as tk
from tkinter import messagebox

import customtkinter as ctk

from ...clean.title_page import apply_title_page, title_page_lines
from ...core.config import TITLE_FIELDS
from .. import theme
from ..theme import PAD_PAGE, C, entry, label, option_menu
from ..widgets import icon_button, page_title
from .base import Page

# șabloane: valorile care diferă de la o instituție la alta
TEMPLATES = {
    "Colegiul Tehnic Feroviar Bălți": {"institutia": "IP Colegiul Tehnic Feroviar din Bălți",
                                       "tip_lucrare": "RAPORT", "orasul": "Bălți"},
    "Universitate (licență)": {"institutia": "Universitatea de Stat din Moldova",
                               "tip_lucrare": "TEZĂ DE LICENȚĂ", "subtitlu": "",
                               "orasul": "Chișinău"},
    "Referat": {"tip_lucrare": "REFERAT", "subtitlu": "la disciplina"},
    "Lucrare de laborator": {"tip_lucrare": "LUCRARE DE LABORATOR", "subtitlu": "nr. 1"},
}
PAGE_W, PAGE_H = 300, 424        # A4 la scară (210 × 297 mm)


class TitlePage(Page):
    scroll = False

    def build(self):
        self.frame.grid_columnconfigure(0, weight=1)
        self.frame.grid_rowconfigure(1, weight=1)
        top = ctk.CTkFrame(self.frame, fg_color="transparent")
        top.grid(row=0, column=0, columnspan=2, sticky="ew")
        head = page_title(top, self.fonts, "Foaia de titlu")
        self.insert_btn = icon_button(head, self.fonts, "Adaugă în document", self.primary,
                                      "title", kind="primary")
        self.insert_btn.pack(side="right")
        self.template = option_menu(head, self.fonts, ["Șablon..."] + list(TEMPLATES),
                                    self.apply_template, width=240)
        self.template.set("Șablon...")
        self.template.pack(side="right", padx=(0, 8))
        self.doc_label = label(top, self.fonts, "", kind="small")
        self.doc_label.pack(fill="x", padx=PAD_PAGE, pady=(0, 8))

        form = ctk.CTkScrollableFrame(self.frame, fg_color="transparent", corner_radius=0)
        form.grid(row=1, column=0, sticky="nsew", padx=(PAD_PAGE, 8), pady=(0, PAD_PAGE))
        form.grid_columnconfigure(0, weight=1)
        form.grid_columnconfigure(1, weight=1)
        saved = self.settings.get("title")
        self.entries = {}
        for i, (key, text, default, req) in enumerate(TITLE_FIELDS):
            cell = ctk.CTkFrame(form, fg_color="transparent")
            cell.grid(row=i // 2, column=i % 2, sticky="ew", padx=(0, 12), pady=4)
            label(cell, self.fonts, text + (" *" if req else ""), kind="small").pack(fill="x")
            field = entry(cell, self.fonts)
            value = saved.get(key) if key != "nota" else None
            field.insert(0, str(value or default))
            field.pack(fill="x")
            field.bind("<KeyRelease>", lambda e: self.draw())
            self.entries[key] = field
        self.error = ctk.CTkLabel(form, text="", font=self.fonts.small, text_color=C["danger"],
                                  anchor="w", justify="left")
        self.error.grid(row=len(TITLE_FIELDS), column=0, columnspan=2, sticky="ew")
        label(form, self.fonts, "Datele se țin minte pentru data viitoare (fără notă). "
              "Documentul se salvează ca o copie nouă, originalul rămâne.", kind="small",
              wraplength=520).grid(row=len(TITLE_FIELDS) + 1, column=0, columnspan=2,
                                   sticky="ew", pady=(8, 0))

        preview = ctk.CTkFrame(self.frame, fg_color=C["surface_alt"],
                               corner_radius=theme.RADIUS_PANEL)
        preview.grid(row=1, column=1, sticky="ns", padx=(0, PAD_PAGE), pady=(0, PAD_PAGE))
        self.canvas = tk.Canvas(preview, width=PAGE_W, height=PAGE_H, highlightthickness=0,
                                bg=self._bg(preview))
        self.canvas.pack(padx=24, pady=24)
        self.draw()

    def _bg(self, widget):
        return widget._apply_appearance_mode(C["surface_alt"])

    def values(self):
        return {key: self.entries[key].get().strip() for key, *_ in TITLE_FIELDS}

    def apply_template(self, name):
        for key, value in TEMPLATES.get(name, {}).items():
            self.entries[key].delete(0, "end")
            self.entries[key].insert(0, value)
        self.draw()

    def draw(self):
        """Pagina A4: rândurile foii de titlu, centrate, cu marginile profilului."""
        c = self.canvas
        c.delete("all")
        c.create_rectangle(4, 4, PAGE_W + 2, PAGE_H + 2, fill="#c8c8c8", outline="")
        c.create_rectangle(0, 0, PAGE_W - 2, PAGE_H - 2, fill="#ffffff", outline="#d0d0d0")
        profile = self.settings.profile()
        left, right, top, bottom = (m * PAGE_W / 210 for m in profile.margins)
        c.create_rectangle(left, top, PAGE_W - right, PAGE_H - bottom, outline="#e3e3e3",
                           dash=(2, 3))
        lines = title_page_lines(self.values())
        bold = {0, 1, 4, 7}
        y = top + 4
        step = (PAGE_H - top - bottom - 12) / max(1, len(lines))
        for i, line in enumerate(lines):
            if line:
                size = 9 if i == 4 else 6
                c.create_text((left + PAGE_W - right) / 2, y, text=line, width=PAGE_W - left - right,
                              fill="#1b1b1b", justify="center",
                              font=("Times New Roman", size, "bold" if i in bold else "normal"))
            y += step

    def refresh(self):
        path = self.app.file_path
        self.doc_label.configure(text=f"Documentul: {os.path.basename(path)}" if path else
                                 "Alege documentul la Curățare sau adaugă-l aici.")
        busy = self.app.running is not None and self.app.running.kind == "title"
        self.insert_btn.configure(state="normal" if path and not busy else "disabled")
        self.canvas.configure(bg=self._bg(self.canvas.master))
        self.draw()

    def primary(self):
        values, missing = self.values(), []
        for key, text, _default, req in TITLE_FIELDS:
            bad = req and not values[key]
            self.entries[key].configure(border_color=C["danger"] if bad else C["border_ctrl"])
            if bad:
                missing.append(text)
        if missing:
            self.error.configure(text="Completează câmpurile obligatorii: " + ", ".join(missing))
            return
        self.error.configure(text="")
        self.settings.set("title", {k: v for k, v in values.items() if k != "nota"})
        self.insert(values)

    def insert(self, fields, replace=False):
        path = self.app.file_path
        if not path:
            return
        output = self.settings.output_options()

        def work(_path, progress):
            progress("title")
            return apply_title_page(path, fields, replace_if_exists=replace, output=output)

        def finish(job):
            if not job.outputs:
                self.app.set_status(job.results[0][2] if job.results else "Nu s-a salvat.",
                                    kind="error")
                return
            out, action = job.outputs[0]
            if action == "exists":
                if messagebox.askyesno("DocxClean MD", "Documentul are deja o foaie de titlu.\n"
                                       "O înlocuiesc cu cea nouă?"):
                    self.insert(fields, replace=True)
                else:
                    self.app.set_status("Foaia de titlu nu a fost schimbată.")
                return
            verb = "înlocuită" if action == "replaced" else "adăugată"
            self.app.last_output = out
            # documentul rezultat devine cel selectat, gata de curățare
            self.app._set_files([out if p == path else p for p in self.app.files] or [out])
            self.app.current = out
            self.app.set_status(f"Foaia de titlu {verb}: {os.path.basename(out)}", kind="success")
            self.app.record("title", [path], [out], self.app.status.cget("text"))
            self.refresh()

        self.app.enqueue("title", "Foaia de titlu", [path], work,
                         [("title", "Adaug foaia de titlu")], finish)

    def on_progress(self, job):
        if job.state in ("done", "cancelled"):
            self.refresh()


