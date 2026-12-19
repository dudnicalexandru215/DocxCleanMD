"""Vizualizatorul verificării: textul lucrării cu locurile marcate în stânga,
lista locurilor în dreapta. Profesorul poate ignora un loc (fals pozitiv) și
scrie observații; „Salvează” rescrie raportul HTML și copia .docx."""

import os
import queue
import threading
import tkinter as tk

import customtkinter as ctk

from ...check.finder import KINDS
from ...check.report import rewrite_outputs, verdict_line
from ...clean.pdf_export import export_pdf, word_available
from .. import theme
from ..theme import PAD_PAGE, C, label, option_menu
from ..widgets import icon_button
from .base import Page

MAX_LIST = 400       # lista din dreapta; textul arată toate semnele oricum


class ViewerPage(Page):
    scroll = False

    def build(self):
        self.report = None
        self.ignored = set()      # (paragraf, număr) ignorate, până la salvare
        self.frame.grid_columnconfigure(0, weight=1)
        self.frame.grid_rowconfigure(1, weight=1)
        head = ctk.CTkFrame(self.frame, fg_color="transparent")
        head.grid(row=0, column=0, columnspan=2, sticky="ew", padx=PAD_PAGE, pady=(16, 8))
        icon_button(head, self.fonts, "Înapoi", lambda: self.app.show_page("check"), "back",
                    kind="link").pack(side="left")
        self.title = label(head, self.fonts, "", kind="title")
        self.title.pack(side="left", padx=(8, 0))
        self.save_btn = icon_button(head, self.fonts, "Salvează raportul", self.save, "save",
                                    kind="primary")
        self.save_btn.pack(side="right")
        self.pdf_btn = icon_button(head, self.fonts, "PDF", self.export_pdf, "download")
        self.pdf_btn.pack(side="right", padx=(0, 6))
        icon_button(head, self.fonts, "În browser",
                    lambda: self.app.open_path(self.report["html_path"]), "open").pack(
            side="right", padx=(0, 6))

        page = ctk.CTkFrame(self.frame, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                            border_width=1, border_color=C["border"])
        page.grid(row=1, column=0, sticky="nsew", padx=(PAD_PAGE, 8), pady=(0, PAD_PAGE))
        self.text = tk.Text(page, wrap="word", relief="flat", borderwidth=0, padx=28, pady=20,
                            font=("Times New Roman", 12), cursor="arrow", spacing3=6)
        bar = ctk.CTkScrollbar(page, command=self.text.yview)
        self.text.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y", padx=(0, 2), pady=2)
        self.text.pack(fill="both", expand=True, padx=1, pady=1)

        side = ctk.CTkFrame(self.frame, fg_color="transparent", width=340)
        side.grid(row=1, column=1, sticky="ns", padx=(0, PAD_PAGE), pady=(0, PAD_PAGE))
        side.grid_propagate(False)
        side.pack_propagate(False)
        self.verdict = label(side, self.fonts, "", kind="small", wraplength=320)
        self.verdict.pack(fill="x")
        self.filter = option_menu(side, self.fonts, ["Toate"], self.fill_list, width=340)
        self.filter.pack(fill="x", pady=(8, 6))
        self.list = ctk.CTkScrollableFrame(side, fg_color=C["surface"],
                                           corner_radius=theme.RADIUS_PANEL, border_width=1,
                                           border_color=C["border"])
        self.list.pack(fill="both", expand=True)
        label(side, self.fonts, "Observațiile profesorului", kind="strong").pack(
            fill="x", pady=(10, 4))
        self.notes = ctk.CTkTextbox(side, height=96, font=self.fonts.body, border_width=1,
                                    border_color=C["border_ctrl"], fg_color=C["surface"],
                                    text_color=C["text"], corner_radius=theme.RADIUS_CTRL)
        self.notes.pack(fill="x")
        self._q = queue.Queue()

    # ---- afișare
    def show(self, report=None, **_kw):
        if report is not None and report is not self.report:
            self.report = report
            self.ignored = set()
            self.notes.delete("1.0", "end")
            self.notes.insert("1.0", "\n".join(report.get("teacher_notes") or []))
        self.refresh()

    def marks(self):
        for pi, p in enumerate(self.report["paragraphs"]):
            for m in p["marks"]:
                if (pi, m["n"]) not in self.ignored:
                    yield pi, m

    def refresh(self):
        report = self.report
        if report is None:
            return
        self.title.configure(text=os.path.basename(report["src_path"]))
        self.verdict.configure(text=verdict_line(report))
        self.pdf_btn.configure(state="normal" if word_available() else "disabled")
        names = ["Toate"] + [f"{KINDS[k][0]} ({report['counts'].get(k, 0)})"
                             for k in report["kinds"]]
        self.filter.configure(values=names)
        if self.filter.get() not in names:
            self.filter.set("Toate")
        self.draw_text()
        self.fill_list(self.filter.get())

    def draw_text(self):
        t = self.text
        mode = 0 if ctk.get_appearance_mode() == "Light" else 1
        t.configure(state="normal", bg=C["surface"][mode], fg=C["text"][mode],
                    selectbackground=C["accent"][mode])
        t.delete("1.0", "end")
        for kind, (_name, color, _hl) in KINDS.items():
            t.tag_configure(kind, foreground=color, underline=True,
                            font=("Times New Roman", 12, "bold" if kind == "ai" else "normal"))
            t.tag_configure(kind + "_hit", background=color, foreground="#ffffff")
        t.tag_configure("h", font=("Times New Roman", 14, "bold"), spacing1=8)
        for pi, p in enumerate(self.report["paragraphs"]):
            if not p["text"].strip():
                continue
            start = t.index("end-1c")
            t.insert("end", p["text"] + "\n", ("h",) if p["level"] else ())
            t.mark_set(f"p{pi}", start)
            t.mark_gravity(f"p{pi}", "left")
            for m in p["marks"]:
                if (pi, m["n"]) in self.ignored:
                    continue
                a, b = f"{start}+{m['start']}c", f"{start}+{m['end']}c"
                t.tag_add(m["kind"], a, b)
                t.tag_add(f"m{m['n']}", a, b)
        t.configure(state="disabled")

    def fill_list(self, value):
        self.clear(self.list)
        kind = next((k for k, v in KINDS.items() if value.startswith(v[0])), None)
        shown = [(pi, m) for pi, m in self.marks() if kind is None or m["kind"] == kind]
        if not shown:
            label(self.list, self.fonts, "Niciun loc marcat.", kind="small").pack(
                fill="x", padx=8, pady=8)
        for pi, m in shown[:MAX_LIST]:
            row = ctk.CTkFrame(self.list, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkFrame(row, width=4, height=8, corner_radius=2,
                         fg_color=KINDS[m["kind"]][1]).pack(side="left", fill="y", padx=(2, 8))
            text = self.report["paragraphs"][pi]["text"][m["start"]:m["end"]]
            body = ctk.CTkLabel(row, text=f"{m['n']}. {m['message']}" +
                                (f"\n„{text[:60]}”" if text.strip() else ""),
                                font=self.fonts.small, text_color=C["text"], anchor="w",
                                justify="left", wraplength=230)
            body.pack(side="left", fill="x", expand=True)
            body.bind("<Button-1>", lambda e, n=m["n"], k=m["kind"]: self.jump(n, k))
            icon_button(row, self.fonts, "", lambda key=(pi, m["n"]): self.ignore(key), "x",
                        kind="link", width=28, height=26).pack(side="right")
        if len(shown) > MAX_LIST:
            label(self.list, self.fonts, f"și încă {len(shown) - MAX_LIST}", kind="small").pack(
                fill="x", padx=8)

    def jump(self, n, kind):
        t = self.text
        ranges = t.tag_ranges(f"m{n}")
        if not ranges:
            return
        for k in KINDS:
            t.tag_remove(k + "_hit", "1.0", "end")
        t.tag_add(kind + "_hit", ranges[0], ranges[1])
        t.see(ranges[0])

    def ignore(self, key):
        self.ignored.add(key)
        self.draw_text()
        self.fill_list(self.filter.get())

    # ---- salvare
    def apply_changes(self):
        """Locurile ignorate ies din raport; observațiile intră în el."""
        report = self.report
        for pi, p in enumerate(report["paragraphs"]):
            p["marks"] = [m for m in p["marks"] if (pi, m["n"]) not in self.ignored]
        report["teacher_notes"] = [line.strip() for line in
                                   self.notes.get("1.0", "end").splitlines() if line.strip()]
        self.ignored = set()

    def save(self):
        self.apply_changes()
        try:
            rewrite_outputs(self.report)
        except PermissionError:
            self.app.set_status("Copia .docx e deschisă în Word. Închide-o și salvează din nou.",
                                kind="error")
            return
        self.app.set_status(f"Raportul a fost salvat: {self.report['total']} locuri marcate.",
                            kind="success")
        self.refresh()
        self.app.refresh_pages("check")

    def export_pdf(self):
        self.save()
        path = self.report["docx_path"]
        self.pdf_btn.configure(state="disabled")
        self.app.set_status("Se face PDF-ul prin Word...")

        def worker():
            try:
                self._q.put((True, export_pdf(path, update_docx=False)))
            except ValueError as e:
                self._q.put((False, str(e)))

        threading.Thread(target=worker, daemon=True).start()
        self.app.root.after(200, self._poll)

    def _poll(self):
        try:
            ok, value = self._q.get_nowait()
        except queue.Empty:
            self.app.root.after(200, self._poll)
            return
        self.pdf_btn.configure(state="normal")
        if ok:
            self.app.set_status(f"Salvat: {os.path.basename(value)}", kind="success")
            self.app.open_path(value)
        else:
            self.app.set_status(value, kind="error")


