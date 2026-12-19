"""Paginile „Curățare” și „Verificare”: tabelul documentelor, ca în Explorer,
și panoul de detalii al documentului ales.

Tabelul e comun: aceleași documente apar pe ambele pagini, fiecare cu
rezultatul ei (curățat / riscul găsit). Butoanele lucrează pe documentele
bifate sau, dacă nu e bifat niciunul, pe toate.
"""

import os
from collections import Counter
from dataclasses import replace
from tkinter import messagebox

import customtkinter as ctk

from ...check.finder import KINDS
from ...check.report import check_file, verdict_line, write_batch_summary
from ...clean.pdf_export import export_pdf, word_available
from ...clean.pipeline import PROGRESS_STEPS, process_document_with_stats
from ...clean.summary import summarize_changes
from ...compare import archive
from ...core.config import log
from ...core.readers import count_words
from ...workspace import groups
from .. import dialogs, theme
from ..icons import icon
from ..main_window import format_size
from ..theme import PAD_PAGE, C, label
from ..widgets import command_bar, icon_button, page_title, pill
from .base import Page

CHECK_STEPS = [("open", "Deschid documentul"), ("check", "Caut greșelile și urmele AI")]
MAX_ROWS = 300
COLUMNS = (("", 30), ("Nume", 0), ("Tip", 56), ("Mărime", 76), ("Stare", 170), ("Locuri", 60))
# verdictul amprentei -> (text scurt, culoare, ordinea la sortare după risc)
RISK = {
    "confirmed_programmatic": ("Risc ridicat", "danger", 0),
    "likely_programmatic": ("Risc ridicat", "danger", 0),
    "suspect_programmatic": ("Risc mediu", "warning", 1),
    "weak_fingerprint": ("Risc scăzut", "muted", 2),
    "none": ("Fără amprentă", "success", 3),
    "na": ("Nu e .docx", "muted", 3),
}


def count_word(n, one, many):
    """„1 lucru”, „5 lucruri”, „20 de lucruri” (româna cere „de” de la 20)."""
    if n == 1:
        return f"1 {one}"
    return f"{n} {'de ' if n % 100 >= 20 or n % 100 == 0 and n else ''}{many}"


def row_state(app, path, mode):
    """(text, culoare, rang pentru sortare, locuri) pentru coloana „Stare”."""
    job = app.running
    if job and job.kind == mode and getattr(job, "current", None) == path:
        return "în lucru", "accent", 5, ""
    entry = app.result(path, mode)
    if entry is None:
        waiting = any(j.kind == mode and path in j.paths and j.state == "waiting" for j in app.jobs)
        return ("în așteptare" if waiting else "—"), "muted", 6, ""
    if not entry["ok"]:
        return "Eroare", "danger", -1, ""
    if mode == "clean":
        issues = len(entry["value"][1].get("compliance") or [])
        if issues:
            return f"Curățat, {issues} de verificat", "warning", 1, str(issues)
        return "Curățat", "success", 3, "0"
    report = entry["value"]
    text, color, rank = RISK.get(report.get("verdict_code"), RISK["none"])
    return text, color, rank, str(report.get("total", 0))


# ---------------------------------------------------------------------------
# pornirea sarcinilor
# ---------------------------------------------------------------------------

def start_clean(app, paths=None):
    paths = list(paths or app.targets())
    if not paths:
        app.set_status("Alege întâi documentele.", kind="warning")
        return None
    settings = app.settings
    clean = dict(settings.get("clean"))
    if not clean["ai"] and not clean["rm"]:
        app.set_status("Pornește cel puțin una dintre opțiuni în Setări › Curățare.", kind="warning")
        return None
    pdf = clean["pdf"] and word_available()
    profile = settings.profile()
    output = settings.output_options()
    # a.doc și a.odt în aceeași listă: rezultatul primește și extensia (a_doc_Curat.docx)
    stems = Counter(os.path.splitext(os.path.basename(p))[0].lower() for p in paths)

    def work(path, progress):
        stem = os.path.splitext(os.path.basename(path))[0].lower()
        out_opts = replace(output, keep_ext=True) if stems[stem] > 1 else output
        out, stats = process_document_with_stats(
            path, clean["ai"], clean["rm"], add_toc=clean["toc"], profile=profile,
            header_text=clean["header_text"] or None, deep_ai=clean["deep_ai"],
            progress=progress, output=out_opts)
        if pdf:
            progress("pdf")
            try:
                stats["pdf"] = export_pdf(out)
            except ValueError as e:
                # .docx e deja salvat: eșecul PDF nu anulează curățarea
                stats["pdf_error"] = str(e)
        return out, stats

    steps = PROGRESS_STEPS + ([("pdf", "Export PDF prin Word")] if pdf else [])
    title = "Curățare: " + (os.path.basename(paths[0]) if len(paths) == 1 else f"{len(paths)} documente")
    return app.enqueue("clean", title, paths, work, steps, lambda job: _finish_clean(app, job))


def _finish_clean(app, job):
    outputs = [(job.paths[i], r) for i, ok, r in job.results if ok]
    errors = [(job.paths[i], r) for i, ok, r in job.results if not ok]
    if outputs:
        app.last_output = outputs[-1][1][0]
    where = "în folderul ales" if app.settings.get("output", "folder") else "lângă originale"
    if len(outputs) == 1 and not errors:
        out, stats = outputs[0][1]
        issues = len(stats.get("compliance") or [])
        text = f"Salvat: {os.path.basename(out)}"
        if issues:
            text += f". {count_word(issues, 'lucru', 'lucruri')} de verificat manual"
        app.set_status(text, kind="success")
        if app.settings.get("output", "open_after"):
            app.open_document()
    elif outputs:
        manual = sum(1 for _p, (_o, stats) in outputs if stats.get("compliance"))
        text = (f"Salvate {len(outputs)} documente, {where}." if not errors else
                f"Salvate {len(outputs)} din {len(job.paths)} documente, {where}.")
        if manual:
            text += (" Un document are" if manual == 1 else f" {manual} documente au") + \
                " ceva de verificat manual."
        app.set_status(text, kind="warning" if errors else "success")
    else:
        message = errors[0][1] if errors else "Nu s-a salvat nimic."
        app.set_status(message, kind="error")
    if outputs and app.current not in {p for p, _r in outputs}:
        app.current = outputs[0][0]
    summary = app.status.cget("text")
    app.record("clean", job.paths, [r[0] for _p, r in outputs], summary)
    if outputs:
        app.notify("Curățare gata", summary,
                   [("Deschide folderul", lambda: app.show_in_folder(app.last_output))])


FAST_COUNT_EXTS = {".docx", ".txt", ".md", ".markdown"}   # .doc/.odt trec prin Word: prea lent


def short_documents(paths, min_words) -> list:
    """[(nume, cuvinte)] pentru documentele sub prag, numărate înainte de verificare."""
    if not min_words:
        return []
    out = []
    for path in paths:
        if os.path.splitext(path)[1].lower() not in FAST_COUNT_EXTS:
            continue
        try:
            words = count_words(path)
        except (ValueError, OSError):
            continue   # verificarea îl va raporta ca eroare, cu motivul
        if words < min_words:
            out.append((os.path.basename(path), words))
    return out


def confirm_short(app, paths) -> bool:
    """Întreabă dacă verifică totuși textele prea scurte; False = nu porni verificarea."""
    min_words = app.settings.get("finder", "min_words")
    short = short_documents(paths, min_words)
    if not short:
        return True
    names = "\n".join(f"{name}: {n} cuvinte" for name, n in short[:8])
    more = f"\n... și încă {len(short) - 8}" if len(short) > 8 else ""
    return messagebox.askyesno(
        "DocxClean MD", f"Sub {min_words} de cuvinte:\n{names}{more}\n\nPe un text atât de scurt "
        "semnele de stil și comparațiile sunt mai puțin sigure. Verific oricum?")


def start_check(app, paths=None):
    paths = list(paths or app.targets())
    if not paths:
        app.set_status("Alege întâi documentele.", kind="warning")
        return None
    if not confirm_short(app, paths):
        app.set_status("Verificarea nu a pornit.", kind="warning")
        return None
    kinds = list(app.settings.get("finder", "kinds"))
    phrases = list(app.settings.get("rules", "phrases"))
    out_dir = app.settings.get("output", "folder")
    spelling = app.settings.get("finder", "spelling")
    groups_root = app.settings.get("groups_dir") or groups.default_root()

    def work(path, progress):
        progress("check")
        return check_file(path, kinds=kinds, out_dir=out_dir, phrases=phrases,
                          archive=lambda p: _archive(p, groups_root), spelling=spelling,
                          web=app.settings.get("finder", "web"),
                          words=app.settings.get("rules", "words"),
                          min_words=app.settings.get("finder", "min_words"))

    title = "Verificare: " + (os.path.basename(paths[0]) if len(paths) == 1 else f"{len(paths)} documente")
    return app.enqueue("check", title, paths, work, CHECK_STEPS, lambda job: _finish_check(app, job))


def _archive(path, groups_root, skip_folder=""):
    """Comparația cu arhiva lucrărilor; o arhivă care nu se citește nu oprește verificarea."""
    try:
        return archive.archive_summary(path, groups_root, skip_folder)
    except (ValueError, OSError):
        log.warning("Comparația cu arhiva a eșuat pentru %s", path, exc_info=True)
        return None


def _finish_check(app, job):
    done = [(job.paths[i], r) for i, ok, r in job.results if ok]
    errors = [(job.paths[i], r) for i, ok, r in job.results if not ok]
    if not done:
        app.set_status(errors[0][1] if errors else "Nimic de verificat.", kind="error")
        app.record("check", job.paths, [], app.status.cget("text"))
        return
    app.last_output = done[-1][1]["docx_path"]
    if len(done) == 1 and not errors:
        text = verdict_line(done[0][1]) + ". Detaliile sunt în dreapta."
    else:
        risky = sum(RISK.get(r["verdict_code"], RISK["none"])[2] == 0 for _p, r in done)
        text = (f"Am verificat {len(done)} documente"
                + (f", {risky} cu risc ridicat" if risky else "") + ".")
    if app.current not in {p for p, _r in done}:
        app.current = done[0][0]
    app.set_status(text, kind="warning" if errors else "success")
    app.record("check", job.paths, [r["html_path"] for _p, r in done], text)
    app.notify("Verificare gata", text, [("Arată", app.restore)])


# ---------------------------------------------------------------------------
# tabelul
# ---------------------------------------------------------------------------

class FileTable:
    def __init__(self, page, parent):
        self.page = page
        self.app = page.app
        self.fonts = page.fonts
        self.sort_risk = False
        self.frame = ctk.CTkFrame(parent, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                                  border_width=1, border_color=C["border"])
        head = ctk.CTkFrame(self.frame, fg_color="transparent", height=34)
        head.pack(fill="x", padx=8, pady=(4, 0))
        self._grid(head)
        self.all_box = ctk.CTkCheckBox(head, text="", width=20, checkbox_width=16,
                                       checkbox_height=16, corner_radius=3, border_width=1,
                                       border_color=C["border_ctrl"], fg_color=C["accent"],
                                       hover_color=C["accent_hover"],
                                       checkmark_color=C["on_accent"], command=self._toggle_all)
        self.all_box.grid(row=0, column=0, padx=(4, 0), pady=6)
        for col, (text, _w) in enumerate(COLUMNS[1:], start=1):
            if text == "Stare":
                self.sort_btn = theme.button(head, self.fonts, "Stare", self._toggle_sort,
                                             kind="link", height=26, anchor="w",
                                             text_color=C["muted"], font=self.fonts.small)
                self.sort_btn.grid(row=0, column=col, sticky="w")
            else:
                label(head, self.fonts, text, kind="small").grid(row=0, column=col, sticky="w",
                                                                 padx=(4, 0))
        ctk.CTkFrame(self.frame, height=1, fg_color=C["border"], corner_radius=0).pack(fill="x")
        self.body = ctk.CTkScrollableFrame(self.frame, fg_color="transparent", corner_radius=0)
        self.body.pack(fill="both", expand=True, padx=2, pady=(0, 2))
        self.rows = []

    @staticmethod
    def _grid(frame):
        for col, (_t, width) in enumerate(COLUMNS):
            if width:
                frame.grid_columnconfigure(col, minsize=width, weight=0)
            else:
                frame.grid_columnconfigure(col, weight=1)

    def _toggle_all(self):
        on = bool(self.all_box.get())
        self.app.checked = set(self.app.files) if on else set()
        self.app.refresh_pages(self.app.page)

    def _toggle_sort(self):
        self.sort_risk = not self.sort_risk
        self.refresh()

    def ordered(self):
        files = list(self.app.files)
        if self.sort_risk:
            files.sort(key=lambda p: row_state(self.app, p, self.page.mode)[2])
        return files

    def refresh(self):
        for row in self.rows:
            row.destroy()
        self.rows = []
        app = self.app
        self.sort_btn.configure(text="Stare ↓" if self.sort_risk else "Stare")
        if app.checked and app.checked >= set(app.files):
            self.all_box.select()
        else:
            self.all_box.deselect()
        files = self.ordered()
        for path in files[:MAX_ROWS]:
            self.rows.append(self._row(path))
        theme.enable_keyboard(self.body)
        if len(files) > MAX_ROWS:
            more = label(self.body, self.fonts, f"și încă {len(files) - MAX_ROWS}", kind="small")
            more.pack(anchor="w", padx=12, pady=6)
            self.rows.append(more)

    def _row(self, path):
        app = self.app
        selected = path == app.current
        row = ctk.CTkFrame(self.body, fg_color=C["surface_alt"] if selected else "transparent",
                           corner_radius=theme.RADIUS_CTRL, height=36)
        row.pack(fill="x", pady=1)
        self._grid(row)
        box = ctk.CTkCheckBox(row, text="", width=20, checkbox_width=16, checkbox_height=16,
                              corner_radius=3, border_width=1, border_color=C["border_ctrl"],
                              fg_color=C["accent"], hover_color=C["accent_hover"],
                              checkmark_color=C["on_accent"],
                              command=lambda: app.toggle_check(path, bool(box.get())))
        if path in app.checked:
            box.select()
        box.grid(row=0, column=0, padx=(4, 0), pady=6)
        name = ctk.CTkLabel(row, text=os.path.basename(path), font=self.fonts.body,
                            text_color=C["text"], anchor="w", image=icon("doc", 16, "muted"),
                            compound="left")
        name.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        ext = os.path.splitext(path)[1].lstrip(".").upper()
        cells = [label(row, self.fonts, ext, kind="small"),
                 label(row, self.fonts, format_size(path), kind="small")]
        text, color, _rank, places = row_state(app, path, self.page.mode)
        cells.append(pill(row, self.fonts, text, color))
        cells.append(label(row, self.fonts, places, kind="small"))
        for col, cell in enumerate(cells, start=2):
            cell.grid(row=0, column=col, sticky="w", padx=(4, 0))
        for widget in (row, name, *cells):
            widget.bind("<Button-1>", lambda e: app.select(path))
            widget.bind("<Double-Button-1>", lambda e: self.page.open_item(path))
        return row


# ---------------------------------------------------------------------------
# paginile
# ---------------------------------------------------------------------------

class DocumentsPage(Page):
    scroll = False
    mode = "clean"
    title = ""
    subtitle = ""

    def build(self):
        self.frame.grid_columnconfigure(0, weight=1)
        self.frame.grid_rowconfigure(3, weight=1)
        top = ctk.CTkFrame(self.frame, fg_color="transparent")
        top.grid(row=0, column=0, columnspan=2, sticky="ew")
        page_title(top, self.fonts, self.title)
        bar = command_bar(top)
        self.build_commands(bar)
        self.summary = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.summary.grid(row=1, column=0, columnspan=2, sticky="ew", padx=PAD_PAGE, pady=(0, 8))
        self.summary_label = label(self.summary, self.fonts, "", kind="small", wraplength=640)
        self.summary_label.pack(side="left", fill="x", expand=True)
        self.summary_link = theme.button(self.summary, self.fonts, "Schimbă", lambda: None,
                                         kind="link")
        self.summary_link.pack(side="right")
        self.progress = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.progress_label = label(self.progress, self.fonts, "", kind="small")
        self.progress_label.pack(side="left")
        self.progress_bar = ctk.CTkProgressBar(self.progress, height=4, corner_radius=2,
                                               fg_color=C["surface_alt"],
                                               progress_color=C["accent"])
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(12, 0))
        self.progress_bar.set(0)

        self.table = FileTable(self, self.frame)
        self.table.frame.grid(row=3, column=0, sticky="nsew", padx=(PAD_PAGE, 8), pady=(0, PAD_PAGE))
        self.empty = self._build_empty()
        self.details = ctk.CTkScrollableFrame(self.frame, width=300, fg_color=C["surface"],
                                              corner_radius=theme.RADIUS_PANEL, border_width=1,
                                              border_color=C["border"])
        self.details.grid(row=3, column=1, sticky="ns", padx=(0, PAD_PAGE), pady=(0, PAD_PAGE))

    def build_commands(self, bar):
        icon_button(bar, self.fonts, "Adaugă fișiere", self.app.browse, "add").pack(side="left")
        icon_button(bar, self.fonts, "Adaugă folder", self.app.browse_folder, "folder_add").pack(
            side="left", padx=(6, 0))
        self.remove_btn = icon_button(bar, self.fonts, "Scoate din listă", self._remove, "x")
        self.remove_btn.pack(side="left", padx=(6, 0))

    def _build_empty(self):
        box = ctk.CTkFrame(self.frame, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                           border_width=1, border_color=C["border_ctrl"])
        inner = ctk.CTkFrame(box, fg_color="transparent")
        inner.place(relx=0.5, rely=0.45, anchor="center")
        ctk.CTkLabel(inner, text="", image=icon("add", 32, "accent_text")).pack()
        title = label(inner, self.fonts, "Trage documentele aici", kind="h2")
        title.configure(anchor="center")
        title.pack(pady=(8, 2))
        self.empty_formats = label(inner, self.fonts, "", kind="small")
        self.empty_formats.configure(anchor="center")
        self.empty_formats.pack()
        links = ctk.CTkFrame(inner, fg_color="transparent")
        links.pack(pady=(8, 0))
        icon_button(links, self.fonts, "Alege fișiere", self.app.browse, "doc").pack(side="left")
        icon_button(links, self.fonts, "Alege un folder", self.app.browse_folder,
                    "folder_open").pack(side="left", padx=(8, 0))
        box.bind("<Button-1>", lambda e: self.app.browse())
        return box

    def _remove(self):
        app = self.app
        targets = [p for p in app.files if p in app.checked] or ([app.current] if app.current else [])
        app.remove_files(targets)

    # ---- reîmprospătare
    def refresh(self):
        app = self.app
        has = bool(app.files)
        if has:
            self.empty.grid_forget()
            self.table.frame.grid(row=3, column=0, sticky="nsew", padx=(PAD_PAGE, 8),
                                  pady=(0, PAD_PAGE))
            self.details.grid(row=3, column=1, sticky="ns", padx=(0, PAD_PAGE), pady=(0, PAD_PAGE))
            self.table.refresh()
        else:
            self.table.frame.grid_forget()
            self.details.grid_forget()
            self.empty.grid(row=3, column=0, columnspan=2, sticky="nsew", padx=PAD_PAGE,
                            pady=(0, PAD_PAGE))
        self.empty_formats.configure(text=self.formats)
        self.refresh_summary()
        self.refresh_buttons()
        self.refresh_progress()
        if has:
            self.refresh_details()

    def refresh_progress(self):
        job = self.app.running
        if job and job.kind == self.mode:
            self.progress_label.configure(text=job.step_text)
            self.progress_bar.set(job.progress)
            self.progress.grid(row=2, column=0, columnspan=2, sticky="ew", padx=PAD_PAGE,
                               pady=(0, 8))
        else:
            self.progress.grid_forget()

    def on_progress(self, job):
        if job.kind == self.mode:
            self.refresh_progress()
            if job.state in ("done", "cancelled") or len(job.results) != getattr(self, "_seen", -1):
                self._seen = len(job.results)
                self.table.refresh()

    def refresh_buttons(self):
        state = "normal" if self.app.files else "disabled"
        self.primary_btn.configure(state=state)
        self.remove_btn.configure(state=state)

    def open_item(self, path):
        """Dublu clic pe un rând."""

    # ---- panoul de detalii
    def refresh_details(self):
        self.clear(self.details)
        path = self.app.current
        if not path:
            label(self.details, self.fonts, "Alege un document din listă.", kind="small").pack(
                fill="x", padx=12, pady=12)
            return
        box = self.details
        label(box, self.fonts, os.path.basename(path), kind="h2", wraplength=280).pack(
            fill="x", padx=12, pady=(12, 0))
        label(box, self.fonts, f"{format_size(path)} · {os.path.dirname(path)}", kind="small",
              wraplength=280).pack(fill="x", padx=12, pady=(2, 8))
        entry = self.app.result(path, self.mode)
        if entry is None:
            self.details_empty(box, path)
        elif not entry["ok"]:
            ctk.CTkLabel(box, text=entry["error"], font=self.fonts.body, text_color=C["danger"],
                         wraplength=280, justify="left", anchor="w").pack(fill="x", padx=12)
            self._detail_btn(box, "Încearcă din nou", lambda: self.run_one(path), "sync")
        else:
            self.details_result(box, path, entry["value"])
        theme.enable_keyboard(box)

    def _detail_btn(self, box, text, command, name, kind="secondary"):
        btn = icon_button(box, self.fonts, text, command, name, kind=kind, anchor="w")
        btn.pack(fill="x", padx=12, pady=(6, 0))
        return btn

    def _list(self, box, title, lines, color="text"):
        label(box, self.fonts, title, kind="strong").pack(fill="x", padx=12, pady=(12, 2))
        for line in lines:
            ctk.CTkLabel(box, text="• " + line, font=self.fonts.small, text_color=C[color],
                         wraplength=280, justify="left", anchor="w").pack(fill="x", padx=12)


class CleanPage(DocumentsPage):
    mode = "clean"
    title = "Curățare"

    @property
    def formats(self):
        return ".docx, .doc, .odt, .rtf, .txt, .md"

    def build_commands(self, bar):
        super().build_commands(bar)
        self.primary_btn = icon_button(bar, self.fonts, "Curăță documentele", self.primary,
                                       "play", kind="primary")
        self.primary_btn.pack(side="right")
        self.clean_btn = self.primary_btn

    def primary(self):
        return self.app.start_clean()

    def run_one(self, path):
        self.app.start_clean([path])

    def refresh_summary(self):
        clean = self.settings.get("clean")
        parts = []
        if clean["rm"]:
            profile = self.settings.profile()
            parts.append(f"Profil: {profile.name}")
            parts.append(f"{profile.font} {profile.size:g}, interlinie {profile.line_spacing:g}, "
                         "margini " + "/".join(f"{m:g}" for m in profile.margins) + " mm")
        extra = (["curățare AI"] if clean["ai"] else []) + \
            (["PDF"] if clean["pdf"] and word_available() else [])
        if extra:
            parts.append("plus " + " și ".join(extra))
        self.summary_label.configure(text=" · ".join(parts) if parts else "Nicio operație pornită")
        category = "Formatare" if clean["rm"] else "Curățare"
        self.summary_link.configure(command=lambda: self.app.open_settings(category))

    def refresh_buttons(self):
        super().refresh_buttons()
        n = len(self.app.targets())
        self.primary_btn.configure(text="Curăță documentele" if n != 1 else "Curăță documentul")

    def open_item(self, path):
        entry = self.app.result(path, "clean")
        if entry and entry["ok"]:
            self.app.open_path(entry["value"][0])

    def details_empty(self, box, path):
        label(box, self.fonts, "Încă necurățat.", kind="small").pack(fill="x", padx=12)
        self._detail_btn(box, "Curăță doar acest document", lambda: self.run_one(path), "play")
        self._detail_btn(box, "Deschide originalul", lambda: self.app.open_path(path), "open")

    def details_result(self, box, path, value):
        out, stats = value
        ctk.CTkLabel(box, text="Salvat: " + os.path.basename(out), font=self.fonts.body,
                     text_color=C["success"], wraplength=280, justify="left",
                     anchor="w").pack(fill="x", padx=12)
        self._detail_btn(box, "Deschide documentul", lambda: self.app.open_path(out), "open",
                         kind="primary")
        self._detail_btn(box, "Arată în folder", lambda: self.app.show_in_folder(out), "folder")
        self._detail_btn(box, "Înainte și după", lambda: self.app.show_page(
            "review", original=path, cleaned=out), "compare")
        self._detail_btn(box, "Anulează curățarea", lambda: self._undo(path, out, stats), "undo")
        changes = summarize_changes(stats) or ["documentul era deja curat"]
        if stats.get("pdf_error"):
            changes.append(stats["pdf_error"])
        self._list(box, "Ce s-a schimbat", changes)
        issues = stats.get("compliance") or []
        if issues:
            self._list(box, f"De verificat manual ({len(issues)})",
                       [i["message"] for i in issues], color="warning")
            label(box, self.fonts, "Le găsești în Word, în documentul curățat.", kind="small",
                  wraplength=280).pack(fill="x", padx=12, pady=(4, 12))

    def _undo(self, path, out, stats):
        """Șterge documentul curățat (și PDF-ul): originalul nu a fost atins niciodată."""
        name = os.path.basename(out)
        if not messagebox.askyesno("DocxClean MD", f"Șterg {name}? Originalul rămâne cum era."):
            return
        for target in (out, stats.get("pdf")):
            if target and os.path.isfile(target):
                try:
                    os.remove(target)
                except PermissionError:
                    messagebox.showerror("DocxClean MD", f"{os.path.basename(target)} e deschis "
                                         "în Word. Închide-l și încearcă din nou.")
                    return
        self.app.results.get(path, {}).pop("clean", None)
        self.app.set_status(f"Curățarea a fost anulată: {name} șters.")
        self.app.refresh_pages()


class CheckPage(DocumentsPage):
    mode = "check"
    title = "Verificare"

    @property
    def formats(self):
        return ".docx, .doc, .odt, .rtf, .txt, .md, .pdf, .pptx"

    def build_commands(self, bar):
        super().build_commands(bar)
        self.primary_btn = icon_button(bar, self.fonts, "Găsește greșelile", self.primary,
                                       "check", kind="primary")
        self.primary_btn.pack(side="right")
        self.check_btn = self.primary_btn
        self.summary_btn = icon_button(bar, self.fonts, "Rezumat în browser", self._summary,
                                       "open")
        self.summary_btn.pack(side="right", padx=(0, 6))

    def primary(self):
        return self.app.start_check()

    def run_one(self, path):
        self.app.start_check([path])

    def refresh_summary(self):
        kinds = self.settings.get("finder", "kinds")
        names = [KINDS[k][0] for k in kinds]
        phrases = len(self.settings.get("rules", "phrases"))
        text = "Marchez: " + ", ".join(n[0].lower() + n[1:] for n in names)
        if phrases:
            text += f" · plus {count_word(phrases, 'expresie', 'expresii')} din lista ta"
        self.summary_label.configure(text=text)
        self.summary_link.configure(command=lambda: self.app.show_page("rules"))

    def refresh_buttons(self):
        super().refresh_buttons()
        done = [p for p in self.app.files if (self.app.result(p, "check") or {}).get("ok")]
        self.summary_btn.configure(state="normal" if len(done) > 1 else "disabled")

    def _summary(self):
        done = [(p, self.app.result(p, "check")["value"]) for p in self.app.files
                if (self.app.result(p, "check") or {}).get("ok")]
        if not done:
            return
        folder = self.settings.get("output", "folder") or os.path.dirname(done[0][0])
        self.app.open_path(write_batch_summary(done, folder))

    def open_item(self, path):
        entry = self.app.result(path, "check")
        if entry and entry["ok"]:
            self.app.show_page("viewer", report=entry["value"])

    def details_empty(self, box, path):
        label(box, self.fonts, "Încă neverificat.", kind="small").pack(fill="x", padx=12)
        self._detail_btn(box, "Verifică doar acest document", lambda: self.run_one(path), "check")
        self._detail_btn(box, "Scanează urme AI", lambda: dialogs.start_scan(self.app, path),
                         "search")

    def details_result(self, box, path, report):
        text, color, _rank = RISK.get(report.get("verdict_code"), RISK["none"])
        ctk.CTkLabel(box, text=text, font=self.fonts.title, text_color=C[color],
                     anchor="w").pack(fill="x", padx=12)
        label(box, self.fonts, verdict_line(report), kind="small", wraplength=280).pack(
            fill="x", padx=12, pady=(0, 4))
        self._detail_btn(box, "Deschide în vizualizator",
                         lambda: self.app.show_page("viewer", report=report), "eye", kind="primary")
        self._detail_btn(box, "Raportul în browser",
                         lambda: self.app.open_path(report["html_path"]), "open")
        self._detail_btn(box, "Copia cu comentarii (.docx)",
                         lambda: self.app.open_path(report["docx_path"]), "doc")
        self._detail_btn(box, "Scanează urme AI", lambda: dialogs.start_scan(self.app, path),
                         "search")
        label(box, self.fonts, "Locuri marcate", kind="strong").pack(fill="x", padx=12,
                                                                     pady=(12, 2))
        for kind in report.get("kinds", KINDS):
            name, hex_color, _hl = KINDS[kind]
            row = ctk.CTkFrame(box, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=1)
            ctk.CTkFrame(row, width=10, height=10, corner_radius=2, fg_color=hex_color).pack(
                side="left", padx=(0, 8))
            label(row, self.fonts, name, kind="small").pack(side="left")
            label(row, self.fonts, str(report["counts"].get(kind, 0)), kind="small").pack(
                side="right")
        if report.get("notes"):
            self._list(box, "Structura lucrării", report["notes"], color="warning")
        lines = archive.summary_lines(report.get("archive"))
        if lines:
            found = report["archive"]
            high = max(found["total"], found.get("fuzzy_total", 0)) >= archive.HIGH_SHARE
            self._list(box, "În arhiva lucrărilor", lines, color="danger" if high else "text")
        label(box, self.fonts, "", kind="small").pack(pady=4)
