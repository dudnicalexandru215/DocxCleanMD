"""Fereastra principală.

Două moduri cu un singur buton principal fiecare:
- „Curățare”: documentele se curăță și se formatează după profil;
- „Verificare”: Mistake-Finder marchează urmele AI și greșelile, fără să
  schimbe documentul.
Lista de fișiere, progresul și rezultatul sunt comune. Tot ce se alege rar
stă în fereastra „Setări” (settings_window.py).
"""

import os
import queue
from collections import Counter
from dataclasses import replace
import subprocess
import threading
import tkinter as tk
import webbrowser
from tkinter import filedialog, messagebox

import customtkinter as ctk
from tkinterdnd2 import DND_FILES, TkinterDnD

from .. import batch
from ..ai_traces import format_ai_scan_report, scan_ai_traces
from ..compare import HIGH_SHARE, MIN_SHOWN, compare_versions, write_group_report
from ..config import __version__, log
from ..mistake_finder import KINDS, check_file, verdict_line, write_batch_summary
from ..pdf_export import export_pdf, word_available
from ..pipeline import PROGRESS_STEPS, expand_input_paths, process_document_with_stats
from ..readers import CHECK_EXTS, SUPPORTED_EXTS
from ..settings import Settings
from ..summary import summarize_changes
from ..title_page import apply_title_page
from ..updates import newer_release
from . import dialogs, theme
from .settings_window import SettingsWindow
from .theme import C, PAD, RADIUS_PANEL, button, label

MODES = {"clean": "Curățare", "check": "Verificare"}
MAX_ISSUES_SHOWN = 6     # restul problemelor: „și încă N”
MAX_VISIBLE_FILES = 5    # peste atât: „și încă N documente”
FILE_EXTS = {"clean": SUPPORTED_EXTS, "check": CHECK_EXTS}
FORMATS_TEXT = {"clean": ".docx, .doc, .odt, .rtf, .txt, .md",
                "check": ".docx, .doc, .odt, .rtf, .txt, .md, .pdf, .pptx"}
CHECK_STEPS = [("open", "Deschid documentul"), ("check", "Caut greșelile și urmele AI")]


class DndCTk(ctk.CTk, TkinterDnD.DnDWrapper):
    """Fereastră CTk cu drag & drop. Fiind CTk (nu tk.Tk simplu), scalarea
    DPI o face customtkinter singur, fără calcule manuale de înălțime."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.TkdndVersion = TkinterDnD._require(self)


def format_size(path: str) -> str:
    try:
        size = os.path.getsize(path)
    except OSError:
        return ""
    return f"{size / 1024:.0f} KB" if size < 1024 * 1024 else f"{size / 1024 / 1024:.1f} MB"


class DocxCleanApp:
    def __init__(self, root, settings=None):
        self.root = root
        self.settings = settings or Settings()
        # starea interfeței se declară aici, nu se creează „din mers”
        self.files = []             # documentele de procesat, în ordine
        self.file_path = None       # primul document (scanare / foaie de titlu)
        self._working = False       # o operație e în curs (curățare, verificare, titlu)
        self._scan_working = False
        self._cancel = threading.Event()
        self.last_output = None     # ultimul fișier salvat
        self._file_rows = []
        self._steps = PROGRESS_STEPS
        self._job = None            # "clean" sau "check" cât timp rulează
        self._results = []          # (idx, ok, rezultat) din lotul curent
        self._batch_q = queue.Queue()   # firul de lucru -> firul principal
        self._scan_q = queue.Queue()
        self._compare_q = queue.Queue()
        self._compare_working = False
        self._title_q = queue.Queue()
        self._update_q = queue.Queue()
        self._settings_window = None

        theme.use_accent(self.settings.get("accent"))
        theme.load_fonts(root)
        ctk.set_appearance_mode(self.settings.get("appearance"))
        ui_scale = self.settings.get("ui_scale")

        root.title(f"DocxClean MD {__version__}")
        root.minsize(500, 600)
        if isinstance(root, ctk.CTk):
            root.configure(fg_color=C["bg"])
            # fereastra nu iese din ecran nici la 150% pe un laptop cu 768 px;
            # geometria se dă înainte de scalare, ca s-o preia customtkinter
            scale = theme.window_scale(root, ui_scale)
            height = min(760, int((root.winfo_screenheight() - 80) / scale))
            root.geometry(f"560x{max(height, 600)}")
        theme.apply_scale(ui_scale)
        self.fonts = theme.Fonts()

        main = ctk.CTkFrame(root, fg_color=C["bg"], corner_radius=0)
        main.pack(fill="both", expand=True)
        self._build_header(main)
        self._build_mode_switch(main)
        self._build_drop_zone(main)
        self._build_file_list(main)
        self._build_actions(main)
        self._build_progress(main)
        self._build_result(main)
        self.set_mode(self.settings.get("mode"), save=False)
        theme.enable_keyboard(root)

        root.bind("<Control-o>", lambda e: self.browse())
        root.bind("<Control-O>", lambda e: self.browse())
        root.bind("<Control-comma>", lambda e: self.open_settings())
        root.bind("<Return>", self._on_enter)

    # ------------------------------------------------------------ construcție
    def _build_header(self, parent):
        head = ctk.CTkFrame(parent, fg_color="transparent")
        head.pack(fill="x", padx=PAD, pady=(PAD, 12))
        label(head, self.fonts, "DocxClean MD", kind="title").pack(side="left")
        label(head, self.fonts, f"v{__version__}", kind="small").pack(
            side="left", padx=(8, 0), pady=(6, 0))
        button(head, self.fonts, "Setări", self.open_settings, height=32, width=80).pack(
            side="right")
        # apare doar când pe GitHub e o versiune nouă (_poll_update)
        self.update_btn = button(head, self.fonts, "", lambda: None, kind="link")

    def _build_mode_switch(self, parent):
        self.mode_switch = ctk.CTkSegmentedButton(
            parent, values=list(MODES.values()), command=self._on_mode_label, height=34,
            font=self.fonts.body, corner_radius=RADIUS_PANEL - 2,
            fg_color=C["surface_alt"], selected_color=C["surface"],
            selected_hover_color=C["surface"], unselected_color=C["surface_alt"],
            unselected_hover_color=C["border"], text_color=C["text"],
            text_color_disabled=C["muted"])
        self.mode_switch.pack(fill="x", padx=PAD, pady=(0, 12))

    def _build_drop_zone(self, parent):
        # o singură indicație de adâncime: marginea; fundalul apare doar la hover
        self.drop_frame = ctk.CTkFrame(
            parent, height=132, corner_radius=RADIUS_PANEL, fg_color="transparent",
            border_width=1, border_color=C["border_ctrl"])
        self.drop_frame.pack(fill="x", padx=PAD, pady=(0, 12))
        self.drop_frame.pack_propagate(False)
        inner = ctk.CTkFrame(self.drop_frame, fg_color="transparent")
        inner.place(relx=0.5, rely=0.5, anchor="center")
        self.drop_title = label(inner, self.fonts, "Trage aici documentele", kind="h2")
        self.drop_title.configure(anchor="center")
        self.drop_title.pack()
        self.drop_sub = label(inner, self.fonts, FORMATS_TEXT["clean"], kind="small")
        self.drop_sub.configure(anchor="center")
        self.drop_sub.pack(pady=(2, 6))
        links = ctk.CTkFrame(inner, fg_color="transparent")
        links.pack()
        button(links, self.fonts, "Alege fișiere", self.browse, kind="link").pack(side="left")
        button(links, self.fonts, "Alege un folder", self.browse_folder, kind="link").pack(
            side="left", padx=(4, 0))

        for widget in (self.drop_frame, inner, self.drop_title, self.drop_sub):
            widget.bind("<Button-1>", lambda e: self.browse())
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self.on_drop)
        self.drop_frame.bind("<Enter>", lambda e: self.drop_frame.configure(
            fg_color=C["surface_alt"], border_color=C["accent"]))
        self.drop_frame.bind("<Leave>", lambda e: self.drop_frame.configure(
            fg_color="transparent", border_color=C["border_ctrl"]))

    def _build_file_list(self, parent):
        self.files_frame = ctk.CTkFrame(parent, fg_color="transparent")
        head = ctk.CTkFrame(self.files_frame, fg_color="transparent")
        head.pack(fill="x")
        self.files_title = label(head, self.fonts, "", kind="strong")
        self.files_title.pack(side="left")
        button(head, self.fonts, "Golește lista", self.clear_files, kind="link").pack(
            side="right")
        # cadru simplu, nu derulabil: înălțimea urmează rândurile afișate
        self.files_list = ctk.CTkFrame(self.files_frame, fg_color=C["surface"],
                                       corner_radius=RADIUS_PANEL)
        self.files_list.pack(fill="x", pady=(4, 0))

    def _build_actions(self, parent):
        self.actions = ctk.CTkFrame(parent, fg_color="transparent")
        self.actions.pack(fill="x", padx=PAD)
        summary = ctk.CTkFrame(self.actions, fg_color="transparent")
        summary.pack(fill="x", pady=(0, 8))
        self.summary_label = label(summary, self.fonts, "", kind="small", wraplength=420)
        self.summary_label.pack(side="left", fill="x", expand=True)
        self.summary_link = button(summary, self.fonts, "Schimbă", lambda: None, kind="link")
        self.summary_link.pack(side="right")

        self.clean_btn = button(self.actions, self.fonts, "Curăță documentele",
                                self.start_clean, kind="primary")
        self.check_btn = button(self.actions, self.fonts, "Găsește greșelile",
                                self.start_check, kind="primary")
        self.secondary = ctk.CTkFrame(self.actions, fg_color="transparent")
        self.secondary.grid_columnconfigure((0, 1), weight=1, uniform="sec")
        self.scan_btn = button(self.secondary, self.fonts, "Scanează urme AI", self.start_scan)
        self.scan_btn.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.title_btn = button(self.secondary, self.fonts, "Foaia de titlu",
                                self.open_title_dialog)
        self.title_btn.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        # comparările sunt acțiuni secundare ale modului Verificare
        self.compare_row = ctk.CTkFrame(self.actions, fg_color="transparent")
        self.compare_row.grid_columnconfigure((0, 1), weight=1, uniform="cmp")
        self.group_btn = button(self.compare_row, self.fonts, "Compară lucrările",
                                self.start_group_compare)
        self.group_btn.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.versions_btn = button(self.compare_row, self.fonts, "Compară două versiuni",
                                   self.start_versions_compare)
        self.versions_btn.grid(row=0, column=1, sticky="ew", padx=(4, 0))

    def _build_progress(self, parent):
        self.progress_frame = ctk.CTkFrame(parent, fg_color="transparent")
        top = ctk.CTkFrame(self.progress_frame, fg_color="transparent")
        top.pack(fill="x")
        self.progress_label = label(top, self.fonts, "")
        self.progress_label.pack(side="left", fill="x", expand=True)
        self.cancel_btn = button(top, self.fonts, "Anulează", self.cancel, kind="link")
        self.cancel_btn.pack(side="right")
        self.progress_bar = ctk.CTkProgressBar(
            self.progress_frame, height=6, corner_radius=3,
            fg_color=C["surface_alt"], progress_color=C["accent"])
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", pady=(4, 0))

    def _build_result(self, parent):
        self.result_box = ctk.CTkFrame(parent, fg_color="transparent")
        self.result_box.pack(fill="both", expand=True, padx=PAD, pady=(12, PAD))
        self.result_frame = self.result_box
        self.status = label(self.result_frame, self.fonts, "", wraplength=460)
        self.status.pack(fill="x")
        self.changes_label = label(self.result_frame, self.fonts, "", kind="small",
                                   wraplength=460)
        self.changes_label.pack(fill="x", pady=(4, 0))
        # probleme de conținut pe care programul nu le repară (compliance.py)
        self.issues_label = ctk.CTkLabel(self.result_frame, text="", font=self.fonts.small,
                                         text_color=C["warning"], justify="left", anchor="w",
                                         wraplength=460)
        self.issues_label.pack(fill="x", pady=(8, 0))
        self._result_links = ctk.CTkFrame(self.result_frame, fg_color="transparent")
        self._result_links.pack(fill="x", pady=(4, 0))
        self.open_doc_btn = button(self._result_links, self.fonts, "Deschide documentul",
                                   self.open_document, kind="link")
        self.open_btn = button(self._result_links, self.fonts, "Arată în folder",
                               self.open_result, kind="link")
        self.result_frame.bind("<Configure>", self._on_result_resize)

    # ------------------------------------------------------------ mod și setări
    def _on_mode_label(self, text):
        self.set_mode(next(k for k, v in MODES.items() if v == text))

    def set_mode(self, mode, save=True):
        mode = mode if mode in MODES else "clean"
        self.mode = mode
        self.mode_switch.set(MODES[mode])
        if save:
            self.settings.set("mode", mode)
        for widget in (self.clean_btn, self.check_btn, self.secondary, self.compare_row):
            widget.pack_forget()
        if mode == "clean":
            self.clean_btn.pack(fill="x")
            self.secondary.pack(fill="x", pady=(8, 0))
        else:
            self.check_btn.pack(fill="x")
            self.compare_row.pack(fill="x", pady=(8, 0))
        self.drop_sub.configure(text=FORMATS_TEXT[mode])
        self.on_settings_changed()
        if not self._working:
            self.set_status(self._ready_text())

    def on_settings_changed(self):
        """Rezumatul de deasupra butonului: ce se va întâmpla, fără să deschizi Setările."""
        if self.mode == "clean":
            clean = self.settings.get("clean")
            parts = []
            if clean["rm"]:
                profile = self.settings.profile()
                parts.append(f"Profil: {profile.name}")
                parts.append(f"{profile.font} {profile.size:g}, interlinie "
                             f"{profile.line_spacing:g}, margini "
                             + "/".join(f"{m:g}" for m in profile.margins))
            extra = (["curățare AI"] if clean["ai"] else []) + \
                (["PDF"] if clean["pdf"] and word_available() else [])
            if extra:
                parts.append("Plus " + " și ".join(extra))
            text = "\n".join(parts) if parts else "Nicio operație pornită"
            tab = "Formatare" if clean["rm"] else "Curățare"
        else:
            kinds = self.settings.get("finder", "kinds")
            names = [KINDS[k][0] for k in kinds]
            text = "Marchez: " + ", ".join(n[0].lower() + n[1:] for n in names)
            tab = "Verificare"
        self.summary_label.configure(text=text)
        self.summary_link.configure(command=lambda: self.open_settings(tab))
        # după schimbarea temei fundalul se redesenează: chenarul de focus îl urmează
        self.root.after(50, lambda: theme.enable_keyboard(self.root))
        self._refresh_buttons()

    def open_settings(self, tab="Aspect"):
        if self._settings_window and self._settings_window.dlg.winfo_exists():
            self._settings_window.dlg.lift()
            self._settings_window.tabs.set(tab)
            return self._settings_window
        self._settings_window = SettingsWindow(self, tab)
        return self._settings_window

    # ------------------------------------------------------------ stare UI
    def _on_result_resize(self, event):
        # event.width e în pixeli reali, wraplength e înmulțit încă o dată cu scalarea
        from customtkinter.windows.widgets.scaling import ScalingTracker
        width = max(240, int(event.width / ScalingTracker.get_widget_scaling(self.status)) - 24)
        for widget in (self.status, self.changes_label, self.issues_label):
            widget.configure(wraplength=width)

    def _ready_text(self):
        if not self.files:
            return "Alege documentele ca să începi."
        verb = "curățare" if self.mode == "clean" else "verificare"
        what = (os.path.basename(self.file_path) if len(self.files) == 1
                else f"{len(self.files)} documente")
        return f"Gata de {verb}: {what}"

    def _refresh_buttons(self):
        busy = self._working or self._scan_working or self._compare_working
        has_file = bool(self.files)
        ready = "normal" if has_file and not busy else "disabled"
        self.clean_btn.configure(state=ready)
        self.check_btn.configure(state=ready)
        single = "normal" if self.file_path and not busy else "disabled"
        self.scan_btn.configure(state=single)
        self.title_btn.configure(state=single)
        pair = len(self.files) >= 2 and not busy
        self.group_btn.configure(state="normal" if pair else "disabled")
        self.versions_btn.configure(
            state="normal" if pair and len(self.files) == 2 else "disabled")
        self.mode_switch.configure(state="disabled" if busy else "normal")
        has_out = bool(self.last_output and os.path.isfile(self.last_output))
        for btn in (self.open_doc_btn, self.open_btn):
            if has_out and not busy:
                btn.pack(side="left", padx=(0, 12))
            else:
                btn.pack_forget()

    def set_status(self, text, kind="normal", changes=None, issues=None):
        """kind: normal / success / warning / error. Starea se vede din text
        („Salvat”, „Eroare”), culoarea doar o întărește."""
        color = {"error": C["danger"], "warning": C["warning"],
                 "success": C["accent_text"]}.get(kind, C["text"])
        self.status.configure(text=text, text_color=color)
        self.changes_label.configure(text="\n".join(f"• {c}" for c in (changes or [])))
        if issues:
            listed = "\n".join(f"• {i['message']}" for i in issues[:MAX_ISSUES_SHOWN])
            more = len(issues) - MAX_ISSUES_SHOWN
            if more > 0:
                listed += f"\n• și încă {more}"
            self.issues_label.configure(text=f"De verificat manual ({len(issues)}):\n{listed}")
        else:
            self.issues_label.configure(text="")

    # ------------------------------------------------------------ fișiere
    def on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except tk.TclError:
            paths = [event.data.strip("{}")]
        self._add_paths([p.strip("{}").strip() for p in paths])

    def _add_paths(self, paths):
        accepted, skipped = expand_input_paths(paths, FILE_EXTS[self.mode])
        if accepted:
            self._set_files(accepted)
        elif not skipped:
            self.set_status("În folder nu sunt documente.", kind="warning")
        if skipped:
            self.set_status(f"{skipped} fișiere ignorate: formatul lor nu e suportat.",
                            kind="warning")

    def browse(self):
        if self._working:
            return
        exts = " ".join(f"*{e}" for e in sorted(FILE_EXTS[self.mode]))
        paths = filedialog.askopenfilenames(
            title="Alege documentele",
            filetypes=[("Documente", exts), ("Document Word", "*.docx")])
        if paths:
            self._set_files(list(paths))

    def browse_folder(self):
        if self._working:
            return
        folder = filedialog.askdirectory(title="Alege folderul cu documente")
        if folder:
            self._add_paths([folder])

    def _set_file(self, path: str):
        """Un singur document (folosit și de testele automate)."""
        self._set_files([path])

    def _set_files(self, paths):
        if self._working:
            return
        self.files = list(dict.fromkeys(paths))   # fără dubluri, ordinea păstrată
        self.file_path = self.files[0] if self.files else None
        self._render_files()
        self.set_status(self._ready_text())
        self._refresh_buttons()

    def clear_files(self):
        if self._working:
            return
        self._set_files([])

    def _render_files(self):
        for child in self.files_list.winfo_children():
            child.destroy()
        self._file_rows = []
        if not self.files:
            self.files_frame.pack_forget()
            self.drop_title.configure(text="Trage aici documentele")
            return
        self.files_title.configure(
            text="1 document" if len(self.files) == 1 else f"{len(self.files)} documente")
        self.drop_title.configure(text="Adaugă alte documente")
        shown = self.files[:MAX_VISIBLE_FILES]
        for i, path in enumerate(shown):
            frame = ctk.CTkFrame(self.files_list, fg_color="transparent")
            last = i == len(shown) - 1 and len(self.files) == len(shown)
            frame.pack(fill="x", padx=12, pady=(8 if i == 0 else 0, 8 if last else 0))
            label(frame, self.fonts, os.path.basename(path)).pack(side="left")
            state = label(frame, self.fonts, format_size(path), kind="small")
            state.configure(anchor="e")
            state.pack(side="right")
            self._file_rows.append({"frame": frame, "state": state, "path": path})
        more = len(self.files) - len(shown)
        if more:
            frame = ctk.CTkFrame(self.files_list, fg_color="transparent")
            frame.pack(fill="x", padx=12, pady=(0, 8))
            label(frame, self.fonts, f"și încă {more}", kind="small").pack(side="left")
        if not self.files_frame.winfo_ismapped():
            self.files_frame.pack(fill="x", padx=PAD, pady=(0, 12), after=self.drop_frame)

    def _set_row_state(self, idx, text, kind="normal"):
        if 0 <= idx < len(self._file_rows):
            color = {"error": C["danger"], "success": C["accent_text"]}.get(kind, C["muted"])
            self._file_rows[idx]["state"].configure(text=text, text_color=color)

    # ------------------------------------------------------------ loturi (comun)
    def _on_enter(self, _event=None):
        if self.files and not self._working and not self._scan_working:
            (self.start_clean if self.mode == "clean" else self.start_check)()

    def _start_batch(self, job_name, steps, job, busy_text):
        self._working = True
        self._job = job_name
        self._steps = steps
        self._results = []
        self._cancel.clear()
        self.set_status("")
        self.progress_label.configure(text=busy_text)
        self.progress_bar.set(0)
        self.progress_frame.pack(fill="x", padx=PAD, pady=(12, 0), before=self.result_box)
        self._refresh_buttons()
        batch.start_batch(self.files, job, self._batch_q, self._cancel)
        self.root.after(100, self._poll_batch)

    def cancel(self):
        self._cancel.set()
        self.progress_label.configure(text="Se anulează după pasul curent...")

    def _poll_batch(self):
        """Citește mesajele firului de lucru DOAR din firul principal."""
        try:
            while True:
                try:
                    msg = self._batch_q.get_nowait()
                except queue.Empty:
                    break
                self._handle_batch_msg(msg)
        except Exception:
            log.exception("Eroare la afișarea rezultatului")
            self._working = False
            self._refresh_buttons()
        if self._working:
            self.root.after(100, self._poll_batch)

    def _handle_batch_msg(self, msg):
        kind = msg[0]
        total = max(1, len(self.files))
        keys = [k for k, _ in self._steps]
        if kind == "progress":
            _, idx, key = msg
            step = keys.index(key) if key in keys else 0
            prefix = f"Documentul {idx + 1} din {total}. " if total > 1 else ""
            self.progress_label.configure(
                text=f"{prefix}Pasul {step + 1} din {len(self._steps)}: {self._steps[step][1]}")
            self.progress_bar.set((idx + (step + 1) / len(self._steps)) / total)
            self._set_row_state(idx, "în lucru")
        elif kind == "done":
            _, idx, ok, payload = msg
            self._results.append((idx, ok, payload))
            if not ok:
                self._set_row_state(idx, "eroare", "error")
            elif self._job == "clean":
                n_issues = len(payload[1].get("compliance") or [])
                self._set_row_state(idx, f"salvat, {n_issues} de verificat" if n_issues
                                    else "salvat", "success")
            else:
                self._set_row_state(idx, f"{payload['total']} marcate", "success")
        elif kind == "cancelled":
            self._set_row_state(msg[1], "anulat")
            self._results.append((msg[1], False, "Procesarea a fost anulată."))
        elif kind == "finished":
            self._working = False
            self.progress_frame.pack_forget()
            (self._finish_clean if self._job == "clean" else self._finish_check)()
            self._job = None
            self._refresh_buttons()

    # ------------------------------------------------------------ curățare
    def start_clean(self):
        if self._working:
            return
        if not self.files:
            self.set_status("Alege întâi documentele.", kind="warning")
            return
        clean = dict(self.settings.get("clean"))
        if not clean["ai"] and not clean["rm"]:
            self.set_status("Pornește cel puțin una dintre opțiuni în Setări, fila „Curățare”.",
                            kind="warning")
            return
        pdf = clean["pdf"] and word_available()
        profile = self.settings.profile()
        output = self.settings.output_options()
        # a.doc și a.odt în aceeași listă: rezultatul primește și extensia (a_doc_Curat.docx)
        stems = Counter(os.path.splitext(os.path.basename(p))[0].lower() for p in self.files)

        def job(path, progress):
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
        self._start_batch("clean", steps, job, "Se curăță...")

    def _finish_clean(self):
        outputs = [payload for _i, ok, payload in self._results if ok]
        errors = [(self.files[i] if i < len(self.files) else None, payload)
                  for i, ok, payload in self._results if not ok]
        if outputs:
            self.last_output = outputs[-1][0]
        where = "în folderul ales" if self.settings.get("output", "folder") else "lângă originale"
        if len(outputs) == 1 and not errors:
            out, stats = outputs[0]
            changes = summarize_changes(stats) or ["documentul era deja curat"]
            if not self.settings.get("clean", "rm"):
                changes.append("formatarea academică nu a fost aplicată (oprită în Setări)")
            if stats.get("pdf_error"):
                changes.append(stats["pdf_error"])
            self.set_status(f"Salvat: {os.path.basename(out)}", kind="success",
                            changes=changes, issues=stats.get("compliance"))
            if self.settings.get("output", "open_after"):
                self.open_document()
        elif outputs:
            self.set_status(self._batch_clean_text(outputs, errors, where),
                            kind="warning" if errors else "success",
                            changes=self._batch_clean_lines(outputs, errors))
        else:
            message = errors[0][1] if errors else "Nu s-a salvat nimic."
            self.set_status(message, kind="error")
            if errors and errors[0][0] is not None:
                # mesajul complet și într-un dialog: eticheta nu se poate copia
                messagebox.showerror("DocxClean MD", message)

    def _batch_clean_text(self, outputs, errors, where):
        manual = sum(1 for _o, stats in outputs if stats.get("compliance"))
        text = (f"Salvate {len(outputs)} documente, {where}." if not errors else
                f"Salvate {len(outputs)} din {len(self.files)} documente, {where}.")
        if manual:
            text += (" Un document are" if manual == 1 else f" {manual} documente au") + \
                " ceva de verificat manual."
        return text

    @staticmethod
    def _batch_clean_lines(outputs, errors):
        """Câte un rând pe document: întâi erorile, apoi cele cu verificare
        manuală (cele mai multe probleme sus), apoi cele fără probleme."""
        lines = [f"{os.path.basename(path or '')}: {msg}" for path, msg in errors]
        ranked = sorted(outputs, key=lambda o: -len(o[1].get("compliance") or []))
        for out, stats in ranked:
            issues = len(stats.get("compliance") or [])
            what = (f"{issues} de lucruri de verificat manual" if issues >= 20 else
                    f"{issues} lucruri de verificat manual" if issues > 1 else
                    "un lucru de verificat manual" if issues == 1 else "fără probleme")
            lines.append(f"{os.path.basename(out)}: {what}")
        if len(lines) > MAX_ISSUES_SHOWN:
            more = len(lines) - MAX_ISSUES_SHOWN
            lines = lines[:MAX_ISSUES_SHOWN] + [f"și încă {more}"]
        return lines

    # ------------------------------------------------------------ Mistake-Finder
    def start_check(self):
        if self._working or self._scan_working or not self.files:
            return
        kinds = list(self.settings.get("finder", "kinds"))
        out_dir = self.settings.get("output", "folder")

        def job(path, progress):
            progress("check")
            return check_file(path, kinds=kinds, out_dir=out_dir)

        self._start_batch("check", CHECK_STEPS, job, "Se verifică...")

    def _finish_check(self):
        done = [(self.files[i], r) for i, ok, r in self._results if ok]
        errors = [(self.files[i] if i < len(self.files) else "", r)
                  for i, ok, r in self._results if not ok]
        if not done:
            self.set_status(errors[0][1] if errors else "Nimic de verificat.", kind="error")
            return
        self.last_output = done[-1][1]["docx_path"]
        lines = [f"{os.path.basename(p)}: {verdict_line(r)}" for p, r in done]
        lines += [f"{os.path.basename(p)}: {msg}" for p, msg in errors if p]
        if len(done) == 1 and not errors:
            os.startfile(done[0][1]["html_path"])   # raportul se deschide în browser
            text = (f"{verdict_line(done[0][1])}. Raportul s-a deschis în browser; "
                    "copia cu comentarii e _Verificare.docx.")
        else:
            folder = self.settings.get("output", "folder") or os.path.dirname(done[0][0])
            summary = write_batch_summary(done + errors, folder)
            os.startfile(summary)
            text = (f"Am verificat {len(done)} documente. Rezumatul s-a deschis în browser; "
                    "lângă fiecare document sunt _Verificare.html și _Verificare.docx.")
        self.set_status(text, kind="warning" if errors else "success", changes=lines)

    # ------------------------------------------------------------ comparări
    def _start_compare(self, busy_text, work):
        """Comparările rulează pe un fir separat; rezultatul vine prin coadă."""
        self._compare_working = True
        self._refresh_buttons()
        self.set_status(busy_text)

        def worker():
            try:
                self._compare_q.put((True, work()))
            except Exception as e:
                log.exception("Compararea a eșuat")
                self._compare_q.put((False, batch.friendly_error(e)))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(100, self._poll_compare)

    def _poll_compare(self):
        try:
            ok, payload = self._compare_q.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_compare)
            return
        self._compare_working = False
        self._refresh_buttons()
        if not ok:
            self.set_status(str(payload), kind="error")
            return
        text, lines, open_path, kind = payload
        if open_path:
            os.startfile(open_path)
        self.set_status(text, kind=kind, changes=lines)

    def start_group_compare(self):
        if len(self.files) < 2 or self._working or self._compare_working:
            return
        paths = list(self.files)
        folder = self.settings.get("output", "folder") or os.path.dirname(paths[0])

        def work():
            path, result = write_group_report(paths, folder)
            # în fereastră doar perechile care contează; toate sunt în raport
            shown = [p for p in result["pairs"] if p["share"] >= MIN_SHOWN]
            high = sum(p["share"] >= HIGH_SHARE for p in shown)
            lines = [f"{os.path.basename(p['a']['path'])} și "
                     f"{os.path.basename(p['b']['path'])}: {p['share']}% comun"
                     for p in shown[:MAX_ISSUES_SHOWN]]
            lines += [f"{os.path.basename(f)}: {msg}" for f, msg in result["errors"]]
            found = ("nicio pereche cu multe părți comune" if not high else
                     "o pereche are multe părți comune" if high == 1 else
                     f"{high} perechi au multe părți comune")
            text = (f"Am comparat {len(result['docs'])} lucrări: {found}. "
                    "Raportul s-a deschis în browser.")
            return text, lines, path, "warning" if result["errors"] else "success"

        self._start_compare(f"Se compară {len(paths)} lucrări...", work)

    def start_versions_compare(self):
        if len(self.files) != 2 or self._working or self._compare_working:
            return
        # versiunea veche e fișierul modificat mai demult
        old, new = sorted(self.files, key=os.path.getmtime)
        out_dir = self.settings.get("output", "folder")

        def work():
            r = compare_versions(old, new, out_dir)
            self.last_output = r["path"]
            text = (f"Salvat: {os.path.basename(r['path'])}. Modificările se văd în Word ca "
                    "revizii (Revizuire > Urmărire modificări).")
            lines = [f"versiunea veche: {os.path.basename(old)}, "
                     f"cea nouă: {os.path.basename(new)}",
                     f"{r['paragraphs']} paragrafe schimbate, {r['inserted']} cuvinte adăugate, "
                     f"{r['deleted']} șterse"]
            return text, lines, None, "success"

        self._start_compare("Se compară versiunile...", work)

    # ------------------------------------------------------------ scanare AI
    def start_scan(self):
        if self._scan_working or self._working or not self.file_path:
            return
        self._scan_working = True
        self.scan_btn.configure(text="Se scanează...")
        self._refresh_buttons()
        self.set_status(f"Se scanează {os.path.basename(self.file_path)}...")
        threading.Thread(target=self._scan_worker, args=(self.file_path,),
                         daemon=True).start()
        self.root.after(100, self._poll_scan)

    def _scan_worker(self, path):
        # niciodată apeluri Tk de aici: rezultatul vine prin coadă (_poll_scan)
        try:
            report = scan_ai_traces(path)
            try:
                text = format_ai_scan_report(report)
            except Exception:
                log.exception("Formatarea raportului a eșuat")
                text = str(report)
            self._scan_q.put((True, report, text))
        except Exception as e:
            log.exception("Scanarea a eșuat: %s", path)
            self._scan_q.put((False, batch.friendly_error(e), ""))

    def _poll_scan(self):
        try:
            ok, payload, text = self._scan_q.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_scan)
            return
        self._scan_working = False
        self.scan_btn.configure(text="Scanează urme AI")
        self._refresh_buttons()
        if not ok:
            self.set_status(str(payload), kind="error")
            return
        report = payload if isinstance(payload, dict) else {}
        title, _color = dialogs.verdict(report)
        self.set_status(f"Scanare: {title.lower()}. Raportul e deschis în fereastra nouă.")
        self.open_scan_dialog(report, text)

    def open_scan_dialog(self, report, report_text):
        return dialogs.open_scan_dialog(self, report, report_text)

    # ------------------------------------------------------------ foaia de titlu
    def open_title_dialog(self):
        if not self.file_path or self._working:
            return None
        return dialogs.open_title_dialog(self)

    def generate_title(self, fields: dict, replace: bool = False):
        """Inserează foaia de titlu în documentul selectat (rezultat *_Curat.docx).

        Deschiderea și salvarea rulează în fir separat. Dacă documentul are deja
        foaie de titlu, firul se oprește fără modificări și întrebarea
        „O înlocuiesc?” se pune din firul principal."""
        if self._working:
            return
        path = self.file_path
        output = self.settings.output_options()
        self._working = True
        self._refresh_buttons()
        self.set_status("Se inserează foaia de titlu...")

        def _title_worker():
            try:
                out, action = apply_title_page(path, fields, replace_if_exists=replace,
                                               output=output)
                self._title_q.put((True, out, action))
            except Exception as e:
                log.exception("Generarea foii de titlu a eșuat: %s", path)
                self._title_q.put((False, batch.friendly_error(e), None))

        threading.Thread(target=_title_worker, daemon=True).start()
        self.root.after(100, lambda: self._poll_title(fields))

    def _poll_title(self, fields: dict):
        try:
            ok, out, action = self._title_q.get_nowait()
        except queue.Empty:
            self.root.after(100, lambda: self._poll_title(fields))
            return
        self._working = False
        self._refresh_buttons()
        if not ok:
            self.set_status(out, kind="error")
            return
        if action == "exists":
            if messagebox.askyesno(
                    "DocxClean MD",
                    "Documentul are deja o foaie de titlu.\nO înlocuiesc cu cea nouă?"):
                self.generate_title(fields, replace=True)
            else:
                self.set_status("Foaia de titlu nu a fost schimbată.")
            return
        verb = "înlocuită" if action == "replaced" else "adăugată"
        # fișierul rezultat devine documentul selectat, gata de curățare
        self.last_output = out
        self._set_file(out)
        self.set_status(f"Foaia de titlu {verb}: {os.path.basename(out)}", kind="success",
                        changes=["documentul cu foaia de titlu e selectat pentru curățare"])
        self._refresh_buttons()

    # ------------------------------------------------------------ actualizări
    def start_update_check(self):
        """Pornită din main(), nu din constructor: testele creează fereastra fără rețea."""
        if not self.settings.get("check_updates"):
            return
        threading.Thread(target=lambda: self._update_q.put(newer_release()),
                         daemon=True).start()
        self.root.after(500, self._poll_update)

    def _poll_update(self):
        try:
            found = self._update_q.get_nowait()
        except queue.Empty:
            self.root.after(500, self._poll_update)
            return
        if not found:
            return
        version, url = found
        self.update_btn.configure(text=f"Versiune nouă: {version}",
                                  command=lambda: webbrowser.open(url))
        self.update_btn.pack(side="right", padx=(0, 8))

    # ------------------------------------------------------------ rezultat
    def open_document(self):
        path = self.last_output
        if path and os.path.isfile(path):
            os.startfile(path)  # deschide în Word (aplicația implicită pentru .docx)

    def open_result(self):
        path = self.last_output
        if path and os.path.isfile(path):
            # listă de argumente: fără interpretarea ghilimelelor din nume de fișier
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
