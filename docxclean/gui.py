"""Interfața grafică (customtkinter + tkinterdnd2).

Fluxul are un singur drum principal: utilizatorul trage unul sau mai multe
.docx în fereastră și apasă „Curăță documentul”. Opțiunile rare stau în
„Setări avansate”, scanarea AI și foaia de titlu sunt acțiuni secundare.
"""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from tkinter import filedialog, messagebox

import customtkinter as ctk
from tkinterdnd2 import DND_FILES, TkinterDnD

from .ai_traces import format_ai_scan_report, scan_ai_traces
from .config import (
    _PRESET_BY_ID,
    DEFAULT_PRESET_ID,
    MARGIN_PRESETS,
    PROJECT_DIR,
    TITLE_FIELDS,
    __version__,
    load_config,
    log,
    log_file_path,
    save_config,
    setup_logging,
)
from .mistake_finder import check_file
from .pdf_export import export_pdf, word_available
from .pipeline import (
    PROGRESS_STEPS,
    OperationCancelled,
    expand_docx_paths,
    process_document_with_stats,
)
from .summary import summarize_changes
from .title_page import apply_title_page, title_page_lines
from .updates import newer_release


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


# ---------------------------------------------------------------------------
# Tokeni de design: (temă luminoasă, temă întunecată). Contrast verificat
# după WCAG AA: textul ≥ 4.5:1 pe fundal, marginile controalelor ≥ 3:1.
# Nicio culoare în afara acestui dicționar.
# ---------------------------------------------------------------------------

C = {
    "bg":           ("#f6f7f5", "#161917"),
    "surface":      ("#fcfcfb", "#202421"),
    "surface_alt":  ("#e9ece8", "#2a2f2b"),   # hover pe zona de drop, rânduri
    "border":       ("#c9cec9", "#4a514c"),   # linii decorative
    "border_ctrl":  ("#7f8781", "#6f7771"),   # marginea câmpurilor (≥ 3:1)
    "text":         ("#1b1f1c", "#e9ece9"),
    "muted":        ("#535b55", "#a4aca6"),
    "accent":       ("#15803d", "#22c55e"),
    "accent_hover": ("#166534", "#16a34a"),
    "accent_text":  ("#15803d", "#4ade80"),   # accent folosit ca text/link
    "on_accent":    ("#fcfcfb", "#0c1a11"),
    "danger":       ("#b42318", "#f97066"),
    "warning":      ("#8a5300", "#fac515"),
}

FONT_FAMILY = "Segoe UI"   # există pe orice Windows, are ș ț și chirilice
RADIUS_CTRL = 6            # butoane, câmpuri
RADIUS_PANEL = 10          # zona de drop, panouri
PAD = 16                   # marginea ferestrei; spațiile urmează scala 4/8/12/16/24

# nivelul de risc al scanării: cod verdict -> (titlu, culoare)
_VERDICT_LEVELS = {
    "confirmed_programmatic": ("Risc ridicat", "danger"),
    "likely_programmatic":    ("Risc ridicat", "danger"),
    "suspect_programmatic":   ("Risc mediu", "warning"),
    "weak_fingerprint":       ("Risc scăzut", "muted"),
    "none":                   ("Nicio amprentă de generator", "accent_text"),
}

_MAX_ISSUES_SHOWN = 6   # restul problemelor: „și încă N”

_APPEARANCE = [("system", "Ca sistemul"), ("light", "Luminoasă"), ("dark", "Întunecată")]


class DndCTk(ctk.CTk, TkinterDnD.DnDWrapper):
    """Fereastră CTk cu drag & drop. Fiind CTk (nu tk.Tk simplu), scalarea
    DPI o face customtkinter singur, fără calcule manuale de înălțime."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.TkdndVersion = TkinterDnD._require(self)


def friendly_error(exc: Exception) -> str:
    """Mesaj pentru utilizator: ce s-a întâmplat și ce să facă.
    Detaliile tehnice ajung doar în jurnal."""
    if isinstance(exc, PermissionError):
        return ("Documentul e deschis în Word sau e protejat la scriere. "
                "Închide-l și încearcă din nou.")
    if isinstance(exc, ValueError):
        return str(exc)   # mesajele din pipeline sunt deja scrise pentru om
    return ("Nu am putut procesa documentul. "
            f"Detaliile tehnice sunt în jurnal: {log_file_path()}")


def _format_size(path: str) -> str:
    try:
        size = os.path.getsize(path)
    except OSError:
        return ""
    return f"{size / 1024:.0f} KB" if size < 1024 * 1024 else f"{size / 1024 / 1024:.1f} MB"


class DocxCleanApp:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()   # setări persistente (JSON)
        # starea interfeței se declară aici, nu se creează „din mers” cu getattr
        self.files = []             # documentele de procesat, în ordine
        self.file_path = None       # primul document (scanare / foaie de titlu)
        self._working = False       # curățare / foaie de titlu în curs
        self._scan_working = False
        self._cancel = threading.Event()
        self.last_output = None     # ultimul fișier salvat
        self._last_scan_report = None
        self._last_scan_text = ""
        self._file_rows = []
        self._steps = PROGRESS_STEPS
        self._advanced_open = False
        self._result_q = queue.Queue()  # firul de lucru -> firul principal (fără apeluri Tk din fir)
        self._scan_q = queue.Queue()
        self._title_q = queue.Queue()
        self._check_q = queue.Queue()
        self._update_q = queue.Queue()
        self._check_working = False

        ctk.set_appearance_mode(self.cfg.get("appearance", "system"))

        self.f_title = ctk.CTkFont(family=FONT_FAMILY, size=20, weight="bold")
        self.f_h2 = ctk.CTkFont(family=FONT_FAMILY, size=15, weight="bold")
        self.f_body = ctk.CTkFont(family=FONT_FAMILY, size=13)
        self.f_body_bold = ctk.CTkFont(family=FONT_FAMILY, size=13, weight="bold")
        self.f_small = ctk.CTkFont(family=FONT_FAMILY, size=12)

        root.title(f"DocxClean MD {__version__}")
        root.minsize(460, 560)
        if isinstance(root, ctk.CTk):
            root.configure(fg_color=C["bg"])
            root.geometry("520x700")

        main = ctk.CTkFrame(root, fg_color=C["bg"], corner_radius=0)
        main.pack(fill="both", expand=True)
        self._main_frame = main

        self._build_header(main)
        self._build_drop_zone(main)
        self._build_file_list(main)
        self._build_options(main)
        self._build_actions(main)
        self._build_progress(main)
        self._build_result(main)
        self._sync_switch_states()
        self._refresh_buttons()

        root.bind("<Control-o>", lambda e: self.browse())
        root.bind("<Control-O>", lambda e: self.browse())
        root.bind("<Return>", self._on_enter)

    # ------------------------------------------------------------ construcție
    def _button(self, parent, text, command, kind="secondary", **kw):
        """Ierarhia butoanelor: unul principal (accent), secundare (contur),
        terțiare (doar text, ca un link)."""
        if kind == "primary":
            style = dict(fg_color=C["accent"], hover_color=C["accent_hover"],
                         text_color=C["on_accent"], font=self.f_body_bold, height=42)
        elif kind == "link":
            style = dict(fg_color="transparent", hover_color=C["surface_alt"],
                         text_color=C["accent_text"], font=self.f_body, height=28,
                         width=60)
        else:
            style = dict(fg_color="transparent", hover_color=C["surface_alt"],
                         text_color=C["text"], border_width=1,
                         border_color=C["border_ctrl"], font=self.f_body, height=36)
        style.update(kw)
        return ctk.CTkButton(parent, text=text, command=command,
                             corner_radius=RADIUS_CTRL, **style)

    def _build_header(self, parent):
        head = ctk.CTkFrame(parent, fg_color="transparent")
        head.pack(fill="x", padx=PAD, pady=(PAD, 8))
        ctk.CTkLabel(head, text="DocxClean MD", font=self.f_title,
                     text_color=C["text"]).pack(side="left")
        ctk.CTkLabel(head, text=f"v{__version__}", font=self.f_small,
                     text_color=C["muted"]).pack(side="left", padx=(8, 0), pady=(6, 0))
        # apare doar când pe GitHub e o versiune nouă (_poll_update)
        self.update_btn = self._button(head, "", lambda: None, kind="link")

    def _build_drop_zone(self, parent):
        self.drop_frame = ctk.CTkFrame(
            parent, height=120, corner_radius=RADIUS_PANEL, fg_color=C["surface"],
            border_width=1, border_color=C["border_ctrl"])
        self.drop_frame.pack(fill="x", padx=PAD, pady=(0, 12))
        self.drop_frame.pack_propagate(False)
        inner = ctk.CTkFrame(self.drop_frame, fg_color="transparent")
        inner.place(relx=0.5, rely=0.5, anchor="center")
        self.drop_title = ctk.CTkLabel(inner, text="Trage aici documentele .docx",
                                       font=self.f_h2, text_color=C["text"])
        self.drop_title.pack()
        self.drop_sub = ctk.CTkLabel(inner, text="sau un folder întreg; clic pentru a alege (Ctrl+O)",
                                     font=self.f_small, text_color=C["muted"])
        self.drop_sub.pack(pady=(2, 0))

        for widget in (self.drop_frame, inner, self.drop_title, self.drop_sub):
            widget.bind("<Button-1>", lambda e: self.browse())
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self.on_drop)
        # hover: fundalul se schimbă, nu doar marginea (vizibil și fără culoare)
        self.drop_frame.bind("<Enter>", lambda e: self.drop_frame.configure(
            fg_color=C["surface_alt"], border_color=C["accent"]))
        self.drop_frame.bind("<Leave>", lambda e: self.drop_frame.configure(
            fg_color=C["surface"], border_color=C["border_ctrl"]))
        self._button(parent, "Alege un folder", self.browse_folder, kind="link").pack(
            anchor="e", padx=PAD, pady=(0, 4))

    def _build_file_list(self, parent):
        self.files_frame = ctk.CTkFrame(parent, fg_color="transparent")
        head = ctk.CTkFrame(self.files_frame, fg_color="transparent")
        head.pack(fill="x")
        self.files_title = ctk.CTkLabel(head, text="", font=self.f_body_bold,
                                        text_color=C["text"])
        self.files_title.pack(side="left")
        self._button(head, "Golește lista", self.clear_files, kind="link").pack(side="right")
        self.files_list = ctk.CTkScrollableFrame(
            self.files_frame, height=72, fg_color=C["surface"], corner_radius=RADIUS_PANEL,
            border_width=1, border_color=C["border"])
        self.files_list.pack(fill="x", pady=(4, 0))
        # se afișează doar după alegerea fișierelor (_render_files)

    def _build_options(self, parent):
        self.options_frame = ctk.CTkFrame(parent, fg_color="transparent")
        self.options_frame.pack(fill="x", padx=PAD, pady=(0, 8))

        # --- Margini (A4): presetul se vede mereu, e singura alegere uzuală.
        # Valori în mm: stânga/dreapta/sus/jos. Implicit Colegiul Tehnic
        # Feroviar (30/10/20/20), sursa: «Model Raport proiect», CTF Bălți.
        row = ctk.CTkFrame(self.options_frame, fg_color="transparent")
        row.pack(fill="x")
        ctk.CTkLabel(row, text="Margini pagină", font=self.f_body,
                     text_color=C["text"]).pack(side="left")
        self.preset_var = tk.StringVar(
            value=self.cfg.get("margin_preset", DEFAULT_PRESET_ID))
        if self.preset_var.get() not in _PRESET_BY_ID:
            self.preset_var.set(DEFAULT_PRESET_ID)
        labels = [label for _pid, label, *_ in MARGIN_PRESETS]
        self.preset_menu = ctk.CTkOptionMenu(
            row, values=labels, command=self._on_preset_label, width=290,
            font=self.f_body, dropdown_font=self.f_body, corner_radius=RADIUS_CTRL,
            fg_color=C["surface_alt"], button_color=C["surface_alt"],
            button_hover_color=C["border"], text_color=C["text"],
            dropdown_fg_color=C["surface"], dropdown_text_color=C["text"],
            dropdown_hover_color=C["surface_alt"])
        self.preset_menu.pack(side="right")
        # testele și configul schimbă direct preset_var: meniul îl urmează
        self.preset_var.trace_add("write", lambda *_: self._show_preset())
        self._show_preset()

        self.adv_toggle = self._button(self.options_frame, "Setări avansate  ▸",
                                       self.toggle_advanced, kind="link")
        self.adv_toggle.pack(anchor="w", pady=(8, 0))

        adv = ctk.CTkFrame(self.options_frame, fg_color=C["surface"],
                           corner_radius=RADIUS_PANEL, border_width=1,
                           border_color=C["border"])
        self.adv_frame = adv   # ascuns până la deschidere

        def switch(text, command=None):
            sw = ctk.CTkSwitch(adv, text=text, onvalue=1, offvalue=0, command=command,
                               font=self.f_body, text_color=C["text"],
                               progress_color=C["accent"], button_color=C["surface"],
                               button_hover_color=C["surface_alt"],
                               fg_color=C["border_ctrl"])
            sw.pack(anchor="w", padx=12, pady=(10, 0))
            return sw

        self.sw_ai = switch("Curăță urmele AI și XML", self._sync_switch_states)
        self.sw_ai.select()
        # Curățare profundă AI: invizibile Unicode, text ascuns în XML,
        # revizii acceptate, linkuri utm AI, proprietăți custom AI (implicit ON,
        # memorată în config). Legitimi: emoji ZWJ, bidi RTL, alb pe fond colorat.
        self.sw_deep = switch("Șterge și textul invizibil/ascuns și reviziile")
        if self.cfg.get("deep_ai", True):
            self.sw_deep.select()
        self.sw_rm = switch("Aplică standardul academic RM", self._sync_switch_states)
        self.sw_rm.select()
        self.sw_toc = switch("Inserează cuprins automat")
        self.sw_toc.select()
        # PDF doar prin Word instalat: el calculează cuprinsul și paginile
        self._has_word = word_available()
        self.sw_pdf = switch("Salvează și PDF (prin Microsoft Word)"
                             if self._has_word else "Salvează și PDF (necesită Microsoft Word)")
        if self._has_word and self.cfg.get("export_pdf", False):
            self.sw_pdf.select()
        if not self._has_word:
            self.sw_pdf.configure(state="disabled")
        self.sw_updates = switch("Verifică la pornire dacă e o versiune nouă",
                                 self._on_updates_switch)
        if self.cfg.get("check_updates", True):
            self.sw_updates.select()

        # Antet pagină: gol = se păstrează antetul existent (doar formatat)
        ctk.CTkLabel(adv, text="Text în antetul paginii", font=self.f_small,
                     text_color=C["muted"]).pack(anchor="w", padx=12, pady=(12, 2))
        self.header_entry = ctk.CTkEntry(
            adv, height=32, border_width=1, border_color=C["border_ctrl"],
            fg_color=C["bg"], text_color=C["text"], font=self.f_body,
            corner_radius=RADIUS_CTRL,
            placeholder_text="Gol = păstrează antetul existent",
            placeholder_text_color=C["muted"])
        _hdr_saved = self.cfg.get("header_text", "")
        if _hdr_saved:
            self.header_entry.insert(0, str(_hdr_saved))
        self.header_entry.pack(fill="x", padx=12)

        theme_row = ctk.CTkFrame(adv, fg_color="transparent")
        theme_row.pack(fill="x", padx=12, pady=(12, 12))
        ctk.CTkLabel(theme_row, text="Tema interfeței", font=self.f_small,
                     text_color=C["muted"]).pack(side="left")
        current = self.cfg.get("appearance", "system")
        self.theme_menu = ctk.CTkOptionMenu(
            theme_row, values=[label for _k, label in _APPEARANCE],
            command=self._on_theme, width=150, font=self.f_body,
            corner_radius=RADIUS_CTRL, fg_color=C["surface_alt"],
            button_color=C["surface_alt"], button_hover_color=C["border"],
            text_color=C["text"], dropdown_fg_color=C["surface"],
            dropdown_text_color=C["text"], dropdown_hover_color=C["surface_alt"])
        self.theme_menu.set(dict(_APPEARANCE).get(current, "Ca sistemul"))
        self.theme_menu.pack(side="right")

    def _build_actions(self, parent):
        actions = ctk.CTkFrame(parent, fg_color="transparent")
        actions.pack(fill="x", padx=PAD, pady=(4, 0))
        self.clean_btn = self._button(actions, "Curăță documentul", self.start_clean,
                                      kind="primary")
        self.clean_btn.pack(fill="x")
        secondary = ctk.CTkFrame(actions, fg_color="transparent")
        secondary.pack(fill="x", pady=(8, 0))
        secondary.grid_columnconfigure((0, 1), weight=1, uniform="sec")
        self.scan_btn = self._button(secondary, "Scanează urme AI", self.start_scan)
        self.scan_btn.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.title_btn = self._button(secondary, "Foaia de titlu", self.open_title_dialog)
        self.title_btn.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        self.check_btn = self._button(secondary, "Găsește greșelile (Mistake-Finder)",
                                      self.start_check)
        self.check_btn.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))

    def _build_progress(self, parent):
        self.progress_frame = ctk.CTkFrame(parent, fg_color="transparent")
        top = ctk.CTkFrame(self.progress_frame, fg_color="transparent")
        top.pack(fill="x")
        self.progress_label = ctk.CTkLabel(top, text="", font=self.f_body,
                                           text_color=C["text"], anchor="w")
        self.progress_label.pack(side="left", fill="x", expand=True)
        self.cancel_btn = self._button(top, "Anulează", self.cancel, kind="link")
        self.cancel_btn.pack(side="right")
        self.progress_bar = ctk.CTkProgressBar(
            self.progress_frame, height=6, corner_radius=3,
            fg_color=C["surface_alt"], progress_color=C["accent"])
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", pady=(4, 0))

    def _build_result(self, parent):
        self.result_frame = ctk.CTkFrame(parent, fg_color="transparent")
        self.result_frame.pack(fill="both", expand=True, padx=PAD, pady=(12, PAD))
        self.status = ctk.CTkLabel(self.result_frame, text="Alege un document .docx ca să începi.",
                                   font=self.f_body_bold, text_color=C["text"],
                                   justify="left", anchor="w", wraplength=440)
        self.status.pack(fill="x")
        self.changes_label = ctk.CTkLabel(self.result_frame, text="", font=self.f_small,
                                          text_color=C["muted"], justify="left",
                                          anchor="w", wraplength=440)
        self.changes_label.pack(fill="x", pady=(4, 0))
        # probleme de conținut pe care programul nu le repară (compliance.py)
        self.issues_label = ctk.CTkLabel(self.result_frame, text="", font=self.f_small,
                                         text_color=C["warning"], justify="left",
                                         anchor="w", wraplength=440)
        self.issues_label.pack(fill="x", pady=(8, 0))
        links = ctk.CTkFrame(self.result_frame, fg_color="transparent")
        links.pack(fill="x", pady=(4, 0))
        self.open_doc_btn = self._button(links, "Deschide documentul", self.open_document,
                                         kind="link")
        self.open_btn = self._button(links, "Arată în folder", self.open_result, kind="link")
        self._result_links = links
        # wraplength urmează lățimea ferestrei (fereastra se poate redimensiona)
        self.result_frame.bind("<Configure>", self._on_result_resize)

    # ------------------------------------------------------------ stare UI
    def _on_result_resize(self, event):
        width = max(240, event.width - 8)
        self.status.configure(wraplength=width)
        self.changes_label.configure(wraplength=width)
        self.issues_label.configure(wraplength=width)

    def _refresh_buttons(self):
        busy = self._working or self._scan_working or self._check_working
        has_file = bool(self.files)
        self.clean_btn.configure(state="normal" if has_file and not busy else "disabled")
        self.check_btn.configure(state="normal" if has_file and not busy else "disabled")
        single = "normal" if self.file_path and not busy else "disabled"
        self.scan_btn.configure(state=single)
        self.title_btn.configure(state=single)
        has_out = bool(self.last_output and os.path.isfile(self.last_output))
        for btn in (self.open_doc_btn, self.open_btn):
            if has_out and not busy:
                btn.pack(side="left", padx=(0, 12))
            else:
                btn.pack_forget()

    def _sync_switch_states(self):
        """Opțiunile dependente se dezactivează odată cu comutatorul lor:
        cuprinsul, marginile și antetul se aplică doar în standardul RM, iar
        curățarea profundă doar împreună cu curățarea AI."""
        rm_state = "normal" if self.sw_rm.get() else "disabled"
        self.sw_toc.configure(state=rm_state)
        self.preset_menu.configure(state=rm_state)
        self.header_entry.configure(state=rm_state)
        self.sw_deep.configure(state="normal" if self.sw_ai.get() else "disabled")

    def toggle_advanced(self):
        self._advanced_open = not self._advanced_open
        if self._advanced_open:
            self.adv_frame.pack(fill="x", pady=(4, 0))
            self.adv_toggle.configure(text="Setări avansate  ▾")
        else:
            self.adv_frame.pack_forget()
            self.adv_toggle.configure(text="Setări avansate  ▸")

    def set_status(self, text, kind="normal", changes=None, issues=None):
        """kind: normal / success / warning / error. Starea se vede din text
        („Salvat”, „Eroare”), culoarea doar o întărește."""
        color = {"error": C["danger"], "warning": C["warning"],
                 "success": C["accent_text"]}.get(kind, C["text"])
        self.status.configure(text=text, text_color=color)
        self.changes_label.configure(text="\n".join(f"• {c}" for c in (changes or [])))
        if issues:
            listed = "\n".join(f"• {i['message']}" for i in issues[:_MAX_ISSUES_SHOWN])
            more = len(issues) - _MAX_ISSUES_SHOWN
            if more > 0:
                listed += f"\n• și încă {more}"
            self.issues_label.configure(text=f"De verificat manual ({len(issues)}):\n{listed}")
        else:
            self.issues_label.configure(text="")

    # ------------------------------------------------------------ preseturi / temă
    def _show_preset(self):
        preset = _PRESET_BY_ID.get(self.preset_var.get(), _PRESET_BY_ID[DEFAULT_PRESET_ID])
        self.preset_menu.set(preset[1])

    def _on_preset_label(self, label):
        for pid, plabel, *_ in MARGIN_PRESETS:
            if plabel == label:
                self.preset_var.set(pid)
        self._on_preset_change()

    def _on_preset_change(self):
        self.cfg["margin_preset"] = self.preset_var.get()
        save_config(self.cfg)

    def _on_theme(self, label):
        mode = next((k for k, lbl in _APPEARANCE if lbl == label), "system")
        ctk.set_appearance_mode(mode)
        self.cfg["appearance"] = mode
        save_config(self.cfg)

    # ------------------------------------------------------------ fișiere
    def on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except Exception:
            paths = [event.data.strip("{}")]
        accepted, skipped = expand_docx_paths([p.strip("{}").strip() for p in paths])
        if accepted:
            self._set_files(accepted)
        elif not skipped:
            self.set_status("În folder nu sunt documente .docx.", kind="warning")
        if skipped:
            self.set_status(f"{skipped} fișiere ignorate: se acceptă doar documente .docx.",
                            kind="warning")

    def browse(self):
        if self._working:
            return
        paths = filedialog.askopenfilenames(
            title="Alege documente Word", filetypes=[("Document Word", "*.docx")])
        if paths:
            self._set_files(list(paths))

    def browse_folder(self):
        if self._working:
            return
        folder = filedialog.askdirectory(title="Alege folderul cu documente Word")
        if not folder:
            return
        found, _skipped = expand_docx_paths([folder])
        if found:
            self._set_files(found)
        else:
            self.set_status("În folder nu sunt documente .docx.", kind="warning")

    def _set_file(self, path: str):
        """Un singur document (folosit și de testele automate)."""
        self._set_files([path])

    def _set_files(self, paths):
        if self._working:
            return
        self.files = list(dict.fromkeys(paths))   # fără dubluri, ordinea păstrată
        self.file_path = self.files[0] if self.files else None
        self._render_files()
        n = len(self.files)
        if n == 1:
            self.set_status(f"Gata de curățare: {os.path.basename(self.file_path)}")
        elif n > 1:
            self.set_status(f"Gata de curățare: {n} documente")
        self._refresh_buttons()

    def clear_files(self):
        if self._working:
            return
        self.files, self.file_path = [], None
        self._render_files()
        self.set_status("Alege un document .docx ca să începi.")
        self._refresh_buttons()

    def _render_files(self):
        for row in self._file_rows:
            row["frame"].destroy()
        self._file_rows = []
        if not self.files:
            self.files_frame.pack_forget()
            self.drop_title.configure(text="Trage aici documentele .docx")
            return
        self.files_title.configure(
            text="1 document" if len(self.files) == 1 else f"{len(self.files)} documente")
        self.drop_title.configure(text="Adaugă alte documente")
        for path in self.files:
            frame = ctk.CTkFrame(self.files_list, fg_color="transparent")
            frame.pack(fill="x", padx=4, pady=2)
            ctk.CTkLabel(frame, text=os.path.basename(path), font=self.f_body,
                         text_color=C["text"], anchor="w").pack(side="left")
            state = ctk.CTkLabel(frame, text=_format_size(path), font=self.f_small,
                                 text_color=C["muted"], anchor="e")
            state.pack(side="right")
            self._file_rows.append({"frame": frame, "state": state, "path": path})
        if not self.files_frame.winfo_ismapped():
            self.files_frame.pack(fill="x", padx=PAD, pady=(0, 12), after=self.drop_frame)

    def _set_row_state(self, idx, text, kind="normal"):
        if 0 <= idx < len(self._file_rows):
            color = {"error": C["danger"], "success": C["accent_text"]}.get(kind, C["muted"])
            self._file_rows[idx]["state"].configure(text=text, text_color=color)

    # ------------------------------------------------------------ curățare
    def _on_enter(self, _event=None):
        if self.files and not self._working and not self._scan_working:
            self.start_clean()

    def start_clean(self):
        if self._working:
            return
        if not self.files:
            self.set_status("Alege întâi un document .docx.", kind="warning")
            return
        do_ai = bool(self.sw_ai.get())
        do_rm = bool(self.sw_rm.get())
        if not do_ai and not do_rm:
            self.set_status("Pornește cel puțin una dintre opțiuni în „Setări avansate”.",
                            kind="warning")
            return
        options = dict(do_ai=do_ai, do_rm=do_rm, do_toc=bool(self.sw_toc.get()),
                       deep_ai=bool(self.sw_deep.get()), preset=self.preset_var.get(),
                       header_text=self.header_entry.get().strip(),
                       pdf=self._has_word and bool(self.sw_pdf.get()))
        self.cfg["header_text"] = options["header_text"]
        self.cfg["export_pdf"] = options["pdf"]
        self._steps = PROGRESS_STEPS + ([("pdf", "Export PDF prin Word")] if options["pdf"] else [])
        self.cfg["deep_ai"] = options["deep_ai"]
        save_config(self.cfg)

        self._working = True
        self._cancel.clear()
        self._outputs = []
        self._errors = []
        self._last_stats = {}
        self.clean_btn.configure(text="Se procesează...")
        self.set_status("")
        self.progress_bar.set(0)
        self.progress_frame.pack(fill="x", padx=PAD, pady=(12, 0), before=self.result_frame)
        self._refresh_buttons()

        threading.Thread(target=self._worker, args=(list(self.files), options),
                         daemon=True).start()
        self.root.after(100, self._poll_results)

    def cancel(self):
        self._cancel.set()
        self.progress_label.configure(text="Se anulează după pasul curent...")

    def _worker(self, paths, options):
        """Rulează în fir separat. NICIODATĂ apeluri Tk de aici: totul ajunge
        la interfață prin coadă, preluat de _poll_results din firul principal."""
        keys = [k for k, _ in self._steps]
        for idx, path in enumerate(paths):
            def progress(key, idx=idx):
                if self._cancel.is_set():
                    raise OperationCancelled()
                self._result_q.put(("progress", idx, keys.index(key)))
            try:
                out, stats = process_document_with_stats(
                    path, options["do_ai"], options["do_rm"], add_toc=options["do_toc"],
                    preset=options["preset"], header_text=options["header_text"] or None,
                    deep_ai=options["deep_ai"], progress=progress)
                if options["pdf"]:
                    progress("pdf")
                    try:
                        stats["pdf"] = export_pdf(out)
                    except ValueError as e:
                        # .docx e deja salvat: eșecul PDF nu anulează curățarea
                        stats["pdf_error"] = str(e)
                self._result_q.put(("file_done", idx, True, out, stats))
            except OperationCancelled:
                self._result_q.put(("cancelled", idx))
                break
            except Exception as e:
                log.exception("Curățarea a eșuat: %s", path)
                self._result_q.put(("file_done", idx, False, friendly_error(e), None))
        self._result_q.put(("all_done", len(paths)))

    def _poll_results(self):
        """Citește rezultatele firului de lucru DOAR din firul principal."""
        try:
            while True:
                try:
                    msg = self._result_q.get_nowait()
                except queue.Empty:
                    break
                self._handle_worker_msg(msg)
        except Exception:
            log.exception("Eroare la afișarea rezultatului")
            self._working = False
        if self._working:
            self.root.after(100, self._poll_results)

    def _handle_worker_msg(self, msg):
        kind = msg[0]
        total = max(1, len(self.files))
        if kind == "progress":
            _, idx, step = msg
            label = self._steps[step][1]
            prefix = f"Documentul {idx + 1} din {total}. " if total > 1 else ""
            self.progress_label.configure(
                text=f"{prefix}Pasul {step + 1} din {len(self._steps)}: {label}")
            self.progress_bar.set((idx + (step + 1) / len(self._steps)) / total)
            self._set_row_state(idx, "se procesează")
        elif kind == "file_done":
            _, idx, ok, payload, stats = msg
            if ok:
                self._outputs.append(payload)
                self._last_stats = stats or {}
                n_issues = len((stats or {}).get("compliance") or [])
                self._set_row_state(idx, f"salvat, {n_issues} de verificat" if n_issues
                                    else "salvat", "success")
            else:
                self._errors.append((self.files[idx], payload))
                self._set_row_state(idx, "eroare", "error")
        elif kind == "cancelled":
            self._set_row_state(msg[1], "anulat")
            self._errors.append((None, "Procesarea a fost anulată."))
        elif kind == "all_done":
            self._finish_clean()

    def _finish_clean(self):
        self._working = False
        self.progress_frame.pack_forget()
        self.clean_btn.configure(text="Curăță documentul")
        if self._outputs:
            self.last_output = self._outputs[-1]
        changes = []
        if len(self._outputs) == 1 and not self._errors:
            text = f"Salvat: {os.path.basename(self._outputs[0])}"
            changes = summarize_changes(self._last_stats) or ["documentul era deja curat"]
            if not self.sw_rm.get():
                changes.append("standardul RM nu a fost aplicat (oprit în setări)")
            self.set_status(text, kind="success", changes=changes,
                            issues=self._last_stats.get("compliance"))
        elif self._outputs and not self._errors:
            self.set_status(f"Salvate {len(self._outputs)} documente, lângă originale.",
                            kind="success")
        elif self._outputs:
            first = self._errors[0][1]
            self.set_status(f"Salvate {len(self._outputs)} din {len(self.files)} documente. "
                            f"{first}", kind="warning")
        else:
            message = self._errors[0][1] if self._errors else "Nu s-a salvat nimic."
            self.set_status(message, kind="error")
            if self._errors and self._errors[0][0] is not None:
                # mesajul complet și într-un dialog: eticheta nu se poate copia
                messagebox.showerror("DocxClean MD", message)
        self._refresh_buttons()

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
        # NICIODATĂ apeluri Tk de aici: rezultatul vine prin coadă (_poll_scan)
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
            self._scan_q.put((False, friendly_error(e), ""))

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
        self._last_scan_report = report
        self._last_scan_text = text
        title, _color = self._verdict(report)
        self.set_status(f"Scanare: {title.lower()}. Raportul e deschis în fereastra nouă.")
        self.open_scan_dialog(report, text)

    @staticmethod
    def _verdict(report):
        fp = report.get("generator_fingerprint") or {}
        return _VERDICT_LEVELS.get(fp.get("verdict_code", "none"), _VERDICT_LEVELS["none"])

    def _dialog(self, title, size, minsize):
        dlg = ctk.CTkToplevel(self.root)
        dlg.title(title)
        dlg.geometry(size)
        dlg.minsize(*minsize)
        dlg.configure(fg_color=C["bg"])
        dlg.transient(self.root)

        def _activate():
            try:
                dlg.attributes("-alpha", 1.0)
                dlg.lift()
                dlg.focus_force()
                dlg.grab_set()
            except tk.TclError:
                log.debug("dialog închis înainte de activare", exc_info=True)

        def _close(_event=None):
            try:
                dlg.grab_release()
            except tk.TclError:
                log.debug("dialogul nu avea grab", exc_info=True)
            dlg.destroy()

        dlg.after(80, _activate)
        dlg.bind("<Escape>", _close)
        dlg.protocol("WM_DELETE_WINDOW", _close)
        return dlg, _close

    def open_scan_dialog(self, report, report_text):
        dlg, close = self._dialog("Raport scanare AI", "640x560", (460, 380))
        title, color = self._verdict(report)
        fp = report.get("generator_fingerprint") or {}
        technical = report.get("technical_findings", 0)

        head = ctk.CTkFrame(dlg, fg_color=C["surface"], corner_radius=RADIUS_PANEL,
                            border_width=1, border_color=C["border"])
        head.pack(fill="x", padx=PAD, pady=(PAD, 8))
        ctk.CTkLabel(head, text=title, font=self.f_title, text_color=C[color],
                     anchor="w").pack(fill="x", padx=PAD, pady=(12, 0))
        ctk.CTkLabel(head, text=fp.get("verdict_ro", ""), font=self.f_body,
                     text_color=C["text"], anchor="w", justify="left",
                     wraplength=560).pack(fill="x", padx=PAD, pady=(2, 0))
        details = (f"{technical} caractere invizibile sau fragmente ascunse găsite"
                   if technical else "Nu s-au găsit caractere invizibile sau text ascuns")
        if technical:
            details += " (se elimină la curățare)"
        details += f". Scor amprentă: {fp.get('effective_points', 0)} puncte."
        ctk.CTkLabel(head, text=details, font=self.f_small, text_color=C["muted"],
                     anchor="w", justify="left", wraplength=560)\
            .pack(fill="x", padx=PAD, pady=(4, 12))

        btns = ctk.CTkFrame(dlg, fg_color="transparent")
        btns.pack(side="bottom", fill="x", padx=PAD, pady=(8, PAD))

        def _copy_report():
            dlg.clipboard_clear()
            dlg.clipboard_append(report_text)
            copy_btn.configure(text="Copiat")

        def _save_report():
            initial = (os.path.splitext(os.path.basename(self.file_path or "document.docx"))[0]
                       + "_raport_ai.txt")
            path = filedialog.asksaveasfilename(
                parent=dlg, title="Salvează raportul AI", initialfile=initial,
                initialdir=os.path.dirname(self.file_path or ""),
                defaultextension=".txt", filetypes=[("Fișier text", "*.txt")])
            if path:
                try:
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(report_text)
                except OSError as e:
                    log.exception("Raportul nu s-a salvat: %s", path)
                    messagebox.showerror("DocxClean MD", f"Nu pot salva raportul: {e}",
                                         parent=dlg)

        self._button(btns, "Închide", close, kind="primary", height=36, width=120)\
            .pack(side="right")
        copy_btn = self._button(btns, "Copiază raportul", _copy_report)
        copy_btn.pack(side="left")
        self._button(btns, "Salvează .txt", _save_report).pack(side="left", padx=(8, 0))

        box = ctk.CTkTextbox(dlg, fg_color=C["surface"], border_width=1,
                             border_color=C["border"], wrap="word", text_color=C["text"],
                             font=ctk.CTkFont(family="Consolas", size=12),
                             corner_radius=RADIUS_PANEL)

        def _toggle_details():
            if box.winfo_ismapped():
                box.pack_forget()
                toggle.configure(text="Arată raportul complet  ▸")
            else:
                box.pack(expand=True, fill="both", padx=PAD, pady=(0, 4))
                toggle.configure(text="Ascunde raportul complet  ▾")

        toggle = self._button(dlg, "Arată raportul complet  ▸", _toggle_details,
                              kind="link")
        toggle.pack(anchor="w", padx=PAD - 4)
        box.insert("1.0", report_text)
        box.configure(state="disabled")

    # ------------------------------------------------------------ foaia de titlu
    def open_title_dialog(self):
        if not self.file_path or self._working:
            return
        saved = self.cfg.get("title", {}) if isinstance(self.cfg.get("title"), dict) else {}
        dlg, close = self._dialog("Foaia de titlu", "860x640", (700, 480))
        dlg.grid_columnconfigure(0, weight=1)
        dlg.grid_columnconfigure(1, weight=1)
        dlg.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(dlg, text="Foaia de titlu", font=self.f_title, text_color=C["text"],
                     anchor="w").grid(row=0, column=0, sticky="w", padx=PAD, pady=(PAD, 8))

        form = ctk.CTkScrollableFrame(dlg, fg_color="transparent")
        form.grid(row=1, column=0, sticky="nsew", padx=(PAD, 8))

        # previzualizare: aceleași rânduri ca în document (title_page_lines)
        page = ctk.CTkFrame(dlg, fg_color=C["surface"], corner_radius=4,
                            border_width=1, border_color=C["border"])
        page.grid(row=1, column=1, sticky="nsew", padx=(8, PAD))
        ctk.CTkLabel(page, text="Previzualizare", font=self.f_small,
                     text_color=C["muted"]).pack(anchor="w", padx=12, pady=(8, 0))
        preview = ctk.CTkLabel(page, text="", justify="center", text_color=C["text"],
                               font=ctk.CTkFont(family="Times New Roman", size=11,
                                                weight="bold"))
        preview.pack(expand=True, fill="both", padx=12, pady=12)

        entries = {}
        for key, label, default, req in TITLE_FIELDS:
            ctk.CTkLabel(form, text=label + (" *" if req else ""), font=self.f_small,
                         text_color=C["muted"], anchor="w").pack(fill="x", pady=(8, 2))
            ent = ctk.CTkEntry(form, height=32, border_width=1,
                               border_color=C["border_ctrl"], fg_color=C["surface"],
                               text_color=C["text"], font=self.f_body,
                               corner_radius=RADIUS_CTRL)
            value = saved.get(key) if key != "nota" else None
            ent.insert(0, str(value or default))
            ent.pack(fill="x", padx=(0, 8))
            ent.bind("<KeyRelease>", lambda e: _update_preview())
            entries[key] = ent

        err = ctk.CTkLabel(dlg, text="", font=self.f_small, text_color=C["danger"],
                           anchor="w", justify="left")
        err.grid(row=2, column=0, columnspan=2, sticky="ew", padx=PAD, pady=(8, 0))
        btns = ctk.CTkFrame(dlg, fg_color="transparent")
        btns.grid(row=3, column=0, columnspan=2, sticky="ew", padx=PAD, pady=(8, PAD))

        def _values():
            return {key: entries[key].get().strip() for key, *_ in TITLE_FIELDS}

        def _update_preview():
            lines = title_page_lines(_values())
            # rândurile goale consecutive se comprimă, ca să încapă în panou
            compact = []
            for line in lines:
                if line or (compact and compact[-1]):
                    compact.append(line)
            preview.configure(text="\n".join(compact))

        def on_ok(_event=None):
            values, missing = _values(), []
            for key, label, _default, req in TITLE_FIELDS:
                if req and not values[key]:
                    entries[key].configure(border_color=C["danger"])
                    missing.append(label)
                else:
                    entries[key].configure(border_color=C["border_ctrl"])
            if missing:
                err.configure(text="Completează câmpurile obligatorii: " + ", ".join(missing))
                return
            # ultimele valori (fără Nota) -> config JSON
            tcfg = self.cfg.setdefault("title", {})
            for key, *_ in TITLE_FIELDS:
                if key != "nota":
                    tcfg[key] = values[key]
            save_config(self.cfg)
            close()
            self._generate_title(values)

        self._button(btns, "Inserează foaia de titlu", on_ok, kind="primary",
                     height=36).pack(side="right")
        self._button(btns, "Renunță", close).pack(side="right", padx=(0, 8))
        dlg.bind("<Return>", on_ok)
        _update_preview()

    def _generate_title(self, fields: dict, replace: bool = False):
        """Inserează foaia de titlu în documentul selectat (rezultat *_Curat.docx).

        Deschiderea/salvarea .docx rulează în fir separat, ca la curățare. Dacă
        documentul are deja foaie de titlu, firul se oprește fără modificări
        și întrebarea „Înlocuiți?” se pune din firul principal."""
        if self._working:
            return
        path = self.file_path
        self._working = True
        self._refresh_buttons()
        self.set_status("Se inserează foaia de titlu...")

        def _title_worker():
            try:
                out, action = apply_title_page(path, fields, replace_if_exists=replace)
                self._title_q.put((True, out, action))
            except Exception as e:
                log.exception("Generarea foii de titlu a eșuat: %s", path)
                self._title_q.put((False, friendly_error(e), None))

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
                self._generate_title(fields, replace=True)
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

    # ------------------------------------------------------------ rezultat
    # ---------------------------------------------------------- Mistake-Finder
    def start_check(self):
        if self._check_working or self._working or self._scan_working or not self.files:
            return
        self._check_working = True
        self.check_btn.configure(text="Se verifică...")
        self._refresh_buttons()
        self.set_status("Caut greșelile și urmele AI...")
        threading.Thread(target=self._check_worker, args=(list(self.files),),
                         daemon=True).start()
        self.root.after(100, self._poll_check)

    def _check_worker(self, paths):
        results = []
        for path in paths:
            try:
                report = check_file(path)
                results.append((path, True, report))
            except Exception as e:
                log.exception("Mistake-Finder a eșuat: %s", path)
                results.append((path, False, friendly_error(e)))
        self._check_q.put(results)

    def _poll_check(self):
        try:
            results = self._check_q.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_check)
            return
        self._check_working = False
        self.check_btn.configure(text="Găsește greșelile (Mistake-Finder)")
        self._refresh_buttons()
        done = [r for _p, ok, r in results if ok]
        errors = [f"{os.path.basename(p)}: {r}" for p, ok, r in results if not ok]
        if not done:
            self.set_status(errors[0] if errors else "Nimic de verificat.", kind="error")
            return
        lines = [f"{os.path.basename(r['docx_path'])}: {r['total']} locuri marcate"
                 for r in done] + errors
        self.last_output = done[-1]["docx_path"]
        self._refresh_buttons()
        if len(done) == 1:
            os.startfile(done[0]["html_path"])   # raportul se deschide în browser
            text = (f"Am marcat {done[0]['total']} locuri. Raportul s-a deschis în browser; "
                    "copia cu comentarii e lângă document (_Verificare.docx).")
        else:
            text = (f"Am verificat {len(done)} documente. Lângă fiecare sunt "
                    "<nume>_Verificare.html și _Verificare.docx.")
        self.set_status(text, kind="warning" if errors else "success", changes=lines)

    # ------------------------------------------------------------ actualizări
    def start_update_check(self):
        """Pornită din main(), nu din constructor: testele creează fereastra fără rețea."""
        if not self.cfg.get("check_updates", True):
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
        self.update_btn.pack(side="right")

    def _on_updates_switch(self):
        self.cfg["check_updates"] = bool(self.sw_updates.get())
        save_config(self.cfg)

    def open_document(self):
        path = self.last_output
        if path and os.path.isfile(path):
            os.startfile(path)  # deschide în Word (aplicația implicită pentru .docx)

    def open_result(self):
        path = self.last_output
        if path and os.path.isfile(path):
            # listă de argumente: fără interpretarea ghilimelelor din nume de fișier
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])


def _resource_path(name: str):
    """Găsește un fișier inclus în exe (--onefile) sau lângă script."""
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)
    path = os.path.join(base, name)
    return path if os.path.exists(path) else None


def main(argv=None):
    """argv: căi .docx primite din linia de comandă sau din meniul Explorer
    „Curăță cu DocxClean MD” (instalatorul trimite fișierul ca argument)."""
    setup_logging()
    log.info("Pornire DocxClean MD %s", __version__)
    root = DndCTk()
    # iconul aplicației în bara de titlu / taskbar
    icon = _resource_path("icon.ico")
    if icon:
        try:
            root.iconbitmap(icon)
        except tk.TclError:
            log.warning("Iconul nu s-a încărcat: %s", icon, exc_info=True)
    app = DocxCleanApp(root)
    app.start_update_check()
    paths, _skipped = expand_docx_paths(
        [p for p in (sys.argv[1:] if argv is None else argv) if os.path.exists(p)])
    if paths:
        app._set_files(paths)
    root.mainloop()
