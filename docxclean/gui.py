"""Interfața grafică (customtkinter + tkinterdnd2)."""

import math
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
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
from .pipeline import process_document_with_stats
from .title_page import apply_title_page


def _patch_plain_tk_windows_dpi():
    """CustomTkinter ScalingTracker.check_dpi_scaling(): la schimbarea DPI
    pune fereastra la alpha=0.15, apelează window.block_update_dimensions_
    event() și abia apoi revine la alpha=1. Ferestrele tk obișnuite
    (rădăcina TkinterDnD.Tk, Toplevel-uri interne tkdnd) NU au metodele
    block/unblock (le au doar CTk/CTkToplevel) → AttributeError înainte de
    restaurarea alpha → fereastra rămâne semi-transparentă („fantomă”) și
    bucla DPI se oprește. Metode no-op pe tk.Tk/tk.Toplevel repară ambele:
    ferestrele plain nu au handler de dimensiuni de blocat, alpha se
    restaurează normal în bibliotecă. CTkToplevel își păstrează metodele
    proprii (MRO înaintea tk.Toplevel)."""
    for cls in (tk.Tk, tk.Toplevel):
        if not hasattr(cls, "block_update_dimensions_event"):
            cls.block_update_dimensions_event = lambda self: None
            cls.unblock_update_dimensions_event = lambda self: None


_patch_plain_tk_windows_dpi()
# ---------------------------------------------------------------------------
# Interfața grafică
# ---------------------------------------------------------------------------

APP_BG = "#18181b"
ZONE_BG = "#202024"
ZONE_BORDER = "#3f3f46"
STATUS_FG = "#a1a1aa"


class DocxCleanApp:
    def __init__(self, root: TkinterDnD.Tk):
        self.root = root
        self.file_path = None
        self._result_q = queue.Queue()  # firul de lucru -> firul principal (fără apeluri Tk din fir)
        self._scan_q = queue.Queue()    # firul de scanare AI -> principal
        self._title_q = queue.Queue()   # firul foii de titlu -> principal
        self._scan_working = False
        self.cfg = load_config()   # setări persistente (JSON)
        # starea interfeței se declară aici, nu se creează „din mers” cu getattr
        self._working = False       # curățare / foaie de titlu în curs
        self.last_output = None     # ultimul fișier salvat (butonul „Deschide folderul”)
        self._arrow_phase = 0
        self._proc_dots = 0

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("dark-blue")

        root.title(f"DocxClean MD {__version__}")
        # Înălțimea fixă 740 depășește ecranele cu scalare mare (150% ->
        # ecran logic ~720px), iar butoanele de jos rămân tăiate/sub bara
        # de activități. Limităm înălțimea la ecranul disponibil.
        # Bug: rădăcina e tk.Tk simplu (TkinterDnD.Tk), deci geometry() e în
        # pixeli fizici, dar widgeturile CTk își scalează dimensiunile cu
        # DPI-ul ferestrei (ex. 1.25) → conținutul cerea ~925px într-o
        # fereastră de 740px, iar eticheta de status (expand) era stoarsă
        # la ~0px — mesajele „Fișier selectat”/„Salvat” invizibile.
        _screen_h = root.winfo_screenheight() or 740
        _scale = 1.0
        try:
            from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
            _scale = ScalingTracker.get_window_dpi_scaling(root) or 1.0
        except Exception:
            log.debug("ignorat", exc_info=True)
        _design_h = min(740, max(620, _screen_h / _scale - 70))
        _height = int(min(_design_h * _scale, max(480, _screen_h - 60)))
        root.geometry(f"420x{_height}")
        root.resizable(False, False)
        root.configure(bg=APP_BG)

        main = ctk.CTkFrame(root, fg_color=APP_BG, corner_radius=0)
        main.pack(fill="both", expand=True)
        self._main_frame = main

        # --- Titlu ---
        ctk.CTkLabel(main, text="DocxClean MD",
                     font=ctk.CTkFont(size=22, weight="bold"),
                     text_color=("#fafafa")).pack(pady=(18, 12))

        # --- Zona Drag & Drop ---
        self.drop_frame = ctk.CTkFrame(
            main, width=356, height=178, corner_radius=14,
            fg_color=ZONE_BG, border_width=1, border_color=ZONE_BORDER)
        self.drop_frame.pack(padx=32, pady=(0, 16))
        self.drop_frame.pack_propagate(False)

        self.drop_icon = ctk.CTkLabel(self.drop_frame, text="\u2193",
                                      font=ctk.CTkFont(size=34, weight="bold"),
                                      text_color="#71717a")
        self.drop_icon.pack(pady=(22, 2))
        self.drop_title = ctk.CTkLabel(self.drop_frame, text="Trage aici fișierul .docx",
                                       font=ctk.CTkFont(size=15, weight="bold"),
                                       text_color="#e4e4e7")
        self.drop_title.pack(pady=(2, 0))
        self.drop_sub = ctk.CTkLabel(self.drop_frame, text="sau apasă pentru a selecta",
                                     font=ctk.CTkFont(size=12),
                                     text_color="#71717a")
        self.drop_sub.pack(pady=(0, 14))

        for widget in (self.drop_frame, self.drop_icon, self.drop_title, self.drop_sub):
            widget.bind("<Button-1>", lambda e: self.browse())
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self.on_drop)
        # animație hover pe zona de drop (bordură verde la trecerea mouse-ului)
        self.drop_frame.bind("<Enter>", lambda e: self.drop_frame.configure(border_color="#22c55e"))
        self.drop_frame.bind("<Leave>", lambda e: self.drop_frame.configure(border_color=ZONE_BORDER))

        # --- Comutatoare ---
        self.sw_ai = ctk.CTkSwitch(main, text="Curăță AI Slop & XML",
                                   onvalue=1, offvalue=0,
                                   command=self._sync_switch_states,
                                   progress_color="#22c55e", width=320)
        self.sw_ai.select()
        self.sw_ai.pack(padx=34, anchor="w", pady=(2, 6))

        # Curățare profundă AI: invizibile Unicode, text ascuns în XML,
        # revizii acceptate, linkuri utm AI, proprietăți custom AI (implicit ON,
        # memorată în config). Legitimi: emoji ZWJ, bidi RTL, alb pe fond colorat.
        self.sw_deep = ctk.CTkSwitch(main, text="Șterge invizibile/ascunse AI + revizii",
                                     onvalue=1, offvalue=0,
                                     progress_color="#22c55e", width=320)
        if self.cfg.get("deep_ai", True):
            self.sw_deep.select()
        self.sw_deep.pack(padx=34, anchor="w", pady=(2, 6))

        self.sw_rm = ctk.CTkSwitch(main, text="Aplică standard academic RM",
                                   onvalue=1, offvalue=0,
                                   command=self._sync_switch_states,
                                   progress_color="#22c55e", width=320)
        self.sw_rm.select()
        self.sw_rm.pack(padx=34, anchor="w", pady=(2, 6))

        self.sw_toc = ctk.CTkSwitch(main, text="Inserează Cuprins automat (TOC)",
                                    onvalue=1, offvalue=0,
                                    progress_color="#22c55e", width=320)
        self.sw_toc.select()
        self.sw_toc.pack(padx=34, anchor="w", pady=(2, 6))

        # --- Preseturi de margini (A4), valori în mm: stânga/dreapta/sus/jos.
        # Implicit: Colegiul Tehnic Feroviar (30/10/20/20) — sursă:
        # «Model Raport proiect», IP Colegiul Tehnic Feroviar din Bălți.
        ctk.CTkLabel(main, text="Margini pagină (A4):",
                     font=ctk.CTkFont(size=12), text_color="#a1a1aa")\
            .pack(padx=34, anchor="w", pady=(4, 2))
        self.preset_var = ctk.StringVar(
            value=self.cfg.get("margin_preset", DEFAULT_PRESET_ID))
        if self.preset_var.get() not in _PRESET_BY_ID:
            self.preset_var.set(DEFAULT_PRESET_ID)
        self.preset_radios = []
        for pid, label, *_ in MARGIN_PRESETS:
            rb = ctk.CTkRadioButton(main, text=label, variable=self.preset_var,
                                    value=pid, command=self._on_preset_change,
                                    fg_color="#22c55e", hover_color="#22c55e",
                                    border_color="#52525b",
                                    font=ctk.CTkFont(size=13))
            rb.pack(padx=40, anchor="w", pady=(0, 3))
            self.preset_radios.append(rb)

        # --- Antet pagină (header): text configurabil, salvat în config.
        # Gol = se păstrează antetul existent din document (doar formatat). ---
        ctk.CTkLabel(main, text="Antet pagină (header):",
                     font=ctk.CTkFont(size=12), text_color="#a1a1aa")\
            .pack(padx=34, anchor="w", pady=(6, 2))
        self.header_entry = ctk.CTkEntry(
            main, height=30, border_width=1, border_color=ZONE_BORDER,
            fg_color=ZONE_BG,
            placeholder_text="Gol = păstrează antetul existent")
        _hdr_saved = self.cfg.get("header_text", "")
        if _hdr_saved:
            self.header_entry.insert(0, str(_hdr_saved))
        self.header_entry.pack(fill="x", padx=34, pady=(0, 4))
        self._sync_switch_states()

        # --- Buton: deschide folderul cu rezultatul ---
        self.open_btn = ctk.CTkButton(
            main, text="Deschide folderul cu rezultatul", height=32, corner_radius=10,
            font=ctk.CTkFont(size=12),
            fg_color="#3f3f46", hover_color="#52525b", text_color="#e4e4e7",
            state="disabled", command=self.open_result)
        self.open_btn.pack(padx=32, fill="x", side="bottom", pady=(0, 6))

        # --- Buton principal ---
        self.clean_btn = ctk.CTkButton(
            main, text="Curăță Documentul", height=44, corner_radius=10,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color="#e4e4e7", hover_color="#d4d4d8", text_color="#111113",
            command=self.start_clean)
        self.clean_btn.pack(padx=32, fill="x", side="bottom", pady=(4, 6))

        # --- Buton: generator foaie de titlu ---
        self.title_btn = ctk.CTkButton(
            main, text="Generează foaia de titlu", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#3f3f46", hover_color="#52525b", text_color="#e4e4e7",
            state="disabled", command=self.open_title_dialog)
        self.title_btn.pack(padx=32, fill="x", side="bottom", pady=(4, 0))

        # --- Buton: scanare AI fără modificări (raport detaliat) ---
        self.scan_btn = ctk.CTkButton(
            main, text="Scanează urme AI (fără modificări)", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#3f3f46", hover_color="#52525b", text_color="#e4e4e7",
            command=self.start_scan)
        self.scan_btn.pack(padx=32, fill="x", side="bottom", pady=(4, 0))

        # --- Status ---
        self.status = ctk.CTkLabel(main, text="Gata de utilizat.", height=38,
                                   font=ctk.CTkFont(size=12),
                                   text_color=STATUS_FG, wraplength=360)
        self.status.pack(side="bottom", fill="both", expand=True, pady=(6, 10))
        # După prima mapare, ScalingTracker aplică scalarea DPI (×1.25 etc.)
        # peste dimensiunile widgeturilor: înălțimea cerută reală poate
        # depăși geometry() inițială, storcând eticheta de status la ~1px.
        # Refitem înălțimea ferestrei la necesarul post-scalare.
        self.root.after(250, self._fit_window_height)
        self.root.after(1200, self._fit_window_height)  # după stabilizarea scalării DPI
        self.root.after(140, self._animate_arrow)  # animație săgeată zona de drop

    def _fit_window_height(self):
        try:
            self.root.update_idletasks()
            needed = self._main_frame.winfo_reqheight()
            cur_h = self.root.winfo_height()
            screen_h = self.root.winfo_screenheight() or (needed + 60)
            x = max(0, self.root.winfo_rootx())
            y = self.root.winfo_rooty()
            # bara de activități ~48px. Normalizăm mereu: înălțimea =
            # max(cerința post-scalare, cea curentă), limitată la ecran;
            # dacă fereastra (plasată de WM la y>0) iese sub ecran, o
            # urcăm la y=8. Altfel butonul de jos rămâne sub bara de activități.
            new_h = min(max(cur_h, needed + 4), max(480, screen_h - 56))
            if y < 0 or y + new_h > screen_h - 48:
                y = 8
            if new_h != cur_h or y != self.root.winfo_rooty():
                self.root.geometry(
                    f"{self.root.winfo_width()}x{new_h}+{x}+{y}")
        except Exception:
            log.debug("ignorat", exc_info=True)

    # --------------------------------------------------- Animații vizuale
    def _animate_arrow(self):
        """Săgeata ↓ din zona de drop „plutește” ușor sus/jos (buclă ~140ms)."""
        try:
            if self.root.state() == "iconic" or self.file_path:
                # fereastra minimizată sau fișier deja ales: animația nu se
                # vede / nu mai invită la drop, deci nu consumăm CPU degeaba
                self.root.after(500, self._animate_arrow)
                return
            self._arrow_phase = self._arrow_phase + 1
            off = int(round(3 * math.sin(self._arrow_phase * 0.45)))
            self.drop_icon.pack_configure(pady=(22 + off, 2))
        except Exception:
            return  # fereastra închisă -> bucla se oprește singură
        try:
            self.root.after(140, self._animate_arrow)
        except Exception:
            log.debug("ignorat", exc_info=True)

    def _animate_processing(self):
        """Puncte animate în status cât timp documentul se procesează."""
        if not self._working:
            return
        self._proc_dots = self._proc_dots + 1
        self.set_status("Se procesează documentul" + "." * ((self._proc_dots % 3) + 1))
        self.root.after(350, self._animate_processing)

    # ------------------------------------------------------------------ DnD
    def on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except Exception:
            paths = [event.data.strip("{}")]
        for path in paths:
            path = path.strip("{}").strip()
            if path.lower().endswith(".docx"):
                self._set_file(path)
                return
        self.set_status("⚠ Doar fișiere .docx sunt acceptate.", warn=True)

    def browse(self):
        path = filedialog.askopenfilename(
            title="Selectează document Word",
            filetypes=[("Document Word", "*.docx")])
        if path:
            self._set_file(path)

    def _set_file(self, path: str):
        self.file_path = path
        name = os.path.basename(path)
        if len(name) > 32:
            name = name[:29] + "..."
        self.drop_title.configure(text=name)
        self.drop_sub.configure(text="apasă din nou pentru alt fișier")
        self.title_btn.configure(state="normal")
        self.set_status(f"Fișier selectat: {os.path.basename(path)}")

    def _sync_switch_states(self):
        """Opțiunile dependente se dezactivează odată cu comutatorul lor:
        TOC, marginile și antetul se aplică doar în standardul RM, iar
        curățarea profundă doar împreună cu curățarea AI. Înainte rămâneau
        active și nu aveau niciun efect, ceea ce arăta ca un bug."""
        rm_state = "normal" if self.sw_rm.get() else "disabled"
        self.sw_toc.configure(state=rm_state)
        for rb in self.preset_radios:
            rb.configure(state=rm_state)
        self.header_entry.configure(state=rm_state)
        self.sw_deep.configure(state="normal" if self.sw_ai.get() else "disabled")

    # ------------------------------------------------------------- Preseturi
    def _on_preset_change(self):
        self.cfg["margin_preset"] = self.preset_var.get()
        save_config(self.cfg)

    # ------------------------------------------------------------------ Run
    def start_clean(self):
        if self._working:
            return
        if not self.file_path:
            self.set_status("⚠ Niciun fișier selectat. Trage sau alege un .docx.")
            return
        do_ai = bool(self.sw_ai.get())
        do_rm = bool(self.sw_rm.get())
        if not do_ai and not do_rm:
            self.set_status("⚠ Selectează cel puțin un comutator.")
            return
        do_toc = bool(self.sw_toc.get())
        deep_ai = bool(self.sw_deep.get())
        preset = self.preset_var.get()
        header_text = self.header_entry.get().strip()
        self.cfg["header_text"] = header_text
        self.cfg["deep_ai"] = deep_ai
        save_config(self.cfg)

        self._working = True
        self.clean_btn.configure(state="disabled", text="Se procesează...")
        self.scan_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.set_status("Se procesează documentul...")
        self.root.after(350, self._animate_processing)

        threading.Thread(target=self._worker,
                         args=(self.file_path, do_ai, do_rm, do_toc, preset, header_text, deep_ai),
                         daemon=True).start()
        self.root.after(100, self._poll_results)

    def _poll_results(self):
        """Citește rezultatul firului de lucru DOAR din firul principal.

        Bug reparat: firul de lucru apela root.after() direct — Tk/Tcl nu
        permite apeluri din alt fir (RuntimeError: main thread is not in main
        loop): excepția omora firul ÎNAINTE de _done(), butonul rămânea blocat
        pe „Se procesează...”, _working=True pentru totdeauna și niciun clic
        ulterior nu mai pornea curățarea (în exe-ul --windowed traceback-ul nu
        se vedea nicăieri). Acum firul pune rezultatul într-o coadă și această
        funcție (programată din firul principal) îl preia."""
        try:
            while True:
                try:
                    ok, msg, out = self._result_q.get_nowait()
                except queue.Empty:
                    break
                self._done(ok, msg, out)
        except Exception:
            log.debug("ignorat", exc_info=True)
        if self._working:
            try:
                self.root.after(100, self._poll_results)
            except Exception:
                log.debug("ignorat", exc_info=True)

    def _worker(self, path, do_ai, do_rm, do_toc, preset, header_text=None, deep_ai=True):
        try:
            out, stats = process_document_with_stats(
                path, do_ai, do_rm, add_toc=do_toc, preset=preset,
                header_text=header_text or None, deep_ai=deep_ai)
            aplicate = []
            if do_ai:
                aplicate.append("curățare AI")
            if do_rm:
                aplicate.append("standard RM")
            msg = f"✔ Salvat: {os.path.basename(out)} ({', '.join(aplicate)})"
            if do_ai and deep_ai:
                deep = stats.get("deep") or {}
                hidden = (deep.get("hidden_runs") or {}).get("runs", 0) \
                    + (deep.get("extra") or {}).get("extra_hidden_runs", 0)
                bits = []
                if stats.get("invisible_removed"):
                    bits.append(f"{stats['invisible_removed']} invizibile")
                if hidden:
                    bits.append(f"{hidden} ascunse")
                if bits:
                    msg += f" — eliminate: {', '.join(bits)}"
            if not do_rm:
                # fără mesajul ăsta, rezultatul parțial (doar AI) arată
                # ca un bug: fonturi/margini neschimbate în Word
                msg += " — ⚠ standardul RM NU a fost aplicat (comutatorul e oprit)"
            ok = True
        except Exception as e:
            out = None
            log.exception("Curățarea a eșuat: %s", path)
            msg = f"✖ Eroare: {e} (detalii în {log_file_path()})"
            ok = False
        # NICIODATĂ apeluri Tk de aici (fir secundar): rezultatul ajunge la
        # interfață prin coadă, preluat de _poll_results din firul principal.
        self._result_q.put((ok, msg, out))

    def _done(self, ok, msg, out=None):
        self._working = False
        self.clean_btn.configure(state="normal", text="Curăță Documentul")
        if not self._scan_working:
            self.scan_btn.configure(state="normal")
        if ok and out:
            self.last_output = out
            self.open_btn.configure(state="normal")
        self.set_status(msg, warn=not ok)
        if not ok:
            # eticheta de status taie mesajele lungi și nu se poate copia:
            # eroarea completă apare și într-un dialog (Ctrl+C funcționează)
            messagebox.showerror("DocxClean MD", msg)

    # --------------------------------------------------- Scanare AI
    def start_scan(self):
        if self._scan_working:
            self.set_status("Scanarea este deja în curs...")
            return
        if self._working:
            self.set_status("⚠ Așteptați terminarea curățării înainte de scanare.")
            return
        if not self.file_path:
            self.set_status("⚠ Niciun fișier selectat. Trage sau alege un .docx.")
            return
        self._scan_working = True
        self.scan_btn.configure(state="disabled", text="Se scanează...")
        self.set_status("Se scanează documentul pentru urme AI...")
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
                text = str(report)
            self._scan_q.put((True, report, text))
        except Exception as e:
            log.exception("Scanarea a eșuat: %s", path)
            self._scan_q.put((False, f"✖ Eroare la scanare: {e} (detalii în {log_file_path()})", ""))

    def _poll_scan(self):
        try:
            while True:
                try:
                    ok, payload, text = self._scan_q.get_nowait()
                except queue.Empty:
                    break
                self._scan_done(ok, payload, text)
        except Exception:
            log.debug("ignorat", exc_info=True)
        if self._scan_working:
            try:
                self.root.after(100, self._poll_scan)
            except Exception:
                log.debug("ignorat", exc_info=True)

    def _scan_done(self, ok, payload, text):
        self._scan_working = False
        self.scan_btn.configure(state="normal", text="Scanează urme AI (fără modificări)")
        if ok:
            report = payload if isinstance(payload, dict) else {}
            self._last_scan_report = report
            self._last_scan_text = text
            total = report.get("technical_findings", 0)
            fp = report.get("generator_fingerprint") or {}
            self.set_status(f"Scanare AI: {total} invizibile/ascunse · "
                            f"amprentă generator/vizuală {fp.get('effective_points', fp.get('overall_points', 0))} pct")
            self.open_scan_dialog(text)
        else:
            self.set_status(str(payload), warn=True)

    def open_scan_dialog(self, report_text):
        dlg = ctk.CTkToplevel(self.root)
        dlg.title("Raport scanare AI")
        _w, _h = 640, 620
        try:
            from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
            _scale = ScalingTracker.get_window_dpi_scaling(self.root) or 1.0
            _w = int(max(420, min(640, self.root.winfo_screenwidth() / _scale - 40)))
            _h = int(max(420, min(620, self.root.winfo_screenheight() / _scale - 100)))
        except Exception:
            log.debug("ignorat", exc_info=True)
        dlg.geometry(f"{_w}x{_h}")
        dlg.resizable(True, True)
        dlg.configure(fg_color=APP_BG)
        dlg.transient(self.root)

        def _activate():
            for _win in (dlg, self.root):
                try:
                    _win.attributes("-alpha", 1.0)
                except Exception:
                    log.debug("ignorat", exc_info=True)
            try:
                dlg.lift()
                dlg.focus_force()
                dlg.grab_set()
            except Exception:
                log.debug("ignorat", exc_info=True)

        dlg.after(80, _activate)

        # butoanele jos ÎNAINTEA textbox-ului (pack side=bottom), ca la titlu
        btns = ctk.CTkFrame(dlg, fg_color="transparent")
        btns.pack(side="bottom", fill="x", padx=16, pady=(6, 14))

        def _copy_report():
            try:
                dlg.clipboard_clear()
                dlg.clipboard_append(report_text)
                dlg.update()
            except Exception:
                log.debug("ignorat", exc_info=True)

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
                except Exception as e:
                    messagebox.showerror("DocxClean MD", f"Nu pot salva raportul: {e}", parent=dlg)

        def _close():
            try:
                dlg.grab_release()
            except Exception:
                log.debug("ignorat", exc_info=True)
            dlg.destroy()

        ctk.CTkButton(btns, text="Copiază raportul", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13), fg_color="#3f3f46",
                      hover_color="#52525b", text_color="#e4e4e7", command=_copy_report)\
            .pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(btns, text="Salvează .txt", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13), fg_color="#3f3f46",
                      hover_color="#52525b", text_color="#e4e4e7", command=_save_report)\
            .pack(side="left", expand=True, fill="x", padx=6)
        ctk.CTkButton(btns, text="Închide", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13, weight="bold"), fg_color="#e4e4e7",
                      hover_color="#d4d4d8", text_color="#111113", command=_close)\
            .pack(side="left", expand=True, fill="x", padx=(6, 0))

        box = ctk.CTkTextbox(dlg, fg_color=ZONE_BG, border_width=1,
                             border_color=ZONE_BORDER, wrap="word",
                             font=ctk.CTkFont(size=12, family="Consolas"))
        box.pack(expand=True, fill="both", padx=16, pady=(14, 6))
        box.insert("1.0", report_text)
        box.configure(state="disabled")

    # --------------------------------------------------- Foaia de titlu
    def open_title_dialog(self):
        if not self.file_path:
            self.set_status("⚠ Selectează întâi un fișier .docx.", warn=True)
            return
        saved = self.cfg.get("title", {}) if isinstance(self.cfg.get("title"), dict) else {}

        dlg = ctk.CTkToplevel(self.root)
        dlg.title("Foaia de titlu")
        _dlg_h = 620
        try:  # la scalare 150% ecranul logic e ~720px: 620 fix tăia butonul OK
            from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
            _scale = ScalingTracker.get_window_dpi_scaling(self.root) or 1.0
            _dlg_h = max(420, min(620, int(self.root.winfo_screenheight() / _scale) - 100))
        except Exception:
            log.debug("ignorat", exc_info=True)
        dlg.geometry(f"470x{_dlg_h}")
        dlg.resizable(False, False)
        dlg.configure(fg_color=APP_BG)
        dlg.transient(self.root)

        def _activate_dialog():
            # după randare: opacitate deplină (asigurare contra -alpha rămas
            # de la ScalingTracker), în față + focus, apoi grab modal
            for _w in (dlg, self.root):
                try:
                    _w.attributes("-alpha", 1.0)
                except Exception:
                    log.debug("ignorat", exc_info=True)
            try:
                dlg.lift()
                dlg.focus_force()
                dlg.grab_set()
            except Exception:
                log.debug("ignorat", exc_info=True)

        dlg.after(80, _activate_dialog)

        # Butoanele Aplică/Ieșire + mesajul de eroare se fixează pe fundul
        # dialogului (pack side=bottom ÎNAINTEA câmpurilor): rămân mereu
        # vizibile, chiar dacă înălțimea calculată e mai mică decât
        # conținutul scalat DPI (înainte erau tăiate sub marginea dialogului).
        btns = ctk.CTkFrame(dlg, fg_color="transparent")
        btns.pack(side="bottom", fill="x", padx=24, pady=(10, 14))
        err = ctk.CTkLabel(dlg, text="", font=ctk.CTkFont(size=11),
                           text_color="#ef4444", wraplength=400)
        err.pack(side="bottom", fill="x", padx=24, pady=(8, 2))

        def _fit_dialog():
            # înălțimea cerută reală (post-scalare) -> geometry CTkToplevel
            # așteaptă valori nescalate; limităm la spațiul rămas pe ecran
            try:
                from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
                dlg.update_idletasks()
                _dscale = ScalingTracker.get_window_dpi_scaling(dlg) or 1.0
                _needed = dlg.winfo_reqheight() / _dscale
                _screen_h = dlg.winfo_screenheight() or 1080
                _y = dlg.winfo_rooty()
                if _y < 0 or _y + _needed * _dscale > _screen_h - 48:
                    _y = 8
                _avail = (_screen_h - 48 - _y) / _dscale
                _target = int(min(max(_needed + 4, _dlg_h), _avail))
                if _target != _dlg_h or _y != dlg.winfo_rooty():
                    dlg.geometry(f"470x{_target}+{max(0, dlg.winfo_rootx())}+{_y}")
            except Exception:
                log.debug("ignorat", exc_info=True)

        dlg.after(300, _fit_dialog)
        dlg.after(1300, _fit_dialog)

        ctk.CTkLabel(dlg, text="Generează foaia de titlu",
                     font=ctk.CTkFont(size=17, weight="bold"),
                     text_color="#fafafa").pack(pady=(14, 2))
        ctk.CTkLabel(dlg, text="Model Raport proiect — IP Colegiul Tehnic Feroviar din Bălți",
                     font=ctk.CTkFont(size=11),
                     text_color="#71717a").pack(pady=(0, 6))

        entries = {}
        for key, label, default, req in TITLE_FIELDS:
            ctk.CTkLabel(dlg, text=label + (" *" if req else ""),
                         font=ctk.CTkFont(size=12), text_color="#a1a1aa",
                         anchor="w").pack(fill="x", padx=24, pady=(7, 0))
            ent = ctk.CTkEntry(dlg, height=30, border_width=1,
                               border_color=ZONE_BORDER, fg_color=ZONE_BG)
            ent.insert(0, str(saved.get(key, default) or default))
            ent.pack(fill="x", padx=24, pady=(2, 0))
            entries[key] = ent

        # err + btns sunt create și fixate pe fund mai sus (pack side=bottom)

        def on_ok():
            values, missing = {}, []
            for key, label, _default, req in TITLE_FIELDS:
                v = entries[key].get().strip()
                values[key] = v
                if req and not v:
                    entries[key].configure(border_color="#ef4444")  # câmp gol -> roșu
                    missing.append(label)
                else:
                    entries[key].configure(border_color=ZONE_BORDER)
            if missing:
                err.configure(text="Completează câmpurile obligatorii: "
                              + ", ".join(missing))
                return
            # Ultimile valori (fără Nota) -> config JSON
            tcfg = self.cfg.setdefault("title", {})
            for key, _label, _default, _req in TITLE_FIELDS:
                if key != "nota":
                    tcfg[key] = values[key]
            save_config(self.cfg)
            try:
                dlg.grab_release()
            except Exception:
                log.debug("ignorat", exc_info=True)
            dlg.destroy()
            self._generate_title(values)

        def on_exit():
            try:
                dlg.grab_release()
            except Exception:
                log.debug("ignorat", exc_info=True)
            dlg.destroy()

        ctk.CTkButton(btns, text="Aplică", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13, weight="bold"),
                      fg_color="#e4e4e7", hover_color="#d4d4d8",
                      text_color="#111113", command=on_ok)\
            .pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(btns, text="Ieșire", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13),
                      fg_color="#3f3f46", hover_color="#52525b",
                      text_color="#e4e4e7", command=on_exit)\
            .pack(side="left", expand=True, fill="x", padx=(6, 0))

    def _generate_title(self, fields: dict, replace: bool = False):
        """Inserează foaia de titlu în documentul selectat (rezultat *_Curat.docx).

        Deschiderea/salvarea .docx rulează în fir separat, ca la curățare:
        pe un document mare cu imagini fereastra nu mai „îngheață”. Dacă
        documentul are deja foaie de titlu, firul se oprește fără modificări
        și întrebarea „Înlocuiți?” se pune din firul principal."""
        if self._working:
            return
        path = self.file_path
        self._working = True
        for btn in (self.clean_btn, self.scan_btn, self.title_btn, self.open_btn):
            btn.configure(state="disabled")
        self.set_status("Se generează foaia de titlu...")

        def _title_worker():
            try:
                out, action = apply_title_page(path, fields, replace_if_exists=replace)
                self._title_q.put((True, out, action))
            except Exception as e:
                log.exception("Generarea foii de titlu a eșuat: %s", path)
                self._title_q.put((False, f"✖ Eroare: {e} (detalii în {log_file_path()})", None))

        threading.Thread(target=_title_worker, daemon=True).start()
        self.root.after(100, lambda: self._poll_title(fields))

    def _poll_title(self, fields: dict):
        try:
            ok, out, action = self._title_q.get_nowait()
        except queue.Empty:
            self.root.after(100, lambda: self._poll_title(fields))
            return
        self._working = False
        self.clean_btn.configure(state="normal")
        self.scan_btn.configure(state="normal")
        self.title_btn.configure(state="normal")
        if self.last_output:
            self.open_btn.configure(state="normal")
        if not ok:
            self.set_status(out, warn=True)
            return
        if action == "exists":
            if messagebox.askyesno(
                    "DocxClean MD",
                    "Foaia de titlu există deja în document.\nÎnlocuiți?"):
                self._generate_title(fields, replace=True)
            else:
                self.set_status("Foaia de titlu — operațiune anulată.")
            return
        verb = "înlocuită" if action == "replaced" else "adăugată"
        # ca la „Curăță Documentul”: butonul de folder devine activ, iar
        # fișierul rezultat rămâne selectat — altfel utilizatorul trebuia
        # să-l caute manual și fluxul părea neterminat
        self.last_output = out
        self.open_btn.configure(state="normal")
        self._set_file(out)
        self.set_status(f"✔ Foaia de titlu {verb}: {os.path.basename(out)} "
                        f"— fișierul e selectat pentru curățare.")

    def open_result(self):
        path = self.last_output
        if path and os.path.isfile(path):
            # listă de argumente: fără interpretarea ghilimelelor din nume de fișier
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])

    def set_status(self, text, warn=False):
        self.status.configure(text=text,
                              text_color="#fbbf24" if warn else STATUS_FG)


def _resource_path(name: str):
    """Gaseste un fisier inclus in exe (--onefile) sau langa script."""
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)
    path = os.path.join(base, name)
    return path if os.path.exists(path) else None


def main():
    setup_logging()
    log.info("Pornire DocxClean MD")
    root = TkinterDnD.Tk()
    # Iconul aplicatiei in bara de titlu / taskbar (rastoonul)
    icon = _resource_path("icon.ico")
    if icon:
        try:
            root.iconbitmap(icon)
        except Exception:
            log.debug("ignorat", exc_info=True)
    DocxCleanApp(root)
    root.mainloop()

