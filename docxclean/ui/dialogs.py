"""Ferestrele secundare: raportul scanării AI."""

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

from ..check.ai_traces import format_ai_scan_report, scan_ai_traces
from ..clean.batch import friendly_error
from ..core.config import log
from . import theme
from .theme import PAD, C, button, label

# nivelul de risc al scanării: cod verdict -> (titlu, culoare)
VERDICT_LEVELS = {
    "confirmed_programmatic": ("Risc ridicat", "danger"),
    "likely_programmatic":    ("Risc ridicat", "danger"),
    "suspect_programmatic":   ("Risc mediu", "warning"),
    "weak_fingerprint":       ("Risc scăzut", "muted"),
    "none":                   ("Nicio amprentă de generator", "accent_text"),
}


def verdict(report):
    fp = report.get("generator_fingerprint") or {}
    return VERDICT_LEVELS.get(fp.get("verdict_code", "none"), VERDICT_LEVELS["none"])


def make_dialog(root, title, size, minsize):
    """Fereastră modală: Esc o închide, iar focusul revine în fereastra principală."""
    dlg = ctk.CTkToplevel(root)
    dlg.title(title)
    dlg.geometry(size)
    dlg.minsize(*minsize)
    dlg.configure(fg_color=C["bg"])
    dlg.transient(root)

    def _activate():
        try:
            dlg.attributes("-alpha", 1.0)
            theme.enable_keyboard(dlg)   # conținutul e deja construit aici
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


def open_scan_dialog(app, report, report_text):
    fonts = app.fonts
    dlg, close = make_dialog(app.root, "Raport scanare AI", "660x560", (480, 380))
    title, color = verdict(report)
    fp = report.get("generator_fingerprint") or {}
    technical = report.get("technical_findings", 0)

    head = ctk.CTkFrame(dlg, fg_color="transparent")
    head.pack(fill="x", padx=PAD, pady=(PAD, 8))
    ctk.CTkLabel(head, text=title, font=fonts.title, text_color=C[color],
                 anchor="w").pack(fill="x")
    label(head, fonts, fp.get("verdict_ro", ""), wraplength=600).pack(fill="x", pady=(2, 0))
    details = (f"{technical} caractere invizibile sau fragmente ascunse găsite"
               if technical else "Nu s-au găsit caractere invizibile sau text ascuns")
    if technical:
        details += " (se elimină la curățare)"
    details += f". Scor amprentă: {fp.get('effective_points', 0)} puncte."
    label(head, fonts, details, kind="small", wraplength=600).pack(fill="x", pady=(4, 0))

    btns = ctk.CTkFrame(dlg, fg_color="transparent")
    btns.pack(side="bottom", fill="x", padx=PAD, pady=(8, PAD))

    def _copy_report():
        dlg.clipboard_clear()
        dlg.clipboard_append(report_text)
        copy_btn.configure(text="Copiat")

    def _save_report():
        initial = (os.path.splitext(os.path.basename(report.get("path") or "document.docx"))[0]
                   + "_raport_ai.txt")
        path = filedialog.asksaveasfilename(
            parent=dlg, title="Salvează raportul AI", initialfile=initial,
            initialdir=os.path.dirname(report.get("path") or ""),
            defaultextension=".txt", filetypes=[("Fișier text", "*.txt")])
        if path:
            try:
                with open(path, "w", encoding="utf-8") as f:
                    f.write(report_text)
            except OSError as e:
                log.exception("Raportul nu s-a salvat: %s", path)
                messagebox.showerror("DocxClean MD", f"Nu pot salva raportul: {e}", parent=dlg)

    button(btns, fonts, "Închide", close, kind="primary", height=36, width=120).pack(side="right")
    copy_btn = button(btns, fonts, "Copiază raportul", _copy_report)
    copy_btn.pack(side="left")
    button(btns, fonts, "Salvează .txt", _save_report).pack(side="left", padx=(8, 0))

    box = ctk.CTkTextbox(dlg, fg_color=C["surface"], border_width=0, wrap="word",
                         text_color=C["text"], font=fonts.mono, corner_radius=theme.RADIUS_PANEL)

    def _toggle_details():
        if box.winfo_ismapped():
            box.pack_forget()
            toggle.configure(text="Arată raportul complet")
        else:
            box.pack(expand=True, fill="both", padx=PAD, pady=(0, 4))
            toggle.configure(text="Ascunde raportul complet")

    toggle = button(dlg, fonts, "Arată raportul complet", _toggle_details, kind="link")
    toggle.pack(anchor="w", padx=PAD - 4, pady=(8, 0))
    box.insert("1.0", report_text)
    box.configure(state="disabled")
    return dlg


def start_scan(app, path):
    """Scanarea urmelor AI pe un fir separat; raportul se deschide în dialog."""
    results = queue.Queue()
    app.set_status(f"Se scanează {os.path.basename(path)}...")

    def worker():
        try:
            report = scan_ai_traces(path)
            try:
                text = format_ai_scan_report(report)
            except Exception:
                log.exception("Formatarea raportului a eșuat")
                text = str(report)
            report["path"] = path
            results.put((True, report, text))
        except Exception as e:
            log.exception("Scanarea a eșuat: %s", path)
            results.put((False, friendly_error(e), ""))

    def poll():
        try:
            ok, payload, text = results.get_nowait()
        except queue.Empty:
            app.root.after(100, poll)
            return
        if not ok:
            app.set_status(str(payload), kind="error")
            return
        title, _color = verdict(payload)
        app.set_status(f"Scanare: {title.lower()}.")
        open_scan_dialog(app, payload, text)

    threading.Thread(target=worker, daemon=True).start()
    app.root.after(100, poll)
