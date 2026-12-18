"""Ferestrele secundare: raportul scanării AI și foaia de titlu."""

import os
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

from ..config import TITLE_FIELDS, log
from ..title_page import title_page_lines
from . import theme
from .theme import C, PAD, RADIUS_PANEL, button, entry, label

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
        initial = (os.path.splitext(os.path.basename(app.file_path or "document.docx"))[0]
                   + "_raport_ai.txt")
        path = filedialog.asksaveasfilename(
            parent=dlg, title="Salvează raportul AI", initialfile=initial,
            initialdir=os.path.dirname(app.file_path or ""),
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
                         text_color=C["text"], font=fonts.mono, corner_radius=RADIUS_PANEL)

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


def open_title_dialog(app):
    """Formularul foii de titlu. Valorile implicite vin din Setări, fila „Titlu”;
    ultimele valori introduse se țin minte acolo (fără Nota)."""
    fonts = app.fonts
    saved = app.settings.get("title")
    dlg, close = make_dialog(app.root, "Foaia de titlu", "900x660", (720, 500))
    dlg.grid_columnconfigure(0, weight=1)
    dlg.grid_columnconfigure(1, weight=1)
    dlg.grid_rowconfigure(1, weight=1)

    label(dlg, fonts, "Foaia de titlu", kind="title").grid(
        row=0, column=0, sticky="w", padx=PAD, pady=(PAD, 8))

    form = ctk.CTkScrollableFrame(dlg, fg_color="transparent")
    form.grid(row=1, column=0, sticky="nsew", padx=(PAD, 8))

    # previzualizare: aceleași rânduri ca în document (title_page_lines)
    page = ctk.CTkFrame(dlg, fg_color=C["surface"], corner_radius=4)
    page.grid(row=1, column=1, sticky="nsew", padx=(8, PAD))
    label(page, fonts, "Previzualizare", kind="small").pack(anchor="w", padx=12, pady=(8, 0))
    preview = ctk.CTkLabel(page, text="", justify="center", text_color=C["text"],
                           font=ctk.CTkFont(family="Times New Roman", size=11, weight="bold"))
    preview.pack(expand=True, fill="both", padx=12, pady=12)

    entries = {}
    for key, text, default, req in TITLE_FIELDS:
        label(form, fonts, text + (" *" if req else ""), kind="small").pack(fill="x", pady=(8, 2))
        ent = entry(form, fonts)
        value = saved.get(key) if key != "nota" else None
        ent.insert(0, str(value or default))
        ent.pack(fill="x", padx=(0, 8))
        ent.bind("<KeyRelease>", lambda e: _update_preview())
        entries[key] = ent

    err = ctk.CTkLabel(dlg, text="", font=fonts.small, text_color=C["danger"],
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
        for key, text, _default, req in TITLE_FIELDS:
            if req and not values[key]:
                entries[key].configure(border_color=C["danger"])
                missing.append(text)
            else:
                entries[key].configure(border_color=C["border_ctrl"])
        if missing:
            err.configure(text="Completează câmpurile obligatorii: " + ", ".join(missing))
            return
        app.settings.set("title", {k: v for k, v in values.items() if k != "nota"})
        close()
        app.generate_title(values)

    button(btns, fonts, "Inserează foaia de titlu", on_ok, kind="primary",
           height=36).pack(side="right")
    button(btns, fonts, "Renunță", close).pack(side="right", padx=(0, 8))
    dlg.bind("<Return>", on_ok)
    _update_preview()
    return dlg
