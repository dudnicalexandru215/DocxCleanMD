"""Fereastra „Setări”: tot ce se alege rar, pe file.

Fiecare schimbare se salvează imediat (Settings.set), fără buton „Aplică”:
fereastra se poate închide oricând. Fereastra principală primește
on_change() și își actualizează rezumatul (profilul, tipurile verificate).
"""

import os
import subprocess
from tkinter import filedialog, messagebox

import customtkinter as ctk

from ..config import TITLE_FIELDS, log, log_file_path
from ..mistake_finder import KINDS
from ..pdf_export import word_available
from ..profiles import LIMITS
from .dialogs import make_dialog
from .theme import (
    ACCENT_LABELS,
    PAD,
    C,
    apply_scale,
    button,
    entry,
    label,
    option_menu,
    switch,
)

TABS = ("Aspect", "Curățare", "Formatare", "Fișiere", "Verificare", "Foaia de titlu", "General")
APPEARANCE_LABELS = {"light": "Luminoasă", "dark": "Întunecată", "system": "Ca sistemul"}
SCALE_LABELS = {1.0: "100%", 1.25: "125%", 1.5: "150%"}
FONT_CHOICES = ("Times New Roman", "Arial", "Calibri", "Cambria", "Georgia",
                "PT Serif", "PT Sans")
# câmpurile numerice ale profilului: cheie, etichetă, unitate
PROFILE_NUMBERS = (
    ("size", "Text", "pt"), ("h1_size", "Titlu de capitol", "pt"),
    ("h2_size", "Subtitlu", "pt"), ("table_size", "Text în tabele", "pt"),
    ("line_spacing", "Interlinie", "rânduri"), ("indent_cm", "Alineat", "cm"),
    ("margin_left", "Margine stânga", "mm"), ("margin_right", "Margine dreapta", "mm"),
    ("margin_top", "Margine sus", "mm"), ("margin_bottom", "Margine jos", "mm"),
)


def _key_for(mapping, text):
    return next(k for k, v in mapping.items() if v == text)


class SettingsWindow:
    def __init__(self, app, tab="Aspect"):
        self.app = app
        self.settings = app.settings
        self.fonts = app.fonts
        self.dlg, self.close = make_dialog(app.root, "Setări", "640x600", (560, 520))
        self.tabs = ctk.CTkTabview(
            self.dlg, fg_color=C["bg"], segmented_button_fg_color=C["surface_alt"],
            segmented_button_selected_color=C["surface"],
            segmented_button_selected_hover_color=C["surface"],
            segmented_button_unselected_color=C["surface_alt"],
            segmented_button_unselected_hover_color=C["border"],
            text_color=C["text"], anchor="w")
        self.tabs.pack(fill="both", expand=True, padx=PAD - 4, pady=(4, 0))
        self.tabs._segmented_button.configure(font=self.fonts.small)
        builders = {"Aspect": self._aspect, "Curățare": self._clean,
                    "Formatare": self._format, "Fișiere": self._files,
                    "Verificare": self._finder, "Foaia de titlu": self._title,
                    "General": self._general}
        for name in TABS:
            page = ctk.CTkScrollableFrame(self.tabs.add(name), fg_color="transparent")
            page.pack(fill="both", expand=True)
            builders[name](page)
        self.tabs.set(tab)
        footer = ctk.CTkFrame(self.dlg, fg_color="transparent")
        footer.pack(fill="x", padx=PAD, pady=(8, PAD))
        label(footer, self.fonts, "Schimbările se salvează imediat.", kind="small").pack(
            side="left")
        button(footer, self.fonts, "Gata", self.close, kind="primary", height=36,
               width=110).pack(side="right")

    # --------------------------------------------------------------- ajutătoare
    def _section(self, page, title, note=None):
        label(page, self.fonts, title, kind="strong").pack(fill="x", pady=(12, 0))
        if note:
            label(page, self.fonts, note, kind="small", wraplength=540).pack(fill="x")

    def _row(self, page, text):
        row = ctk.CTkFrame(page, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        label(row, self.fonts, text).pack(side="left")
        return row

    def _switch(self, page, text, path, command=None, enabled=True):
        sw = switch(page, self.fonts, text)

        def changed():
            self.settings.set(*path, bool(sw.get()))
            if command:
                command()
            self.app.on_settings_changed()

        sw.configure(command=changed)
        if self.settings.get(*path):
            sw.select()
        if not enabled:
            sw.deselect()
            sw.configure(state="disabled")
        sw.pack(anchor="w", pady=(8, 0))
        return sw

    # --------------------------------------------------------------- Aspect
    def _aspect(self, page):
        self._section(page, "Tema")
        theme = option_menu(self._row(page, "Culori"), self.fonts,
                            list(APPEARANCE_LABELS.values()), self._on_theme, width=180)
        theme.set(APPEARANCE_LABELS[self.settings.get("appearance")])
        theme.pack(side="right")

        accent = option_menu(self._row(page, "Culoarea de accent"), self.fonts,
                             list(ACCENT_LABELS.values()), self._on_accent, width=180)
        accent.set(ACCENT_LABELS[self.settings.get("accent")])
        accent.pack(side="right")
        label(page, self.fonts, "Accentul se aplică la următoarea pornire a programului.",
              kind="small").pack(fill="x", pady=(4, 0))

        self._section(page, "Mărime")
        scale = option_menu(self._row(page, "Mărimea textului și a butoanelor"), self.fonts,
                            list(SCALE_LABELS.values()), self._on_scale, width=120)
        scale.set(SCALE_LABELS[self.settings.get("ui_scale")])
        scale.pack(side="right")

    def _on_theme(self, text):
        mode = _key_for(APPEARANCE_LABELS, text)
        ctk.set_appearance_mode(mode)
        self.settings.set("appearance", mode)

    def _on_accent(self, text):
        self.settings.set("accent", _key_for(ACCENT_LABELS, text))

    def _on_scale(self, text):
        value = _key_for(SCALE_LABELS, text)
        apply_scale(value)
        self.settings.set("ui_scale", value)

    # --------------------------------------------------------------- Curățare
    def _clean(self, page):
        self._section(page, "Ce face „Curăță documentele”")
        self.sw_ai = self._switch(page, "Curăță urmele AI și XML", ("clean", "ai"),
                                  self._sync_clean)
        self.sw_deep = self._switch(page, "Șterge și textul invizibil sau ascuns și reviziile",
                                    ("clean", "deep_ai"))
        self.sw_rm = self._switch(page, "Aplică formatarea academică (profilul din „Formatare”)",
                                  ("clean", "rm"), self._sync_clean)
        self.sw_toc = self._switch(page, "Inserează cuprins automat", ("clean", "toc"))
        has_word = word_available()
        self._switch(page, "Salvează și PDF (prin Microsoft Word)" if has_word
                     else "Salvează și PDF (necesită Microsoft Word)",
                     ("clean", "pdf"), enabled=has_word)

        self._section(page, "Antetul paginii",
                      "Gol: antetul existent rămâne, doar se formatează.")
        self.header_entry = entry(page, self.fonts, placeholder="Text în antet")
        self.header_entry.insert(0, self.settings.get("clean", "header_text"))
        self.header_entry.pack(fill="x", pady=(8, 0))
        self.header_entry.bind("<FocusOut>", lambda e: self.settings.set(
            "clean", "header_text", self.header_entry.get().strip()))
        self._sync_clean()

    def _sync_clean(self):
        """Opțiunile dependente se dezactivează odată cu comutatorul lor."""
        rm = "normal" if self.sw_rm.get() else "disabled"
        self.sw_toc.configure(state=rm)
        self.header_entry.configure(state=rm)
        self.sw_deep.configure(state="normal" if self.sw_ai.get() else "disabled")

    # --------------------------------------------------------------- Formatare
    def _format(self, page):
        self._section(page, "Profil de formatare",
                      "Profilurile incluse nu se schimbă. Pentru alte valori fă o copie, "
                      "apoi modific-o.")
        row = ctk.CTkFrame(page, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        self.profile_menu = option_menu(row, self.fonts, [], self._on_profile, width=330)
        self.profile_menu.pack(side="left")
        self.copy_btn = button(row, self.fonts, "Fă o copie", self._copy_profile)
        self.copy_btn.pack(side="right")

        form = ctk.CTkFrame(page, fg_color="transparent")
        form.pack(fill="x", pady=(8, 0))
        form.grid_columnconfigure(1, weight=1)
        self.profile_fields = {}
        label(form, self.fonts, "Nume").grid(row=0, column=0, sticky="w", pady=4)
        self.profile_fields["name"] = entry(form, self.fonts, width=260)
        self.profile_fields["name"].grid(row=0, column=1, columnspan=2, sticky="w", pady=4)
        label(form, self.fonts, "Font").grid(row=1, column=0, sticky="w", pady=4)
        self.font_menu = ctk.CTkComboBox(
            form, values=list(FONT_CHOICES), width=260, height=34, font=self.fonts.body,
            dropdown_font=self.fonts.body, border_width=1, border_color=C["border_ctrl"],
            button_color=C["surface_alt"], button_hover_color=C["border"],
            fg_color=C["surface"], text_color=C["text"], dropdown_fg_color=C["surface"],
            dropdown_text_color=C["text"], dropdown_hover_color=C["surface_alt"])
        self.font_menu.grid(row=1, column=1, columnspan=2, sticky="w", pady=4)
        for i, (key, text, unit) in enumerate(PROFILE_NUMBERS, start=2):
            label(form, self.fonts, text).grid(row=i, column=0, sticky="w", pady=4)
            field = entry(form, self.fonts, width=90)
            field.grid(row=i, column=1, sticky="w", pady=4)
            low, high = LIMITS[key]
            label(form, self.fonts, f"{unit}, între {low:g} și {high:g}", kind="small").grid(
                row=i, column=2, sticky="w", padx=(8, 0))
            self.profile_fields[key] = field

        self.profile_error = ctk.CTkLabel(page, text="", font=self.fonts.small,
                                          text_color=C["danger"], anchor="w", justify="left")
        self.profile_error.pack(fill="x", pady=(4, 0))
        actions = ctk.CTkFrame(page, fg_color="transparent")
        actions.pack(fill="x", pady=(4, 0))
        self.save_profile_btn = button(actions, self.fonts, "Salvează profilul",
                                       self._save_profile)
        self.save_profile_btn.pack(side="left")
        self.delete_profile_btn = button(actions, self.fonts, "Șterge profilul",
                                         self._delete_profile, kind="link")
        self.delete_profile_btn.pack(side="left", padx=(8, 0))
        self._load_profiles()

    def _load_profiles(self):
        self._profiles = self.settings.profiles()
        self.profile_menu.configure(values=[p.label() for p in self._profiles])
        self._show_profile(self.settings.profile())

    def _show_profile(self, profile):
        self.profile_menu.set(profile.label())
        editable = not profile.builtin
        values = profile.to_dict()
        for key, field in self.profile_fields.items():
            field.configure(state="normal")
            field.delete(0, "end")
            field.insert(0, f"{values[key]:g}" if isinstance(values[key], float) else
                         str(values[key]))
            field.configure(state="normal" if editable else "disabled")
        self.font_menu.configure(state="normal")
        self.font_menu.set(profile.font)
        self.font_menu.configure(state="normal" if editable else "disabled")
        self.save_profile_btn.configure(state="normal" if editable else "disabled")
        if editable:
            self.delete_profile_btn.pack(side="left", padx=(8, 0))
        else:
            self.delete_profile_btn.pack_forget()
        self.profile_error.configure(text="")

    def _on_profile(self, text):
        profile = next(p for p in self._profiles if p.label() == text)
        self.settings.set("profile", profile.id)
        self._show_profile(profile)
        self.app.on_settings_changed()

    def _form_values(self):
        values = {"name": self.profile_fields["name"].get().strip(),
                  "font": self.font_menu.get().strip()}
        for key, _text, _unit in PROFILE_NUMBERS:
            raw = self.profile_fields[key].get().strip().replace(",", ".")
            try:
                values[key] = float(raw)
            except ValueError as e:
                raise ValueError(f"„{raw}” nu e un număr.") from e
            low, high = LIMITS[key]
            if not low <= values[key] <= high:
                raise ValueError(f"Valoarea {raw} e în afara limitelor ({low:g}–{high:g}).")
        if not values["name"]:
            raise ValueError("Profilul are nevoie de un nume.")
        return values

    def _copy_profile(self):
        base = self.settings.profile().to_dict()
        base.pop("id", None)
        base["builtin"] = False
        base["name"] = f"{base['name']} (copie)"
        self.settings.save_profile(base)
        self._load_profiles()
        self.app.on_settings_changed()

    def _save_profile(self):
        try:
            values = self._form_values()
            values["id"] = self.settings.profile().id
            self.settings.save_profile(values)
        except ValueError as e:
            self.profile_error.configure(text=str(e))
            return
        self._load_profiles()
        self.profile_error.configure(text="")
        self.app.on_settings_changed()

    def _delete_profile(self):
        profile = self.settings.profile()
        if profile.builtin:
            return
        if messagebox.askyesno("DocxClean MD", f"Șterg profilul „{profile.name}”?",
                               parent=self.dlg):
            self.settings.delete_profile(profile.id)
            self._load_profiles()
            self.app.on_settings_changed()

    # --------------------------------------------------------------- Fișiere
    def _files(self, page):
        self._section(page, "Unde se salvează rezultatul")
        row = ctk.CTkFrame(page, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        self.folder_label = label(row, self.fonts, "", wraplength=380)
        self.folder_label.pack(side="left", fill="x", expand=True)
        self.reset_folder_btn = button(row, self.fonts, "Lângă original", self._reset_folder,
                                       kind="link")
        self.reset_folder_btn.pack(side="right")
        button(row, self.fonts, "Alege folderul", self._choose_folder).pack(side="right",
                                                                           padx=(0, 8))
        self._show_folder()

        self._section(page, "Numele rezultatului",
                      "Se adaugă la numele documentului: referat.docx devine "
                      "referat_Curat.docx. Litere, cifre, - și _.")
        self.suffix_entry = entry(page, self.fonts, width=160)
        self.suffix_entry.insert(0, self.settings.get("output", "suffix"))
        self.suffix_entry.pack(anchor="w", pady=(8, 0))
        self.suffix_entry.bind("<FocusOut>", self._save_suffix)

        self._section(page, "După curățare")
        self._switch(page, "Deschide documentul în Word când e gata (un singur document)",
                     ("output", "open_after"))

    def _show_folder(self):
        folder = self.settings.get("output", "folder")
        self.folder_label.configure(text=folder or "Lângă documentul original")
        if folder:
            self.reset_folder_btn.pack(side="right")
        else:
            self.reset_folder_btn.pack_forget()

    def _choose_folder(self):
        folder = filedialog.askdirectory(parent=self.dlg, title="Folderul pentru rezultate")
        if folder:
            self.settings.set("output", "folder", os.path.normpath(folder))
            self._show_folder()

    def _reset_folder(self):
        self.settings.set("output", "folder", "")
        self._show_folder()

    def _save_suffix(self, _event=None):
        from ..pipeline import OutputOptions
        clean = OutputOptions(suffix=self.suffix_entry.get().strip()).clean_suffix()
        self.settings.set("output", "suffix", clean)
        self.suffix_entry.delete(0, "end")
        self.suffix_entry.insert(0, clean)

    # --------------------------------------------------------------- Verificare
    def _finder(self, page):
        self._section(page, "Ce marchează „Găsește greșelile”",
                      "Raportul arată doar tipurile bifate. Structura lucrării se "
                      "verifică mereu.")
        self.kind_boxes = {}
        chosen = set(self.settings.get("finder", "kinds"))
        for kind, (text, _color, _hl) in KINDS.items():
            box = ctk.CTkCheckBox(page, text=text, font=self.fonts.body, text_color=C["text"],
                                  fg_color=C["accent"], hover_color=C["accent_hover"],
                                  border_color=C["border_ctrl"], checkmark_color=C["on_accent"],
                                  corner_radius=4, command=self._save_kinds)
            if kind in chosen:
                box.select()
            box.pack(anchor="w", pady=(8, 0))
            self.kind_boxes[kind] = box
        self.kinds_error = ctk.CTkLabel(page, text="", font=self.fonts.small,
                                        text_color=C["danger"], anchor="w")
        self.kinds_error.pack(fill="x", pady=(4, 0))

    def _save_kinds(self):
        kinds = [k for k, box in self.kind_boxes.items() if box.get()]
        if not kinds:
            self.kinds_error.configure(text="Bifează cel puțin un tip.")
            return
        self.kinds_error.configure(text="")
        self.settings.set("finder", "kinds", kinds)
        self.app.on_settings_changed()

    # --------------------------------------------------------------- Foaia de titlu
    def _title(self, page):
        self._section(page, "Valori implicite",
                      "Apar completate în formularul foii de titlu. Nota se scrie de fiecare "
                      "dată.")
        saved = self.settings.get("title")
        self.title_entries = {}
        for key, text, default, _req in TITLE_FIELDS:
            if key == "nota":
                continue
            label(page, self.fonts, text, kind="small").pack(fill="x", pady=(8, 2))
            field = entry(page, self.fonts)
            field.insert(0, str(saved.get(key) or default))
            field.pack(fill="x")
            field.bind("<FocusOut>", lambda e: self._save_title())
            self.title_entries[key] = field

    def _save_title(self):
        self.settings.set("title", {k: f.get().strip() for k, f in self.title_entries.items()})

    # --------------------------------------------------------------- General
    def _general(self, page):
        self._section(page, "Actualizări")
        self._switch(page, "Verifică la pornire dacă e o versiune nouă pe GitHub",
                     ("check_updates",))

        self._section(page, "Setările programului",
                      "Exportul e un fișier .json: îl poți da unui coleg cu același profil.")
        row = ctk.CTkFrame(page, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        button(row, self.fonts, "Exportă", self._export).pack(side="left")
        button(row, self.fonts, "Importă", self._import).pack(side="left", padx=(8, 0))
        button(row, self.fonts, "Revino la valorile inițiale", self._reset,
               kind="link").pack(side="right")

        self._section(page, "Jurnal", "Dacă ceva nu merge, trimite fișierul acesta autorului.")
        button(page, self.fonts, "Arată jurnalul în folder", self._show_log,
               kind="link").pack(anchor="w", pady=(4, 0))

    def _export(self):
        path = filedialog.asksaveasfilename(
            parent=self.dlg, title="Exportă setările", initialfile="DocxCleanMD_setari.json",
            defaultextension=".json", filetypes=[("Setări", "*.json")])
        if path:
            try:
                self.settings.export_to(path)
            except OSError as e:
                log.exception("Exportul setărilor a eșuat: %s", path)
                messagebox.showerror("DocxClean MD", f"Nu pot salva fișierul: {e}",
                                     parent=self.dlg)

    def _import(self):
        path = filedialog.askopenfilename(parent=self.dlg, title="Importă setările",
                                          filetypes=[("Setări", "*.json")])
        if not path:
            return
        try:
            self.settings.import_from(path)
        except ValueError as e:
            messagebox.showerror("DocxClean MD", str(e), parent=self.dlg)
            return
        self._reopen()

    def _reset(self):
        if messagebox.askyesno("DocxClean MD", "Revin la setările inițiale? Profilurile "
                               "tale de formatare se șterg.", parent=self.dlg):
            self.settings.reset()
            self._reopen()

    def _reopen(self):
        """După import sau resetare, fereastra se construiește din nou cu noile valori."""
        ctk.set_appearance_mode(self.settings.get("appearance"))
        apply_scale(self.settings.get("ui_scale"))
        tab = self.tabs.get()
        self.close()
        self.app.on_settings_changed()
        self.app.open_settings(tab)

    def _show_log(self):
        path = log_file_path()
        if os.path.isfile(path):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
        else:
            messagebox.showinfo("DocxClean MD", "Jurnalul e gol: nu a fost nicio eroare.",
                                parent=self.dlg)
