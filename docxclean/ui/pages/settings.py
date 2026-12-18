"""Pagina „Setări”, ca Setările din Windows: categorii în stânga, căutare,
rânduri cu explicație. Formularele de profil, fișiere și verificare sunt
cele din SettingsWindow (aceeași logică de salvare); aici se schimbă doar
cadrul și categoriile noi „Aspect” și „Integrare cu Windows”."""

import os
from tkinter import filedialog

import customtkinter as ctk

from ... import integration
from .. import theme
from ..icons import icon
from ..settings_window import APPEARANCE_LABELS, SCALE_LABELS, SettingsWindow, _key_for
from ..theme import ACCENT_LABELS, C, PAD_PAGE, apply_scale, label, option_menu
from ..widgets import card, icon_button, style_tile
from .base import Page

CATEGORIES = (
    ("Aspect", "paint", "stil Windows 11 10 7 XP temă culoare accent mărime"),
    ("Curățare", "clean", "urme AI XML invizibil revizii formatare cuprins PDF antet"),
    ("Formatare", "text", "profil font margini interlinie alineat titlu"),
    ("Fișiere", "folder", "folder rezultat sufix nume deschide Word"),
    ("Verificare", "check", "tipuri urme greșeli copiere stil"),
    ("Foaia de titlu", "title", "instituție autor profesor oraș"),
    ("Integrare cu Windows", "window", "meniu clic dreapta deschide cu pornire tavă "
     "notificări fereastra mini folder urmărit"),
    ("General", "settings", "actualizări export import resetare jurnal"),
)


class _Tabs:
    """Compatibilitate cu testele vechi: settings.tabs.get() / .set()."""

    def __init__(self, page):
        self.page = page

    def get(self):
        return self.page.category

    def set(self, name):
        self.page.select(name)


class SettingsPage(Page, SettingsWindow):
    scroll = False

    def build(self):
        self.category = None
        self.tabs = _Tabs(self)
        self.dlg = self.frame              # părintele mesajelor (messagebox)
        self.frame.grid_columnconfigure(1, weight=1)
        self.frame.grid_rowconfigure(1, weight=1)
        ctk.CTkLabel(self.frame, text="Setări", font=self.fonts.page, text_color=C["text"],
                     anchor="w").grid(row=0, column=0, columnspan=2, sticky="ew",
                                      padx=PAD_PAGE, pady=(PAD_PAGE - 4, 12))
        side = ctk.CTkFrame(self.frame, fg_color="transparent", width=230)
        side.grid(row=1, column=0, sticky="ns", padx=(PAD_PAGE - 4, 8), pady=(0, PAD_PAGE))
        side.grid_propagate(False)
        side.pack_propagate(False)
        self.search = theme.entry(side, self.fonts, width=220, placeholder="Caută o setare")
        self.search.pack(fill="x", pady=(0, 8))
        self.search.bind("<KeyRelease>", lambda e: self.filter_categories())
        self.cat_buttons = {}
        for name, icon_name, _words in CATEGORIES:
            btn = ctk.CTkButton(side, text=name, image=icon(icon_name, 16), compound="left",
                                anchor="w", font=self.fonts.body, height=34,
                                corner_radius=theme.RADIUS_CTRL, fg_color="transparent",
                                hover_color=C["surface_alt"], text_color=C["text"],
                                command=lambda n=name: self.select(n))
            btn.pack(fill="x", pady=1)
            self.cat_buttons[name] = btn
        self.no_match = label(side, self.fonts, "Nicio setare găsită.", kind="small")
        self.body = None
        self.select("Aspect")

    def show(self, category=None, **_kw):
        if category and category != self.category:
            self.select(category)

    def refresh(self):
        """Setările schimbate din alte pagini (Reguli) se văd la redeschidere."""

    # ---- categorii
    def filter_categories(self):
        query = self.search.get().strip().lower()
        shown = 0
        for name, _icon, words in CATEGORIES:
            btn = self.cat_buttons[name]
            match = not query or query in name.lower() or query in words
            if match:
                btn.pack(fill="x", pady=1)
                shown += 1
            else:
                btn.pack_forget()
        if shown:
            self.no_match.pack_forget()
        else:
            self.no_match.pack(fill="x", pady=8)

    def select(self, name):
        if name not in self.cat_buttons:
            name = "Aspect"
        self.category = name
        for key, btn in self.cat_buttons.items():
            on = key == name
            btn.configure(fg_color=C["surface_alt"] if on else "transparent",
                          font=self.fonts.body_strong if on else self.fonts.body)
        if self.body is not None:
            self.body.destroy()
        self.body = ctk.CTkScrollableFrame(self.frame, fg_color="transparent", corner_radius=0)
        self.body.grid(row=1, column=1, sticky="nsew", padx=(0, PAD_PAGE - 8),
                       pady=(0, PAD_PAGE))
        page = ctk.CTkFrame(self.body, fg_color="transparent")
        page.pack(fill="x", padx=(8, 16))
        label(page, self.fonts, name, kind="title").pack(fill="x", pady=(0, 4))
        builders = {"Aspect": self._aspect, "Curățare": self._clean,
                    "Formatare": self._format, "Fișiere": self._files,
                    "Verificare": self._finder, "Foaia de titlu": self._title,
                    "Integrare cu Windows": self._integration, "General": self._general}
        builders[name](page)
        theme.enable_keyboard(self.body)

    def close(self):
        self.app.show_page("home")

    def _reopen(self):
        """După import sau resetare: fereastra se reface cu noile valori."""
        ctk.set_appearance_mode(self.settings.get("appearance"))
        apply_scale(self.settings.get("ui_scale"))
        self.app.rebuild()

    # ---- Aspect
    def _aspect(self, page):
        label(page, self.fonts, "Stilul ferestrei", kind="strong").pack(fill="x", pady=(12, 6))
        grid = ctk.CTkFrame(page, fg_color="transparent")
        grid.pack(fill="x")
        current = self.settings.get("window_style")
        for col, (key, spec) in enumerate(theme.STYLES.items()):
            grid.grid_columnconfigure(col, weight=1, uniform="style")
            style_tile(grid, self.fonts, key, spec, key == current, self._on_style).grid(
                row=0, column=col, sticky="ew", padx=(0 if col == 0 else 6, 0))
        label(page, self.fonts, "Stilul schimbă culorile, colțurile și fontul ferestrei. "
              "Funcțiile sunt aceleași în toate.", kind="small", wraplength=560).pack(
            fill="x", pady=(6, 0))

        row = card(page, self.fonts, "Tema", "Luminoasă, întunecată sau ca Windows", pack=False)
        row.pack(fill="x", pady=(16, 4))
        menu = option_menu(row.right, self.fonts, list(APPEARANCE_LABELS.values()),
                           self._on_theme, width=170)
        menu.set(APPEARANCE_LABELS[self.settings.get("appearance")])
        menu.pack()
        row = card(page, self.fonts, "Culoarea de accent", "Butonul principal și selecția",
                   pack=False)
        row.pack(fill="x", pady=(0, 4))
        menu = option_menu(row.right, self.fonts, list(ACCENT_LABELS.values()),
                           self._on_accent, width=170)
        menu.set(ACCENT_LABELS[self.settings.get("accent")])
        menu.pack()
        row = card(page, self.fonts, "Mărimea", "Textul și butoanele", pack=False)
        row.pack(fill="x", pady=(0, 4))
        menu = option_menu(row.right, self.fonts, list(SCALE_LABELS.values()), self._on_scale,
                           width=170)
        menu.set(SCALE_LABELS[self.settings.get("ui_scale")])
        menu.pack()

    def _on_style(self, key):
        if key == self.settings.get("window_style"):
            return
        self.settings.set("window_style", key)
        self.app.rebuild()

    def _on_accent(self, text):
        self.settings.set("accent", _key_for(ACCENT_LABELS, text))
        self.app.rebuild()

    # ---- Integrare cu Windows
    def _integration(self, page):
        frozen = integration.is_frozen()
        if not frozen:
            label(page, self.fonts, "Programul rulează din codul sursă: comenzile din meniu "
                  "pornesc main.py cu Python. După instalare pornesc DocxCleanMD.exe.",
                  kind="small", wraplength=560).pack(fill="x", pady=(4, 0))
        label(page, self.fonts, "Explorer", kind="strong").pack(fill="x", pady=(12, 6))
        self._reg_switch(page, "Meniul DocxClean MD la clic dreapta",
                         "Pe .docx, .doc și .odt: Curăță, Verifică greșelile, Foaie de titlu, "
                         "Deschide în DocxClean MD.",
                         integration.context_menu_enabled, integration.set_context_menu)
        self._reg_switch(page, "În lista „Deschide cu”",
                         "Pentru .docx, .doc, .odt, .rtf, .txt și .md. Word rămâne programul "
                         "implicit.", integration.open_with_enabled, integration.set_open_with)
        label(page, self.fonts, "Pornire și tavă", kind="strong").pack(fill="x", pady=(16, 6))
        self._reg_switch(page, "Pornește cu Windows, în tavă",
                         "Iconița lângă ceas: fereastra mini, folderul urmărit, notificări.",
                         integration.autostart_enabled, integration.set_autostart)
        self._setting_switch(page, "Notificări când lucrul se termină",
                             "Doar dacă fereastra nu e în față.", ("notify",))
        self._setting_switch(page, "Fereastra mini rămâne deasupra",
                             "Fereastra mică în care tragi documente.", ("mini", "topmost"))
        row = card(page, self.fonts, "Fereastra mini", "O zonă mică pentru documente, "
                   "deasupra altor programe.", icon_name="window_new", pack=False)
        row.pack(fill="x", pady=(0, 4))
        icon_button(row.right, self.fonts, "Deschide", self.app.open_mini, height=30).pack()

        label(page, self.fonts, "Folderul urmărit", kind="strong").pack(fill="x", pady=(16, 6))
        folder = self.settings.get("mini", "watch_folder")
        row = card(page, self.fonts, folder or "Niciun folder ales",
                   "Documentele noi puse în folder se curăță singure cât timp programul e "
                   "pornit (și în tavă).", icon_name="folder", pack=False)
        row.pack(fill="x", pady=(0, 4))
        sw = theme.switch(row.right, self.fonts, "")
        if self.settings.get("mini", "watch") and folder:
            sw.select()
        if not folder:
            sw.configure(state="disabled")
        sw.configure(command=lambda: self._toggle_watch(bool(sw.get())))
        sw.pack(side="right")
        icon_button(row.right, self.fonts, "Alege", self._choose_watch, "folder_open",
                    height=30).pack(side="right", padx=(0, 8))

    def _reg_switch(self, page, title, sub, getter, setter):
        row = card(page, self.fonts, title, sub, pack=False)
        row.pack(fill="x", pady=(0, 4))
        sw = theme.switch(row.right, self.fonts, "")
        try:
            on = getter()
        except OSError:
            on = False
        if on:
            sw.select()

        def changed():
            try:
                setter(bool(sw.get()))
                integration.notify_shell()
            except OSError as e:
                self.app.set_status(f"Windows nu a permis schimbarea: {e}", kind="error")
                sw.toggle()

        sw.configure(command=changed)
        sw.pack()
        return sw

    def _setting_switch(self, page, title, sub, path):
        row = card(page, self.fonts, title, sub, pack=False)
        row.pack(fill="x", pady=(0, 4))
        sw = theme.switch(row.right, self.fonts, "")
        if self.settings.get(*path):
            sw.select()
        sw.configure(command=lambda: self.settings.set(*path, bool(sw.get())))
        sw.pack()
        return sw

    def _choose_watch(self):
        folder = filedialog.askdirectory(title="Folderul urmărit")
        if folder:
            self.settings.set("mini", "watch_folder", os.path.normpath(folder))
            self.select(self.category)

    def _toggle_watch(self, on):
        self.settings.set("mini", "watch", on)
        from ..mini import FolderWatch
        FolderWatch.apply(self.app)
