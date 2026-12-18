"""Baza paginilor: cadrul, titlul și metodele chemate de fereastră."""

import customtkinter as ctk

from ..theme import C


class Page:
    scroll = True        # paginile lungi se derulează; tabelele își au propria derulare

    def __init__(self, app, parent):
        self.app = app
        self.fonts = app.fonts
        self.settings = app.settings
        if self.scroll:
            self.frame = ctk.CTkScrollableFrame(parent, fg_color=C["page"], corner_radius=0)
        else:
            self.frame = ctk.CTkFrame(parent, fg_color=C["page"], corner_radius=0)
        self.build()

    def build(self):
        """Fiecare pagină își pune aici conținutul."""

    def show(self, **_kw):
        self.refresh()

    def refresh(self):
        """Datele s-au schimbat (documente, rezultate, setări)."""

    def on_progress(self, job):
        """O sarcină a avansat; implicit pagina se reîmprospătează doar la final."""

    def clear(self, widget):
        for child in widget.winfo_children():
            child.destroy()
