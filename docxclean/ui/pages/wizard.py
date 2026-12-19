"""Prima pornire: trei pași scurți (stilul, pentru cine e programul,
integrarea cu Windows). Se poate sări; totul se schimbă apoi din Setări.
Dacă instalatorul a lăsat alegerile lui (installer_choices.json lângă exe),
pașii pornesc de la ele."""

import json
import os
import sys

import customtkinter as ctk

from ... import integration
from ...core.config import log
from .. import theme
from ..theme import C, label
from ..widgets import icon_button, style_tile
from .base import Page

STEPS = ("Stilul", "Pentru cine", "Integrare")
ROLES = {
    "student": ("Student", "Îmi pregătesc lucrările: curățare, formatare, foaie de titlu.",
                "clean", ["ai", "typo"]),
    "teacher": ("Profesor", "Verific lucrările studenților: urme AI, copiere, grupe.",
                "check", ["ai", "ai_style", "copy", "typo"]),
}
CHOICES_FILE = "installer_choices.json"


def installer_choices() -> dict:
    """Alegerile din instalator (stil, meniu, „Deschide cu”); {} dacă nu sunt."""
    base = os.path.dirname(sys.executable) if integration.is_frozen() else ""
    path = os.path.join(base, CHOICES_FILE) if base else ""
    if not path or not os.path.isfile(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        log.warning("Nu pot citi %s", path)
        return {}
    return data if isinstance(data, dict) else {}


class WizardPage(Page):
    scroll = False

    def build(self):
        choices = installer_choices()
        style = choices.get("style")
        if style in theme.STYLES and style != self.settings.get("window_style"):
            self.settings.set("window_style", style)
            self.app.root.after(10, self.app.rebuild)
        self.step = 0
        self.role = "student"
        self.menu_on = bool(choices.get("context_menu", True))
        self.open_with_on = bool(choices.get("open_with", True))
        self.autostart_on = bool(choices.get("autostart", False))
        outer = ctk.CTkFrame(self.frame, fg_color="transparent")
        outer.place(relx=0.5, rely=0.45, anchor="center")
        self.dots = label(outer, self.fonts, "", kind="small")
        self.dots.pack(fill="x")
        self.title = ctk.CTkLabel(outer, text="", font=self.fonts.page, text_color=C["text"],
                                  anchor="w")
        self.title.pack(fill="x", pady=(4, 2))
        self.sub = label(outer, self.fonts, "", kind="small", wraplength=640)
        self.sub.pack(fill="x", pady=(0, 16))
        self.body = ctk.CTkFrame(outer, fg_color="transparent", width=660, height=230)
        self.body.pack(fill="x")
        self.body.pack_propagate(False)
        nav = ctk.CTkFrame(outer, fg_color="transparent")
        nav.pack(fill="x", pady=(16, 0))
        icon_button(nav, self.fonts, "Sari peste", self.finish, kind="link").pack(side="left")
        self.next_btn = icon_button(nav, self.fonts, "Mai departe", self.next, "chevron",
                                    kind="primary", width=150)
        self.next_btn.pack(side="right")
        self.back_btn = icon_button(nav, self.fonts, "Înapoi", self.back, "back")
        self.back_btn.pack(side="right", padx=(0, 8))
        self.draw()

    def primary(self):
        self.next()

    def draw(self):
        self.clear(self.body)
        self.dots.configure(text=f"Pasul {self.step + 1} din {len(STEPS)}: {STEPS[self.step]}")
        self.back_btn.configure(state="normal" if self.step else "disabled")
        self.next_btn.configure(text="Gata" if self.step == len(STEPS) - 1 else "Mai departe")
        [self._style, self._role, self._integration][self.step]()
        theme.enable_keyboard(self.body)

    def _style(self):
        self.title.configure(text="Bun venit în DocxClean MD")
        self.sub.configure(text="Alege cum arată fereastra. Se schimbă oricând din "
                           "Setări › Aspect.")
        grid = ctk.CTkFrame(self.body, fg_color="transparent")
        grid.pack(fill="x")
        current = self.settings.get("window_style")
        for col, (key, spec) in enumerate(theme.STYLES.items()):
            grid.grid_columnconfigure(col, weight=1, uniform="s")
            tile = style_tile(grid, self.fonts, key, spec, key == current, self._pick_style)
            tile.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 6, 0))

    def _pick_style(self, key):
        if key != self.settings.get("window_style"):
            self.settings.set("window_style", key)
            self.app.rebuild()

    def _role(self):
        self.title.configure(text="Pentru ce folosești programul?")
        self.sub.configure(text="De asta depind pagina de start și ce marchează verificarea.")
        for key, (title, sub, _page, _kinds) in ROLES.items():
            on = key == self.role
            btn = ctk.CTkButton(self.body, text=f"{title}\n{sub}", anchor="w",
                                font=self.fonts.body, height=72,
                                corner_radius=theme.RADIUS_PANEL, fg_color=C["surface"],
                                hover_color=C["surface_alt"], text_color=C["text"],
                                border_width=2 if on else 1,
                                border_color=C["accent"] if on else C["border"],
                                command=lambda k=key: self._pick_role(k))
            btn.pack(fill="x", pady=(0, 8))

    def _pick_role(self, key):
        self.role = key
        self.draw()

    def _integration(self):
        self.title.configure(text="Integrarea cu Windows")
        self.sub.configure(text="Comenzile apar direct în Explorer. Nu cer drepturi de "
                           "administrator și se scot din Setări.")
        self.menu_sw = theme.switch(self.body, self.fonts,
                                    "Meniul DocxClean MD la clic dreapta pe documente")
        self.open_sw = theme.switch(self.body, self.fonts,
                                    "Programul apare în „Deschide cu” (Word rămâne implicit)")
        self.auto_sw = theme.switch(self.body, self.fonts,
                                    "Pornește cu Windows, ascuns lângă ceas")
        for sw, on in ((self.menu_sw, self.menu_on), (self.open_sw, self.open_with_on),
                       (self.auto_sw, self.autostart_on)):
            if on:
                sw.select()
            sw.pack(anchor="w", pady=6)
        if integration.winreg is None:
            for sw in (self.menu_sw, self.open_sw, self.auto_sw):
                sw.deselect()
                sw.configure(state="disabled")

    def next(self):
        if self.step == len(STEPS) - 1:
            self.menu_on, self.open_with_on = bool(self.menu_sw.get()), bool(self.open_sw.get())
            self.autostart_on = bool(self.auto_sw.get())
            self.finish(apply=True)
            return
        self.step += 1
        self.draw()

    def back(self):
        if self.step:
            self.step -= 1
            self.draw()

    def finish(self, apply=False):
        if apply:
            _title, _sub, page, kinds = ROLES[self.role]
            self.settings.set("finder", "kinds", kinds)
            self.settings.set("page", page)
            if integration.winreg is not None:
                try:
                    integration.set_context_menu(self.menu_on)
                    integration.set_open_with(self.open_with_on)
                    integration.set_autostart(self.autostart_on)
                    integration.notify_shell()
                except OSError:
                    log.exception("Integrarea cu Windows a eșuat")
        self.settings.set("setup_done", True)
        self.app.show_page(self.settings.get("page") if apply else "home")
