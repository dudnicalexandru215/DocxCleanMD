"""Tokenii de design ai interfeței: culori, fonturi, dimensiuni, butoane.

Nicio culoare sau dimensiune nu se scrie direct în ferestre, doar de aici.
Fiecare culoare e o pereche (temă luminoasă, temă întunecată); contrastul e
verificat după WCAG AA (text ≥ 4.5:1, marginea controalelor ≥ 3:1).

Accentul se alege în „Setări”. Se aplică la pornire (use_accent înainte de
crearea ferestrei): customtkinter copiază culorile în fiecare widget.
"""

import os
import sys

import tkinter

import customtkinter as ctk

from ..config import PROJECT_DIR, log

# neutre ușor verzui, nu gri pur: se potrivesc cu accentul implicit
_NEUTRAL = {
    "bg":          ("#f4f5f2", "#161917"),
    "surface":     ("#fbfbf9", "#1e221f"),
    "surface_alt": ("#e8eae5", "#282d29"),   # hover, fundalul selectorului de mod
    "border":      ("#d5d9d2", "#3f4641"),   # linii decorative
    "border_ctrl": ("#858c85", "#717a73"),   # marginea câmpurilor (≥ 3:1)
    "text":        ("#1a1e1b", "#e6e9e5"),
    "muted":       ("#545b55", "#a1a9a2"),
    "danger":      ("#b3261e", "#f0766b"),
    "warning":     ("#8a5a00", "#e3b23c"),
    "on_accent":   ("#fbfbf9", "#0f1a14"),
}

# accent: (luminos, întunecat) pentru fundal, hover și text/link
ACCENTS = {
    "verde":    {"accent": ("#1d7148", "#4cbf86"), "accent_hover": ("#165a39", "#3aa672"),
                 "accent_text": ("#1d7148", "#62cf98")},
    "albastru": {"accent": ("#2357a5", "#6d9de6"), "accent_hover": ("#1b4683", "#5487d6"),
                 "accent_text": ("#2357a5", "#86b0ee")},
    "turcoaz":  {"accent": ("#0f6e70", "#3fb6b3"), "accent_hover": ("#0b5859", "#2f9d9a"),
                 "accent_text": ("#0f6e70", "#5cc8c5")},
    "grafit":   {"accent": ("#3d4954", "#a3b1bf"), "accent_hover": ("#2e3842", "#8c9cab"),
                 "accent_text": ("#3d4954", "#b6c2ce")},
}
ACCENT_LABELS = {"verde": "Verde", "albastru": "Albastru", "turcoaz": "Turcoaz",
                 "grafit": "Grafit"}

C = dict(_NEUTRAL, **ACCENTS["verde"])


def use_accent(name: str):
    C.update(ACCENTS.get(name, ACCENTS["verde"]))


# Scară tipografică cu un singur multiplicator (1.2): 12 / 14 / 17 / 20
SIZE_SMALL, SIZE_BODY, SIZE_H2, SIZE_TITLE = 12, 14, 17, 20

def apply_scale(value: float):
    """Mărimea interfeței din Setări (100/125/150%), peste scalarea DPI a
    Windows. Se scalează și widgeturile, și fereastra, altfel conținutul mărit
    nu mai încape în fereastra de aceeași mărime.
    Fără schimbare nu se apelează nimic: la fiecare apel customtkinter fixează
    fereastra la mărimea de atunci (min = max) pentru o secundă, iar geometria
    cerută între timp se pierde."""
    from customtkinter.windows.widgets.scaling import ScalingTracker
    if ScalingTracker.widget_scaling != value:
        ctk.set_widget_scaling(value)
    if ScalingTracker.window_scaling != value:
        ctk.set_window_scaling(value)


def window_scale(window, ui_scale=None) -> float:
    """Factorul total cu care customtkinter înmulțește geometria ferestrei:
    scalarea Windows (DPI) ori mărimea din Setări (implicit cea aplicată acum)."""
    from customtkinter.windows.widgets.scaling import ScalingTracker
    if ui_scale is None:
        return ScalingTracker.get_window_scaling(window)
    return ScalingTracker.get_window_dpi_scaling(window) * ui_scale


RADIUS_CTRL = 6      # butoane, câmpuri
RADIUS_PANEL = 10    # zona de drop, lista de fișiere
PAD = 16             # marginea ferestrei; spațiile urmează scala 4/8/12/16/24

FALLBACK_FAMILY = "Segoe UI"
_FONT_FILES = ("IBMPlexSans-Regular.ttf", "IBMPlexSans-SemiBold.ttf")
FAMILY = FALLBACK_FAMILY
FAMILY_SEMIBOLD = FALLBACK_FAMILY


def _fonts_dir():
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)   # în exe fonturile sunt lângă cod
    return os.path.join(base, "assets", "fonts")


def load_fonts(root) -> bool:
    """Încarcă IBM Plex Sans doar pentru acest proces (fără instalare în
    Windows). Dacă nu reușește, rămâne Segoe UI, care există pe orice Windows."""
    global FAMILY, FAMILY_SEMIBOLD
    if sys.platform != "win32":
        return False
    import ctypes
    from tkinter import font as tkfont
    fr_private = 0x10
    loaded = 0
    for name in _FONT_FILES:
        path = os.path.join(_fonts_dir(), name)
        if os.path.isfile(path):
            loaded += ctypes.windll.gdi32.AddFontResourceExW(path, fr_private, 0) > 0
    families = set(tkfont.families(root))
    if loaded and "IBM Plex Sans" in families:
        FAMILY = "IBM Plex Sans"
        FAMILY_SEMIBOLD = ("IBM Plex Sans SemiBold" if "IBM Plex Sans SemiBold" in families
                           else "IBM Plex Sans")
        return True
    log.info("IBM Plex Sans nu s-a încărcat, rămâne %s", FALLBACK_FAMILY)
    return False


class Fonts:
    """Fonturile ferestrei. Titlurile folosesc SemiBold, nu bold sintetic."""

    def __init__(self):
        semibold = {"family": FAMILY_SEMIBOLD,
                    "weight": "normal" if FAMILY_SEMIBOLD != FAMILY else "bold"}
        self.title = ctk.CTkFont(size=SIZE_TITLE, **semibold)
        self.h2 = ctk.CTkFont(size=SIZE_H2, **semibold)
        self.body = ctk.CTkFont(family=FAMILY, size=SIZE_BODY)
        self.body_strong = ctk.CTkFont(size=SIZE_BODY, **semibold)
        self.small = ctk.CTkFont(family=FAMILY, size=SIZE_SMALL)
        self.mono = ctk.CTkFont(family="Consolas", size=SIZE_SMALL)


def button(parent, fonts, text, command, kind="secondary", **kw):
    """Ierarhia butoanelor: unul principal pe ecran (accent), secundare
    (contur) și terțiare (doar text, ca un link)."""
    if kind == "primary":
        style = dict(fg_color=C["accent"], hover_color=C["accent_hover"],
                     text_color=C["on_accent"], text_color_disabled=C["muted"],
                     font=fonts.body_strong, height=44)
    elif kind == "link":
        style = dict(fg_color="transparent", hover_color=C["surface_alt"],
                     text_color=C["accent_text"], font=fonts.body, height=30, width=40)
    else:
        style = dict(fg_color="transparent", hover_color=C["surface_alt"],
                     text_color=C["text"], border_width=1, border_color=C["border_ctrl"],
                     font=fonts.body, height=36)
    style.update(kw)
    cls = PrimaryButton if kind == "primary" else ctk.CTkButton
    return cls(parent, text=text, command=command, corner_radius=RADIUS_CTRL, **style)


class PrimaryButton(ctk.CTkButton):
    """customtkinter schimbă doar culoarea textului la „disabled”; fundalul
    accent rămânea și butonul părea apăsabil. Dezactivat, devine gri."""

    def configure(self, require_redraw=False, **kwargs):
        if "state" in kwargs and "fg_color" not in kwargs:
            kwargs["fg_color"] = C["accent"] if kwargs["state"] == "normal" else C["surface_alt"]
        super().configure(require_redraw=require_redraw, **kwargs)


def option_menu(parent, fonts, values, command, width=260):
    return ctk.CTkOptionMenu(
        parent, values=values, command=command, width=width, height=34,
        font=fonts.body, dropdown_font=fonts.body, corner_radius=RADIUS_CTRL,
        fg_color=C["surface_alt"], button_color=C["surface_alt"],
        button_hover_color=C["border"], text_color=C["text"],
        text_color_disabled=C["muted"], dropdown_fg_color=C["surface"],
        dropdown_text_color=C["text"], dropdown_hover_color=C["surface_alt"])


def switch(parent, fonts, text, command=None):
    return ctk.CTkSwitch(parent, text=text, onvalue=1, offvalue=0, command=command,
                         font=fonts.body, text_color=C["text"],
                         text_color_disabled=C["muted"], progress_color=C["accent"],
                         button_color=C["surface"], button_hover_color=C["surface_alt"],
                         fg_color=C["border_ctrl"])


def entry(parent, fonts, width=200, placeholder=""):
    return ctk.CTkEntry(parent, width=width, height=34, border_width=1,
                        border_color=C["border_ctrl"], fg_color=C["surface"],
                        text_color=C["text"], font=fonts.body, corner_radius=RADIUS_CTRL,
                        placeholder_text=placeholder, placeholder_text_color=C["muted"])


def label(parent, fonts, text, kind="body", **kw):
    style = {"body": (fonts.body, C["text"]), "small": (fonts.small, C["muted"]),
             "h2": (fonts.h2, C["text"]), "title": (fonts.title, C["text"]),
             "strong": (fonts.body_strong, C["text"])}[kind]
    return ctk.CTkLabel(parent, text=text, font=style[0], text_color=style[1],
                        anchor="w", justify="left", **kw)


# ------------------------------------------------------------ tastatură
# Widgeturile customtkinter sunt desenate pe un Canvas, iar Tk nu dă focus
# unui Canvas: fără asta Tab nu ajunge la niciun buton. Canvasul primește
# focus, chenarul de focus (highlight) e culoarea de accent, iar Space și
# Enter fac ce face clicul.

FOCUS_RING = 2


def _activator(widget):
    if isinstance(widget, (ctk.CTkSwitch, ctk.CTkCheckBox)):
        return widget.toggle
    if isinstance(widget, ctk.CTkOptionMenu):
        return widget._open_dropdown_menu
    if isinstance(widget, (ctk.CTkButton, ctk.CTkRadioButton)):
        return widget.invoke
    return None


def _ring_background(canvas):
    # în afara focusului chenarul are culoarea fundalului, deci nu se vede
    try:
        canvas.configure(highlightbackground=canvas.cget("bg"))
    except Exception:   # widget distrus între timp
        pass


def enable_keyboard(container):
    """Face focusabile toate butoanele, comutatoarele, bifele și listele din
    container (și din copii). Se poate apela de mai multe ori: la a doua
    trecere doar împrospătează culoarea de fundal a chenarului (după
    schimbarea temei)."""
    # tkinter.Misc direct: CTkTabview își ascunde bara de file din winfo_children()
    for widget in tkinter.Misc.winfo_children(container):
        enable_keyboard(widget)
        activate = _activator(widget)
        canvas = getattr(widget, "_canvas", None)
        if activate is None or canvas is None:
            continue
        if not getattr(widget, "_kbd_ready", False):
            widget._kbd_ready = True
            canvas.configure(takefocus=1, highlightthickness=FOCUS_RING)

            def on_key(_event, run=activate, w=widget):
                if str(w.cget("state")) != "disabled":
                    run()
                return "break"

            canvas.bind("<space>", on_key)
            canvas.bind("<Return>", on_key)
            canvas.bind("<FocusOut>", lambda e, c=canvas: _ring_background(c), add="+")
        # C["accent"] are o culoare pentru tema luminoasă și una pentru cea întunecată
        canvas.configure(highlightcolor=widget._apply_appearance_mode(C["accent"]))
        _ring_background(canvas)
