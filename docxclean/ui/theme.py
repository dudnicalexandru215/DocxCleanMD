"""Tokenii de design ai interfeței: culori, fonturi, dimensiuni, butoane.

Nicio culoare sau dimensiune nu se scrie direct în ferestre, doar de aici.
Fiecare culoare e o pereche (temă luminoasă, temă întunecată); contrastul e
verificat după WCAG AA (text ≥ 4.5:1, marginea controalelor ≥ 3:1).

Stilul ferestrei (Windows 11, 10, 7 sau XP) schimbă culorile, colțurile și
fontul; se alege în Setări › Aspect și la instalare. Programul rulează doar pe
Windows 10/11, stilurile vechi sunt doar aspectul. Stilul și accentul se
aplică înainte de construirea ferestrei (use_style), fiindcă customtkinter
copiază culorile în fiecare widget; la schimbare fereastra se reconstruiește.
"""

import os
import sys
import tkinter

import customtkinter as ctk

from ..core.config import PROJECT_DIR, log

# culorile fiecărui stil; cheile sunt aceleași peste tot
#   bg: fundalul ferestrei și al panoului de navigare; page: zona de conținut
#   surface: carduri și liste; surface_alt: hover și rânduri selectate
#   border: linii decorative; border_ctrl: marginea câmpurilor (≥ 3:1)
STYLES = {
    "win11": {
        "label": "Windows 11", "family": "Segoe UI Variable Text", "fallback": "Segoe UI",
        "r_ctrl": 4, "r_panel": 8, "nav_bar": True,
        "colors": {
            "bg":          ("#f3f3f3", "#202020"),
            "page":        ("#f9f9f9", "#272727"),
            "surface":     ("#fdfdfd", "#2d2d2d"),
            "surface_alt": ("#eaeaea", "#383838"),
            "border":      ("#e5e5e5", "#3a3a3a"),
            "border_ctrl": ("#8a8a8a", "#9a9a9a"),
            "text":        ("#1b1b1b", "#ffffff"),
            "muted":       ("#5c5c5c", "#c5c5c5"),
            "danger":      ("#c42b1c", "#ff99a4"),
            "warning":     ("#8a5300", "#fce100"),
            "success":     ("#0f7b0f", "#6ccb5f"),
            "on_accent":   ("#ffffff", "#000000"),
            "accent":      ("#005fb8", "#60cdff"),
            "accent_hover": ("#1a6fc0", "#4cc2ff"),
            "accent_text": ("#005fb8", "#60cdff"),
        },
    },
    "win10": {
        "label": "Windows 10", "family": "Segoe UI", "fallback": "Segoe UI",
        "r_ctrl": 0, "r_panel": 0, "nav_bar": True,
        "colors": {
            "bg":          ("#f2f2f2", "#1f1f1f"),
            "page":        ("#ffffff", "#000000"),
            "surface":     ("#ffffff", "#1f1f1f"),
            "surface_alt": ("#e6e6e6", "#333333"),
            "border":      ("#e6e6e6", "#333333"),
            "border_ctrl": ("#767676", "#9a9a9a"),
            "text":        ("#000000", "#ffffff"),
            "muted":       ("#5d5d5d", "#c2c2c2"),
            "danger":      ("#c50f1f", "#ff99a4"),
            "warning":     ("#8a5300", "#fce100"),
            "success":     ("#107c10", "#6ccb5f"),
            "on_accent":   ("#ffffff", "#000000"),
            "accent":      ("#0078d4", "#429ce3"),
            "accent_hover": ("#106ebe", "#5aa9e6"),
            "accent_text": ("#005a9e", "#76b9ed"),
        },
    },
    "win7": {
        "label": "Windows 7", "family": "Segoe UI", "fallback": "Segoe UI",
        "r_ctrl": 3, "r_panel": 4, "nav_bar": False,
        "colors": {
            "bg":          ("#dfe9f5", "#1b2633"),
            "page":        ("#f0f0f0", "#232b35"),
            "surface":     ("#ffffff", "#2b3440"),
            "surface_alt": ("#dcebfc", "#34506f"),
            "border":      ("#d5dfe5", "#3c4855"),
            "border_ctrl": ("#707070", "#8b97a5"),
            "text":        ("#1e1e1e", "#f0f0f0"),
            "muted":       ("#4f5b66", "#b6c2cf"),
            "danger":      ("#b3261e", "#ff8a80"),
            "warning":     ("#7a5600", "#f0c050"),
            "success":     ("#2d7d2d", "#7fcf7f"),
            "on_accent":   ("#ffffff", "#0b1a2b"),
            "accent":      ("#1e5aa8", "#6fa8e8"),
            "accent_hover": ("#174a8c", "#85b6ec"),
            "accent_text": ("#1e5aa8", "#8cbcf0"),
        },
    },
    "xp": {
        "label": "Windows XP", "family": "Tahoma", "fallback": "Tahoma",
        "r_ctrl": 3, "r_panel": 3, "nav_bar": False,
        "colors": {
            "bg":          ("#d6dff7", "#1a2540"),
            "page":        ("#ece9d8", "#2a2a24"),
            "surface":     ("#ffffff", "#34342c"),
            "surface_alt": ("#c1d2ee", "#3d4c78"),
            "border":      ("#cbc7b8", "#4a4a40"),
            "border_ctrl": ("#7f9db9", "#8fa8c8"),
            "text":        ("#000000", "#f4f2e8"),
            "muted":       ("#4d4d4d", "#c4c1b2"),
            "danger":      ("#b3261e", "#ff8a80"),
            "warning":     ("#7a5600", "#f0c050"),
            "success":     ("#2d7d1a", "#86d36a"),
            "on_accent":   ("#ffffff", "#0d1a3a"),
            "accent":      ("#215dc6", "#7ba2e7"),
            "accent_hover": ("#1a4ca6", "#90b2ec"),
            "accent_text": ("#215dc6", "#9bb8ee"),
        },
    },
}
DEFAULT_STYLE = "win11"

# accente opționale peste culorile stilului (Setări › Aspect)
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
ACCENT_LABELS = {"stil": "Culoarea stilului", "verde": "Verde", "albastru": "Albastru",
                 "turcoaz": "Turcoaz", "grafit": "Grafit"}

C = dict(STYLES[DEFAULT_STYLE]["colors"])
STYLE = DEFAULT_STYLE


def use_style(name: str, accent: str = "stil"):
    """Stilul ferestrei și, opțional, alt accent decât cel al stilului."""
    global STYLE, RADIUS_CTRL, RADIUS_PANEL, FAMILY, FAMILY_SEMIBOLD
    STYLE = name if name in STYLES else DEFAULT_STYLE
    spec = STYLES[STYLE]
    C.clear()
    C.update(spec["colors"])
    if accent in ACCENTS:
        C.update(ACCENTS[accent])
    RADIUS_CTRL, RADIUS_PANEL = spec["r_ctrl"], spec["r_panel"]
    FAMILY = FAMILY_SEMIBOLD = spec["family"]


def use_accent(name: str):
    """Compatibilitate: accentul peste stilul curent."""
    use_style(STYLE, name)


def resolve_family(root):
    """Fontul stilului, dacă există pe acest Windows; altfel varianta de rezervă
    (Segoe UI Variable e doar pe Windows 11)."""
    global FAMILY, FAMILY_SEMIBOLD
    from tkinter import font as tkfont
    families = set(tkfont.families(root))
    spec = STYLES[STYLE]
    FAMILY = spec["family"] if spec["family"] in families else spec["fallback"]
    semibold = spec["family"].replace(" Text", " Display") + " Semibold"
    FAMILY_SEMIBOLD = (semibold if semibold in families else
                       "Segoe UI Semibold" if "Segoe UI Semibold" in families and STYLE != "xp"
                       else FAMILY)


# Scară tipografică cu un singur multiplicator (1.2): 12 / 14 / 17 / 20, plus 28 pentru titlul paginii
SIZE_SMALL, SIZE_BODY, SIZE_H2, SIZE_TITLE, SIZE_PAGE = 12, 14, 17, 20, 28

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


RADIUS_CTRL = 4      # butoane, câmpuri (stilul îl schimbă)
RADIUS_PANEL = 8     # carduri, liste
PAD = 16             # marginea ferestrei; spațiile urmează scala 4/8/12/16/24
PAD_PAGE = 24        # marginea zonei de conținut

FALLBACK_FAMILY = "Segoe UI"
_FONT_FILES = ("IBMPlexSans-Regular.ttf", "IBMPlexSans-SemiBold.ttf")
FAMILY = FALLBACK_FAMILY
FAMILY_SEMIBOLD = FALLBACK_FAMILY
PLEX = None    # IBM Plex Sans, dacă s-a încărcat: rămâne pentru previzualizarea A4


def _fonts_dir():
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)   # în exe fonturile sunt lângă cod
    return os.path.join(base, "assets", "fonts")


def load_fonts(root) -> bool:
    """Încarcă IBM Plex Sans doar pentru acest proces (fără instalare în
    Windows). Dacă nu reușește, rămâne Segoe UI, care există pe orice Windows."""
    global PLEX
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
        PLEX = "IBM Plex Sans"
        return True
    log.info("IBM Plex Sans nu s-a încărcat, rămâne %s", FALLBACK_FAMILY)
    return False


class Fonts:
    """Fonturile ferestrei. Titlurile folosesc SemiBold, nu bold sintetic."""

    def __init__(self):
        semibold = {"family": FAMILY_SEMIBOLD,
                    "weight": "normal" if FAMILY_SEMIBOLD != FAMILY else "bold"}
        self.page = ctk.CTkFont(size=SIZE_PAGE, **semibold)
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
        small = isinstance(widget, ctk.CTkCheckBox)
        if not getattr(widget, "_kbd_ready", False):
            widget._kbd_ready = True
            # bifa are canvasul cât pătratul: chenarul de focus i-ar tăia marginile,
            # așa că la ea focusul se vede pe conturul pătratului
            canvas.configure(takefocus=1, highlightthickness=0 if small else FOCUS_RING)
            if small:
                normal = widget.cget("border_color")
                canvas.bind("<FocusIn>", lambda e, w=widget: w.configure(
                    border_color=C["accent"]), add="+")
                canvas.bind("<FocusOut>", lambda e, w=widget, b=normal: w.configure(
                    border_color=b), add="+")

            def on_key(_event, run=activate, w=widget):
                if str(w.cget("state")) != "disabled":
                    run()
                return "break"

            canvas.bind("<space>", on_key)
            canvas.bind("<Return>", on_key)
            canvas.bind("<FocusOut>", lambda e, c=canvas: _ring_background(c), add="+")
        if small:
            continue
        # C["accent"] are o culoare pentru tema luminoasă și una pentru cea întunecată
        canvas.configure(highlightcolor=widget._apply_appearance_mode(C["accent"]))
        _ring_background(canvas)
