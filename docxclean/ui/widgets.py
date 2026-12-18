"""Piesele comune ale paginilor, în felul aplicațiilor Windows: titlul paginii,
bara de comenzi, rândurile de setări (card cu titlu, explicație și control în
dreapta), butoane cu iconiță, notificarea din colțul ecranului."""

import tkinter as tk

import customtkinter as ctk

from . import theme
from .icons import icon
from .theme import C, PAD_PAGE, label


def page_frame(parent):
    """Zona de conținut a unei pagini (derulabilă)."""
    frame = ctk.CTkScrollableFrame(parent, fg_color=C["page"], corner_radius=0)
    return frame


def page_title(parent, fonts, text, sub=None):
    head = ctk.CTkFrame(parent, fg_color="transparent")
    head.pack(fill="x", padx=PAD_PAGE, pady=(PAD_PAGE - 4, 8))
    ctk.CTkLabel(head, text=text, font=fonts.page, text_color=C["text"],
                 anchor="w").pack(side="left")
    if sub:
        label(parent, fonts, sub, kind="small", wraplength=760).pack(
            fill="x", padx=PAD_PAGE, pady=(0, 8))
    return head


def section(parent, fonts, text):
    lab = label(parent, fonts, text, kind="strong")
    lab.pack(fill="x", padx=PAD_PAGE, pady=(16, 6))
    return lab


def icon_button(parent, fonts, text, command, name=None, kind="secondary", **kw):
    """Buton cu iconiță Fluent în stânga. kind ca la theme.button."""
    color = "on_accent" if kind == "primary" else "accent_text" if kind == "link" else "text"
    img = icon(name, 16, color) if name else None
    style = {"height": 32} if kind != "primary" else {"height": 34}
    style.update(kw)
    btn = theme.button(parent, fonts, text, command, kind=kind, image=img,
                       compound="left", **style)
    return btn


def command_bar(parent):
    bar = ctk.CTkFrame(parent, fg_color="transparent")
    bar.pack(fill="x", padx=PAD_PAGE, pady=(0, 8))
    return bar


def card(parent, fonts, title, sub="", icon_name=None, pack=True):
    """Rândul de setări al Windows 11: titlu, explicație, control în dreapta
    (se pune în card.right)."""
    frame = ctk.CTkFrame(parent, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                         border_width=1, border_color=C["border"])
    if pack:
        frame.pack(fill="x", padx=PAD_PAGE, pady=(0, 4))
    if icon_name:
        ctk.CTkLabel(frame, text="", image=icon(icon_name, 20)).pack(
            side="left", padx=(16, 0), pady=12)
    text = ctk.CTkFrame(frame, fg_color="transparent")
    text.pack(side="left", fill="x", expand=True, padx=16, pady=10)
    frame.title = label(text, fonts, title)
    frame.title.pack(fill="x")
    frame.sub = label(text, fonts, sub, kind="small", wraplength=520)
    if sub:
        frame.sub.pack(fill="x")
    frame.right = ctk.CTkFrame(frame, fg_color="transparent")
    frame.right.pack(side="right", padx=16)
    return frame


def pill(parent, fonts, text, kind="muted"):
    """Eticheta de stare: culoarea e doar întărire, textul spune starea."""
    colors = {"danger": C["danger"], "warning": C["warning"], "success": C["success"],
              "accent": C["accent_text"], "muted": C["muted"]}
    return ctk.CTkLabel(parent, text=text, font=fonts.small, text_color=colors.get(kind, C["muted"]),
                        anchor="w")


def divider(parent, pady=8):
    line = ctk.CTkFrame(parent, height=1, fg_color=C["border"], corner_radius=0)
    line.pack(fill="x", padx=PAD_PAGE, pady=pady)
    return line


def empty_state(parent, fonts, title, text, action=None):
    """Pagină fără date: ce să faci mai departe."""
    box = ctk.CTkFrame(parent, fg_color="transparent")
    box.pack(fill="x", padx=PAD_PAGE, pady=24)
    label(box, fonts, title, kind="h2").pack(fill="x")
    label(box, fonts, text, kind="small", wraplength=600).pack(fill="x", pady=(4, 8))
    if action:
        text, command, name = action
        icon_button(box, fonts, text, command, name, kind="primary").pack(anchor="w")
    return box


def style_tile(parent, fonts, key, spec, selected, on_click):
    """Miniatura stilului: bara de navigare, pagina și butonul de accent."""
    colors = spec["colors"]
    mode = 0 if ctk.get_appearance_mode() == "Light" else 1
    box = ctk.CTkFrame(parent, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                       border_width=2 if selected else 1,
                       border_color=C["accent"] if selected else C["border"])
    mini = tk.Canvas(box, width=150, height=86, highlightthickness=0,
                     bg=colors["bg"][mode], cursor="hand2")
    mini.pack(padx=8, pady=(8, 4))
    mini.create_rectangle(44, 6, 146, 82, fill=colors["page"][mode],
                          outline=colors["border"][mode])
    for i in range(4):
        y = 14 + i * 14
        if i == 0:
            mini.create_rectangle(6, y - 4, 40, y + 6, fill=colors["surface_alt"][mode],
                                  outline="")
            if spec["nav_bar"]:
                mini.create_rectangle(6, y - 2, 8, y + 4, fill=colors["accent"][mode],
                                      outline="")
        mini.create_rectangle(12, y, 36, y + 2, fill=colors["muted"][mode], outline="")
    mini.create_rectangle(52, 14, 110, 18, fill=colors["text"][mode], outline="")
    mini.create_rectangle(52, 28, 138, 52, fill=colors["surface"][mode],
                          outline=colors["border"][mode])
    mini.create_rectangle(104, 62, 138, 74, fill=colors["accent"][mode], outline="")
    name = label(box, fonts, spec["label"], kind="strong" if selected else "body")
    name.configure(anchor="center", cursor="hand2")
    name.pack(fill="x", pady=(0, 8))
    for widget in (box, mini, name):
        widget.bind("<Button-1>", lambda e, k=key: on_click(k))
    return box


# --- notificarea din colțul ecranului ---------------------------------------------

class Toast:
    """Notificare mică în colțul din dreapta jos, peste celelalte ferestre, care
    dispare singură. Se folosește când lucrul se termină cu fereastra ascunsă
    (tavă, fereastra mini) sau în spatele altor programe."""

    LIFETIME_MS = 7000

    def __init__(self, root, fonts, title, text, actions=()):
        self.win = tk.Toplevel(root)
        self.win.withdraw()
        self.win.overrideredirect(True)
        self.win.attributes("-topmost", True)
        mode = ctk.get_appearance_mode()
        pick = 0 if mode == "Light" else 1
        bg = C["surface"][pick]
        self.win.configure(bg=C["border_ctrl"][pick])
        body = tk.Frame(self.win, bg=bg, padx=16, pady=12)
        body.pack(fill="both", expand=True, padx=1, pady=1)
        family = theme.FAMILY
        tk.Label(body, text=title, bg=bg, fg=C["text"][pick], anchor="w", justify="left",
                 font=(family, 11, "bold")).pack(fill="x")
        tk.Label(body, text=text, bg=bg, fg=C["muted"][pick], anchor="w", justify="left",
                 wraplength=300, font=(family, 10)).pack(fill="x", pady=(2, 0))
        row = tk.Frame(body, bg=bg)
        row.pack(fill="x", pady=(8, 0))
        for text_, command in actions:
            tk.Button(row, text=text_, relief="flat", bg=C["accent"][pick],
                      fg=C["on_accent"][pick], activebackground=C["accent_hover"][pick],
                      font=(family, 10), padx=10,
                      command=lambda c=command: (c(), self.close())).pack(side="left", padx=(0, 6))
        tk.Button(row, text="Închide", relief="flat", bg=C["surface_alt"][pick],
                  fg=C["text"][pick], font=(family, 10), padx=10,
                  command=self.close).pack(side="left")
        self.win.update_idletasks()
        w, h = 360, self.win.winfo_reqheight()
        x = self.win.winfo_screenwidth() - w - 16
        y = self.win.winfo_screenheight() - h - 64
        self.win.geometry(f"{w}x{h}+{x}+{y}")
        self.win.deiconify()
        self.win.after(self.LIFETIME_MS, self.close)

    def close(self):
        try:
            self.win.destroy()
        except tk.TclError:
            pass
