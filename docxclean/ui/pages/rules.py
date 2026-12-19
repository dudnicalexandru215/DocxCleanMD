"""Pagina „Reguli”: ce marchează verificarea și lista proprie de expresii
(formule tipice AI, clișee interzise de profesor)."""

import customtkinter as ctk

from ...check.finder import KINDS
from ...workspace.settings import clean_min_words, clean_phrases, clean_words
from ..theme import PAD_PAGE, C, entry, label, option_menu
from ..widgets import card, icon_button, page_title, section
from .base import Page

# propuneri: formule frecvente în textele generate, în română
SUGGESTED = ("este important de menționat", "în concluzie", "joacă un rol crucial",
             "în era digitală", "nu în ultimul rând", "în lumea de astăzi",
             "un aspect esențial", "merită subliniat")


class RulesPage(Page):
    def build(self):
        page_title(self.frame, self.fonts, "Reguli",
                   "Ce caută „Găsește greșelile”. Se aplică la Verificare și la Grupe.")
        section(self.frame, self.fonts, "Tipurile de locuri marcate")
        self.boxes = {}
        chosen = set(self.settings.get("finder", "kinds"))
        for kind, (text, color, _hl) in KINDS.items():
            row = card(self.frame, self.fonts, text)
            ctk.CTkFrame(row, width=4, corner_radius=2, fg_color=color).place(
                x=0, rely=0.2, relheight=0.6)
            box = ctk.CTkSwitch(row.right, text="", onvalue=1, offvalue=0, width=44,
                                progress_color=C["accent"], fg_color=C["border_ctrl"],
                                button_color=C["surface"], command=self.save_kinds)
            if kind in chosen:
                box.select()
            box.pack()
            self.boxes[kind] = box
        row = card(self.frame, self.fonts, "Ortografia (dicționarul românesc)",
                   "Parte din „Greșeală de scriere”. Oprește-o pentru lucrări în rusă sau engleză.")
        self.spelling = ctk.CTkSwitch(row.right, text="", onvalue=1, offvalue=0, width=44,
                                      progress_color=C["accent"], fg_color=C["border_ctrl"],
                                      button_color=C["surface"], command=self.save_spelling)
        if self.settings.get("finder", "spelling"):
            self.spelling.select()
        self.spelling.pack()
        row = card(self.frame, self.fonts, "Căutare pe internet (Wikipedia)",
                   "Câteva propoziții din lucrare se caută exact în Wikipedia; în raport fiecare "
                   "are și un link „Caută în Google”. Bucățile acestea pleacă pe internet.")
        self.web = ctk.CTkSwitch(row.right, text="", onvalue=1, offvalue=0, width=44,
                                 progress_color=C["accent"], fg_color=C["border_ctrl"],
                                 button_color=C["surface"], command=self.save_web)
        if self.settings.get("finder", "web"):
            self.web.select()
        self.web.pack()
        row = card(self.frame, self.fonts, "Text prea scurt",
                   "Sub atâtea cuvinte programul întreabă înainte de verificare, iar raportul "
                   "spune că semnele sunt mai puțin sigure. 0 oprește întrebarea.")
        self.min_words = entry(row.right, self.fonts, width=80)
        self.min_words.insert(0, str(self.settings.get("finder", "min_words")))
        self.min_words.pack()
        self.min_words.bind("<FocusOut>", lambda e: self.save_min_words())
        self.min_words.bind("<Return>", lambda e: self.save_min_words())
        self.kinds_error = ctk.CTkLabel(self.frame, text="", font=self.fonts.small,
                                        text_color=C["danger"], anchor="w")
        self.kinds_error.pack(fill="x", padx=PAD_PAGE)

        section(self.frame, self.fonts, "Cuvintele mele")
        label(self.frame, self.fonts, "Cuvinte pe care ortografia nu le marchează: nume de "
              "persoane și firme, termeni de specialitate. Despărțite prin spațiu, virgulă sau "
              "rând nou; literele mari nu contează.", kind="small", wraplength=700).pack(
            fill="x", padx=PAD_PAGE, pady=(0, 8))
        self.words = ctk.CTkTextbox(self.frame, height=80, font=self.fonts.body, border_width=1,
                                    border_color=C["border_ctrl"], fg_color=C["surface"],
                                    text_color=C["text"], wrap="word")
        self.words.insert("1.0", " ".join(self.settings.get("rules", "words")))
        self.words.pack(fill="x", padx=PAD_PAGE)
        self.words.bind("<FocusOut>", lambda e: self.save_words())
        self.words_note = label(self.frame, self.fonts, "", kind="small")
        self.words_note.pack(fill="x", padx=PAD_PAGE, pady=(4, 8))

        section(self.frame, self.fonts, "Expresiile tale")
        label(self.frame, self.fonts, "Fiecare apariție se marchează în raport ca „expresie din "
              "lista ta”, fără să conteze literele mari. Nu se caută în blocurile de cod.",
              kind="small", wraplength=700).pack(fill="x", padx=PAD_PAGE, pady=(0, 8))
        add = ctk.CTkFrame(self.frame, fg_color="transparent")
        add.pack(fill="x", padx=PAD_PAGE, pady=(0, 8))
        self.field = entry(add, self.fonts, width=360, placeholder="Expresie nouă")
        self.field.pack(side="left")
        self.field.bind("<Return>", lambda e: self.add(self.field.get()))
        self.kind_menu = option_menu(add, self.fonts, [KINDS[k][0] for k in KINDS], None,
                                     width=200)
        self.kind_menu.set(KINDS["ai_style"][0])
        self.kind_menu.pack(side="left", padx=(8, 0))
        icon_button(add, self.fonts, "Adaugă", lambda: self.add(self.field.get()), "add").pack(
            side="left", padx=(8, 0))
        self.list = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.list.pack(fill="x")
        section(self.frame, self.fonts, "Propuneri")
        self.suggest = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.suggest.pack(fill="x", padx=PAD_PAGE, pady=(0, PAD_PAGE))

    @property
    def phrases(self):
        return list(self.settings.get("rules", "phrases"))

    def refresh(self):
        self.clear(self.list)
        phrases = self.phrases
        if not phrases:
            label(self.list, self.fonts, "Lista e goală.", kind="small").pack(
                fill="x", padx=PAD_PAGE)
        for item in phrases:
            row = card(self.list, self.fonts, f"„{item['text']}”", KINDS[item["kind"]][0])
            icon_button(row.right, self.fonts, "", lambda t=item["text"]: self.remove(t),
                        "delete", kind="link", width=32).pack()
        self.clear(self.suggest)
        have = {p["text"].lower() for p in phrases}
        rest = [s for s in SUGGESTED if s not in have]
        if not rest:
            label(self.suggest, self.fonts, "Toate propunerile sunt deja în listă.",
                  kind="small").pack(anchor="w")
        for i, phrase in enumerate(rest):
            icon_button(self.suggest, self.fonts, phrase, lambda p=phrase: self.add(p), "add",
                        height=28).grid(row=i // 3, column=i % 3, sticky="w", padx=(0, 6),
                                        pady=3)

    def add(self, text):
        name = self.kind_menu.get()
        kind = next((k for k, v in KINDS.items() if v[0] == name), "ai_style")
        phrases = clean_phrases(self.phrases + [{"text": text, "kind": kind}])
        self.settings.set("rules", "phrases", phrases)
        self.field.delete(0, "end")
        self.refresh()
        self.app.refresh_pages("check")

    def remove(self, text):
        self.settings.set("rules", "phrases", [p for p in self.phrases if p["text"] != text])
        self.refresh()
        self.app.refresh_pages("check")

    def save_words(self):
        words = clean_words(self.words.get("1.0", "end"))
        if words == list(self.settings.get("rules", "words")):
            return
        self.settings.set("rules", "words", words)
        self.words_note.configure(text=f"Salvat: {len(words)} cuvinte.")
        self.app.refresh_pages("check")

    def save_min_words(self):
        value = clean_min_words(self.min_words.get().strip(), -1)
        if value < 0:
            self.min_words.delete(0, "end")
            self.min_words.insert(0, str(self.settings.get("finder", "min_words")))
            self.app.set_status("Scrie un număr de cuvinte, de exemplu 300.", kind="warning")
            return
        self.settings.set("finder", "min_words", value)
        self.min_words.delete(0, "end")
        self.min_words.insert(0, str(value))

    def save_web(self):
        self.settings.set("finder", "web", bool(self.web.get()))
        self.app.refresh_pages("check")

    def save_spelling(self):
        self.settings.set("finder", "spelling", bool(self.spelling.get()))
        self.app.refresh_pages("check")

    def save_kinds(self):
        kinds = [k for k, box in self.boxes.items() if box.get()]
        if not kinds:
            self.kinds_error.configure(text="Lasă pornit cel puțin un tip.")
            return
        self.kinds_error.configure(text="")
        self.settings.set("finder", "kinds", kinds)
        self.app.refresh_pages("check")
