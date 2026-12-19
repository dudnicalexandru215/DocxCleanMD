"""Pagina „Grupe”: grupe, studenți și folderul fiecărui student cu lucrările lui.

Pe grupă: temele, matricea textului comun dintre ultimele lucrări ale studenților
(la tema aleasă sau la toate). Pe student: lucrările pe teme, cu verdictul
verificării, lucrările scrise în alt stil decât restul și compararea ultimelor
două versiuni.
"""

import os
from datetime import datetime
from tkinter import filedialog

import customtkinter as ctk

from ...check.finder import check_file
from ...compare.archive import HIGH_SHARE, archive_dir
from ...compare.similarity import compare_group, compare_versions
from ...core.readers import CHECK_EXTS
from ...workspace import groups as G
from .. import theme
from ..theme import PAD_PAGE, C, entry, label, option_menu
from ..widgets import card, empty_state, icon_button, page_title
from .base import Page
from .compare import matrix_grid
from .documents import CHECK_STEPS, RISK, _archive, confirm_short

LANG_NAMES_RO = {"ro": "română", "ru": "rusă"}
ALL_THEMES = "Toate lucrările"
NO_THEME = "Fără temă"


def report_text(report) -> str:
    return " ".join(p["text"] for p in report.get("paragraphs", []))


class GroupsPage(Page):
    scroll = False

    def build(self):
        self.group = None
        self.student = None
        self.matrix = {}          # grupă -> {(a, b): procent}
        self.show_archived = False  # lista grupelor arhivate, deschisă la cerere
        self.theme = None           # tema aleasă în grupă: None = toate, „” = fără temă
        self.frame.grid_columnconfigure(2, weight=1)
        self.frame.grid_rowconfigure(1, weight=1)
        top = ctk.CTkFrame(self.frame, fg_color="transparent")
        top.grid(row=0, column=0, columnspan=3, sticky="ew")
        head = page_title(top, self.fonts, "Grupe")
        self.root_label = label(top, self.fonts, "", kind="small")
        self.root_label.pack(fill="x", padx=PAD_PAGE, pady=(0, 8))
        icon_button(head, self.fonts, "Schimbă folderul", self.choose_root, "folder").pack(
            side="right")
        icon_button(head, self.fonts, "Deschide în Explorer", self.open_root, "open").pack(
            side="right", padx=(0, 6))
        icon_button(head, self.fonts, "Arhiva lucrărilor", self.open_archive, "history").pack(
            side="right", padx=(0, 6))
        self.groups_col = self._column(0, "Grupe", "Grupă nouă", self.add_group)
        self.students_col = self._column(1, "Studenți", "Student nou", self.add_student)
        self.detail = ctk.CTkScrollableFrame(self.frame, fg_color="transparent", corner_radius=0)
        self.detail.grid(row=1, column=2, sticky="nsew", padx=(0, PAD_PAGE))

    @property
    def root(self):
        return self.settings.get("groups_dir") or G.default_root()

    def _column(self, col, title, add_text, add_command):
        box = ctk.CTkFrame(self.frame, fg_color=C["surface"], corner_radius=theme.RADIUS_PANEL,
                           border_width=1, border_color=C["border"], width=220)
        box.grid(row=1, column=col, sticky="ns", padx=(PAD_PAGE if col == 0 else 0, 8),
                 pady=(0, PAD_PAGE))
        box.grid_propagate(False)
        box.pack_propagate(False)
        label(box, self.fonts, title, kind="strong").pack(fill="x", padx=12, pady=(10, 4))
        new = ctk.CTkFrame(box, fg_color="transparent")
        new.pack(side="bottom", fill="x", padx=8, pady=8)
        field = entry(new, self.fonts, width=120, placeholder=add_text)
        field.pack(side="left", fill="x", expand=True)
        field.bind("<Return>", lambda e: add_command(field))
        icon_button(new, self.fonts, "", lambda: add_command(field), "add", width=34).pack(
            side="right", padx=(6, 0))
        box.error = ctk.CTkLabel(box, text="", font=self.fonts.small, text_color=C["danger"],
                                 anchor="w")
        box.error.pack(side="bottom", fill="x", padx=12)
        box.list = ctk.CTkScrollableFrame(box, fg_color="transparent", corner_radius=0)
        box.list.pack(fill="both", expand=True, padx=4)
        return box

    def _item(self, parent, text, selected, command, name):
        from ..icons import icon
        btn = ctk.CTkButton(parent, text=text, anchor="w", image=icon(name, 16), compound="left",
                            font=self.fonts.body, height=32, corner_radius=theme.RADIUS_CTRL,
                            fg_color=C["surface_alt"] if selected else "transparent",
                            hover_color=C["surface_alt"], text_color=C["text"], command=command)
        btn.pack(fill="x", pady=1)
        return btn

    # ---- date
    def refresh(self):
        self.root_label.configure(text=f"Folderul grupelor: {self.root}")
        groups = G.list_groups(self.root)
        archived = G.list_groups(self.root, archived=True)
        if self.group not in groups + archived:
            self.group, self.student = (groups[0] if groups else None), None
        self.clear(self.groups_col.list)
        for g in groups:
            text = g + ("  · RU" if G.group_lang(self.root, g) == "ru" else "")
            self._item(self.groups_col.list, text, g == self.group and not self.student,
                       lambda g=g: self.pick(g, None), "group")
        if archived:
            arrow = "▾" if self.show_archived else "▸"
            icon_button(self.groups_col.list, self.fonts, f"{arrow} Arhivate ({len(archived)})",
                        self.toggle_archived, kind="link").pack(anchor="w", pady=(8, 2))
            if self.show_archived or self.group in archived:
                for g in archived:
                    self._item(self.groups_col.list, g, g == self.group and not self.student,
                               lambda g=g: self.pick(g, None), "history")
        self.clear(self.students_col.list)
        students = G.list_students(self.root, self.group) if self.group else []
        if self.student not in students:
            self.student = None
        for s in students:
            self._item(self.students_col.list, s, s == self.student,
                       lambda s=s: self.pick(self.group, s), "person")
        self.clear(self.detail)
        if not groups:
            empty_state(self.detail, self.fonts, "Nicio grupă încă",
                        "Scrie numele grupei în stânga jos (de exemplu TI-2241), apoi adaugă "
                        "studenții. Fiecare student are folderul lui cu lucrările.")
        elif self.student:
            self.show_student()
        else:
            self.show_group()

    def pick(self, group, student):
        if group != self.group:
            self.theme = None
        self.group, self.student = group, student
        self.refresh()

    def add_group(self, field):
        try:
            path = G.create_group(self.root, field.get())
        except (ValueError, OSError) as e:
            self.groups_col.error.configure(text=str(e))
            return
        self.groups_col.error.configure(text="")
        field.delete(0, "end")
        if not self.settings.get("groups_dir"):
            self.settings.set("groups_dir", self.root)
        self.pick(os.path.basename(path), None)

    def add_student(self, field):
        if not self.group:
            self.students_col.error.configure(text="Alege întâi grupa.")
            return
        try:
            path = G.create_student(self.root, self.group, field.get())
        except (ValueError, OSError) as e:
            self.students_col.error.configure(text=str(e))
            return
        self.students_col.error.configure(text="")
        field.delete(0, "end")
        self.pick(self.group, os.path.basename(path))

    def choose_root(self):
        folder = filedialog.askdirectory(title="Folderul în care stau grupele")
        if folder:
            self.settings.set("groups_dir", os.path.normpath(folder))
            self.group = self.student = None
            self.refresh()

    def open_root(self):
        os.makedirs(self.root, exist_ok=True)
        self.app.open_path(self.root)

    def open_archive(self):
        """Folderul pentru lucrările din anii trecuți; fiecare verificare le compară."""
        path = archive_dir(self.root)
        created = not os.path.isdir(path)
        os.makedirs(path, exist_ok=True)
        if created:
            self.app.set_status("Am creat folderul Arhiva: pune aici lucrările din anii trecuți, "
                                "fiecare verificare le compară cu lucrarea nouă.", kind="success")
        self.app.open_path(path)

    # ---- grupa
    def show_group(self):
        box = self.detail
        themes = G.list_themes(self.root, self.group)
        if self.theme is not None and self.theme != "" and self.theme not in themes:
            self.theme = None
        latest = G.latest_per_student(self.root, self.group, self.theme)
        students = G.list_students(self.root, self.group)
        page_head = ctk.CTkFrame(box, fg_color="transparent")
        page_head.pack(fill="x", pady=(0, 8))
        label(page_head, self.fonts, self.group, kind="title").pack(side="left")
        archived = G.group_info(self.root, self.group)["archived"]
        if archived:
            icon_button(page_head, self.fonts, "Readu în lucru", lambda: self.archive_group(False),
                        "sync", kind="primary").pack(side="right")
            icon_button(page_head, self.fonts, "Exportă .zip", self.export_group,
                        "open").pack(side="right", padx=(0, 6))
            label(box, self.fonts, "Grupă arhivată. Nu stă în lucru, dar fiecare lucrare nouă se "
                  "compară și cu lucrările ei: așa se vede o lucrare din anii trecuți predată "
                  "din nou sau cumpărată.", kind="small", wraplength=560).pack(fill="x", pady=(0, 8))
        else:
            icon_button(page_head, self.fonts, "Verifică tot", self.check_group, "check",
                        kind="primary").pack(side="right")
            icon_button(page_head, self.fonts, "Compară lucrările", self.compare_group,
                        "compare").pack(side="right", padx=(0, 6))
            icon_button(page_head, self.fonts, "Arhivează", lambda: self.archive_group(True),
                        "history", kind="link").pack(side="right", padx=(0, 6))
        self._themes_row(box, themes)
        where = "" if self.theme is None else f" la „{self.theme or NO_THEME}”"
        label(box, self.fonts, f"{len(students)} studenți, {len(latest)} cu lucrări{where}. "
              "Verificarea și compararea iau ultima lucrare a fiecăruia.", kind="small").pack(
            fill="x", pady=(8, 0))
        lang_row = ctk.CTkFrame(box, fg_color="transparent")
        lang_row.pack(fill="x", pady=(8, 0))
        label(lang_row, self.fonts, "Limba lucrărilor", kind="strong").pack(side="left")
        menu = option_menu(lang_row, self.fonts, list(G.GROUP_LANGS.values()), self.set_lang,
                           width=140)
        menu.set(G.GROUP_LANGS[G.group_lang(self.root, self.group)])
        menu.pack(side="left", padx=(12, 0))
        label(lang_row, self.fonts, "Dicționarul, diacriticele și părțile cerute (Introducere "
              "sau Введение) urmează limba grupei.", kind="small", wraplength=380).pack(
            side="left", padx=(12, 0))
        shares = self.matrix.get((self.group, self.theme))
        if shares and len(latest) >= 2:
            names = sorted(latest)
            label(box, self.fonts, "Text comun între studenți", kind="strong").pack(
                fill="x", pady=(16, 6))
            matrix_grid(box, self.fonts, names, shares,
                        lambda a, b: self.open_pair(latest[a], latest[b])).pack(fill="x")
        elif len(latest) >= 2:
            label(box, self.fonts, "Apasă „Compară lucrările” ca să vezi matricea.",
                  kind="small").pack(fill="x", pady=(12, 0))
        label(box, self.fonts, "Studenți", kind="strong").pack(fill="x", pady=(16, 6))
        for student in students:
            last = latest.get(student)
            n = sum(len(d) for d in G.student_documents(self.root, self.group, student).values())
            if last:
                sub = f"{n} lucrări, ultima{where}: {os.path.basename(last)}"
            else:
                sub = f"nepredată{where}" if self.theme is not None else "fără lucrări"
            saved = G.result_for(os.path.dirname(last), last) if last else None
            row = card(box, self.fonts, student, sub, icon_name="person", pack=False)
            row.pack(fill="x", pady=(0, 4))
            if saved:
                text, color, _r = RISK.get(saved["verdict_code"], RISK["none"])
                ctk.CTkLabel(row.right, text=text, font=self.fonts.small,
                             text_color=C[color]).pack(side="left", padx=(0, 8))
            icon_button(row.right, self.fonts, "Deschide", lambda s=student: self.pick(self.group, s),
                        height=28).pack(side="left")

    def _themes_row(self, box, themes):
        row = ctk.CTkFrame(box, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        label(row, self.fonts, "Tema", kind="strong").pack(side="left")
        names = [ALL_THEMES, NO_THEME] + themes
        menu = option_menu(row, self.fonts, names, self.pick_theme, width=200)
        menu.set(ALL_THEMES if self.theme is None else (self.theme or NO_THEME))
        menu.pack(side="left", padx=(12, 0))
        if self.theme:
            icon_button(row, self.fonts, "", self.remove_theme, "delete", kind="link",
                        width=32).pack(side="left", padx=(4, 0))
        field = entry(row, self.fonts, width=180, placeholder="Temă nouă")
        field.pack(side="left", padx=(12, 0))
        field.bind("<Return>", lambda e: self.add_theme(field))
        icon_button(row, self.fonts, "", lambda: self.add_theme(field), "add",
                    width=34).pack(side="left", padx=(6, 0))

    def pick_theme(self, name):
        self.theme = None if name == ALL_THEMES else ("" if name == NO_THEME else name)
        self.refresh()

    def add_theme(self, field):
        try:
            self.theme = G.add_theme(self.root, self.group, field.get())
        except (ValueError, OSError) as e:
            self.app.set_status(str(e), kind="error")
            return
        self.app.set_status(f"Tema „{self.theme}” e adăugată: fiecare student are acum un "
                            "folder pentru ea.", kind="success")
        self.refresh()

    def remove_theme(self):
        try:
            G.remove_theme(self.root, self.group, self.theme)
        except (ValueError, OSError) as e:
            self.app.set_status(str(e), kind="error")
            return
        self.app.set_status(f"Tema „{self.theme}” e scoasă din listă.", kind="success")
        self.theme = None
        self.refresh()

    def toggle_archived(self):
        self.show_archived = not self.show_archived
        self.refresh()

    def archive_group(self, archived):
        try:
            G.set_archived(self.root, self.group, archived)
        except OSError as e:
            self.app.set_status(f"Nu pot salva grupa: {e}", kind="error")
            return
        self.app.set_status(
            f"Grupa {self.group} e în arhivă: nu mai stă în lucru, dar lucrările ei se compară "
            "cu cele noi." if archived else f"Grupa {self.group} e din nou în lucru.", kind="success")
        if archived:
            self.group, self.student = None, None
        self.refresh()

    def export_group(self):
        folder = filedialog.askdirectory(title="Unde salvez copia .zip a grupei")
        if not folder:
            return
        try:
            path = G.export_group(self.root, self.group, folder)
        except OSError as e:
            self.app.set_status(f"Nu pot exporta grupa: {e}", kind="error")
            return
        self.app.set_status(f"Salvat: {os.path.basename(path)}", kind="success")
        self.app.show_in_folder(path)

    def set_lang(self, name):
        lang = next(k for k, v in G.GROUP_LANGS.items() if v == name)
        try:
            G.set_group_lang(self.root, self.group, lang)
        except OSError as e:
            self.app.set_status(f"Nu pot salva limba grupei: {e}", kind="error")
            return
        self.app.set_status(f"Grupa {self.group}: lucrările se verifică în {LANG_NAMES_RO[lang]}.",
                            kind="success")
        self.refresh()

    def check_group(self):
        latest = G.latest_per_student(self.root, self.group, self.theme)
        self._check({os.path.dirname(p): [p] for p in latest.values()})

    def compare_group(self):
        latest = G.latest_per_student(self.root, self.group, self.theme)
        if len(latest) < 2:
            self.app.set_status("Trebuie cel puțin doi studenți cu lucrări.", kind="warning")
            return
        group, chosen = self.group, self.theme

        def work(_path, progress):
            progress("compare")
            return compare_group(list(latest.values()))

        def finish(job):
            if job.outputs:
                self.matrix[(group, chosen)] = G.matrix(job.outputs[0]["pairs"], latest)
                self.app.set_status(f"Grupa {group}: matricea e gata.", kind="success")
            self.app.show_page("groups")

        self.app.enqueue("compare", f"Comparare: grupa {group}", [next(iter(latest.values()))],
                         work, [("compare", "Compar lucrările")], finish)

    def open_pair(self, a, b):
        from ...compare.similarity import write_group_report
        path, _r = write_group_report([a, b], os.path.dirname(a))
        self.app.open_path(path)

    # ---- studentul
    def show_student(self):
        box = self.detail
        folder = G.student_dir(self.root, self.group, self.student)
        by_theme = G.student_documents(self.root, self.group, self.student)
        docs = sorted((p for paths in by_theme.values() for p in paths), key=os.path.getmtime,
                      reverse=True)
        head = ctk.CTkFrame(box, fg_color="transparent")
        head.pack(fill="x", pady=(0, 4))
        label(head, self.fonts, self.student, kind="title").pack(side="left")
        by_folder = {}
        for path in docs:   # rezultatul se salvează lângă lucrare, în folderul temei ei
            by_folder.setdefault(os.path.dirname(path), []).append(path)
        icon_button(head, self.fonts, "Verifică tot", lambda: self._check(by_folder),
                    "check", kind="primary").pack(side="right")
        icon_button(head, self.fonts, "Adaugă lucrări", lambda: self.add_docs(folder),
                    "add").pack(side="right", padx=(0, 6))
        bar = ctk.CTkFrame(box, fg_color="transparent")
        bar.pack(fill="x", pady=(0, 8))
        label(bar, self.fonts, f"Grupa {self.group} · {len(docs)} lucrări", kind="small").pack(
            side="left")
        icon_button(bar, self.fonts, "Folderul studentului", lambda: self.app.open_path(folder),
                    "folder", kind="link").pack(side="right")
        if len(docs) >= 2:
            icon_button(bar, self.fonts, "Compară ultimele două", lambda: self.versions(docs[:2]),
                        "sync", kind="link").pack(side="right", padx=(0, 6))
        if not docs and len(by_theme) == 1:   # fără teme: nimic de arătat încă
            empty_state(box, self.fonts, "Nicio lucrare",
                        "Adaugă lucrările studentului: se copiază în folderul lui. Poți trage "
                        "fișierele și direct în folder din Explorer.",
                        ("Adaugă lucrări", lambda: self.add_docs(folder), "add"))
            return
        saved = {p: G.result_for(os.path.dirname(p), p) for p in docs}
        outliers = G.style_outliers({p: (r or {}).get("style") for p, r in saved.items()})
        for theme_name, paths in by_theme.items():
            if theme_name:
                self._theme_head(box, theme_name, paths)
            elif len(by_theme) > 1 and paths:
                label(box, self.fonts, NO_THEME, kind="strong").pack(fill="x", pady=(12, 4))
            for path in paths:
                self._doc_row(box, path, saved[path], path in outliers)
        label(box, self.fonts, "„Stil diferit” compară lungimea propozițiilor și a cuvintelor "
              "și varietatea vocabularului cu celelalte lucrări ale aceluiași student "
              "(de la trei lucrări verificate). E un semn de verificat, nu o dovadă.",
              kind="small", wraplength=560).pack(fill="x", pady=(8, 0))

    def _theme_head(self, box, theme_name, paths):
        head = ctk.CTkFrame(box, fg_color="transparent")
        head.pack(fill="x", pady=(12, 4))
        label(head, self.fonts, theme_name, kind="strong").pack(side="left")
        if not paths:
            label(head, self.fonts, "  nepredată", kind="small").pack(side="left")
        target = G.theme_dir(self.root, self.group, self.student, theme_name)
        icon_button(head, self.fonts, "Adaugă la temă", lambda: self.add_docs(target), "add",
                    kind="link").pack(side="right")

    def _doc_row(self, box, path, result, outlier):
        when = datetime.fromtimestamp(os.path.getmtime(path))
        sub = when.strftime("%d.%m.%Y")
        if outlier:
            sub += " · stil diferit de celelalte lucrări ale studentului"
        if (result or {}).get("file_warnings"):
            sub += " · proprietățile fișierului de verificat"
        if (result or {}).get("short"):
            sub += " · text scurt"
        found = (result or {}).get("archive") or {}
        if found.get("matches"):
            best = found["matches"][0]
            sub += f" · în arhivă {found['total']}% (cel mai mult cu {best['name']})"
        row = card(box, self.fonts, os.path.basename(path), sub, icon_name="doc", pack=False)
        row.pack(fill="x", pady=(0, 4))
        if outlier or (result or {}).get("file_warnings") or \
                max(found.get("total", 0), found.get("fuzzy_total", 0)) >= HIGH_SHARE:
            row.sub.configure(text_color=C["warning"])
        if result:
            text, color, _r = RISK.get(result["verdict_code"], RISK["none"])
            ctk.CTkLabel(row.right, text=f"{text} · {result['total']} locuri",
                         font=self.fonts.small, text_color=C[color]).pack(side="left",
                                                                          padx=(0, 8))
            if result.get("html_path") and os.path.isfile(result["html_path"]):
                icon_button(row.right, self.fonts, "Raport",
                            lambda h=result["html_path"]: self.app.open_path(h),
                            height=28).pack(side="left", padx=(0, 6))
        else:
            icon_button(row.right, self.fonts, "Verifică",
                        lambda p=path: self._check({os.path.dirname(p): [p]}),
                        height=28).pack(side="left", padx=(0, 6))
        icon_button(row.right, self.fonts, "Deschide", lambda p=path: self.app.open_path(p),
                    height=28).pack(side="left")

    def add_docs(self, folder):
        exts = " ".join(f"*{e}" for e in sorted(CHECK_EXTS))
        paths = filedialog.askopenfilenames(title="Lucrările studentului",
                                            filetypes=[("Documente", exts)])
        if paths:
            G.add_documents(folder, paths)
            self.refresh()

    def _check(self, by_folder):
        pairs = [(folder, p) for folder, paths in by_folder.items() for p in paths]
        if not pairs:
            return
        kinds = list(self.settings.get("finder", "kinds"))
        phrases = list(self.settings.get("rules", "phrases"))
        if not confirm_short(self.app, [p for _f, p in pairs]):
            self.app.set_status("Verificarea nu a pornit.", kind="warning")
            return
        folder_of = {p: f for f, p in pairs}
        root, group = self.root, self.group
        group_dir = os.path.join(root, group)
        # folderul e <grupa>/<student> sau <grupa>/<student>/<tema>
        student_of = {f: os.path.relpath(f, group_dir).split(os.sep)[0] for f in by_folder}
        spelling = self.settings.get("finder", "spelling")
        lang = G.group_lang(root, group)

        def work(path, progress):
            progress("check")
            student = student_of[folder_of[path]]
            # arhiva fără dosarul studentului (cu toate temele): versiunile lui nu sunt copiere
            report = check_file(path, kinds=kinds, phrases=phrases,
                                archive=lambda p: _archive(p, root, G.student_dir(root, group, student)),
                                spelling=spelling, lang=lang,
                                web=self.settings.get("finder", "web"),
                                words=self.settings.get("rules", "words"),
                                min_words=self.settings.get("finder", "min_words"),
                                student=student)
            report["style"] = G.style_metrics(report_text(report))
            G.save_result(folder_of[path], path, report)
            return report

        def finish(job):
            n = len(job.outputs)
            self.app.set_status(f"Am verificat {n} lucrări.", kind="success" if n else "error")
            self.app.record("check", job.paths, [r["html_path"] for r in job.outputs],
                            self.app.status.cget("text"))
            self.app.show_page("groups")

        self.app.enqueue("check", f"Verificare: {self.student or self.group}",
                         [p for _f, p in pairs], work, CHECK_STEPS, finish)

    def versions(self, docs):
        new, old = docs[0], docs[1]

        def work(_path, progress):
            progress("compare")
            return compare_versions(old, new, "")

        def finish(job):
            if job.outputs:
                self.app.open_path(job.outputs[0]["path"])
                self.app.set_status(f"Salvat: {os.path.basename(job.outputs[0]['path'])}",
                                    kind="success")

        self.app.enqueue("versions", "Comparare versiuni", [new], work,
                         [("compare", "Compar versiunile")], finish)
