"""Fereastra principală, în felul aplicațiilor Windows: navigare în stânga,
pagina aleasă în dreapta, bara de stare jos.

Paginile (ui/pages/) se construiesc la prima deschidere. Lista de documente,
rezultatele și coada de lucru sunt ale ferestrei, comune tuturor paginilor:
documentele adăugate la Curățare sunt aceleași la Verificare și la Comparare.
Lucrul greu rulează pe un fir separat (batch.py), câte o sarcină pe rând;
sarcinile pornite între timp așteaptă în coadă (pagina Activitate).
"""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from tkinter import filedialog

import customtkinter as ctk
from tkinterdnd2 import DND_FILES, TkinterDnD

from ..clean import batch
from ..clean.pipeline import expand_input_paths
from ..core.config import log
from ..core.readers import CHECK_EXTS, SUPPORTED_EXTS
from ..updates import newer_release
from ..workspace import history
from ..workspace.settings import Settings
from . import icons, theme
from .theme import C, label
from .widgets import Toast

MODES = {"clean": "Curățare", "check": "Verificare"}
FILE_EXTS = {"clean": SUPPORTED_EXTS, "check": CHECK_EXTS}
NAV = (("home", "Acasă", "home"), ("clean", "Curățare", "clean"),
       ("check", "Verificare", "check"), ("compare", "Comparare", "compare"),
       ("groups", "Grupe", "group"), ("title", "Foaia de titlu", "title"),
       ("rules", "Reguli", "rules"), ("activity", "Activitate", "history"))
NAV_WIDTH = 216


class DndCTk(ctk.CTk, TkinterDnD.DnDWrapper):
    """Fereastră CTk cu drag & drop. Fiind CTk (nu tk.Tk simplu), scalarea
    DPI o face customtkinter singur, fără calcule manuale de înălțime."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.TkdndVersion = TkinterDnD._require(self)


def format_size(path: str) -> str:
    try:
        size = os.path.getsize(path)
    except OSError:
        return ""
    return f"{size / 1024:.0f} KB" if size < 1024 * 1024 else f"{size / 1024 / 1024:.1f} MB"


class Job:
    """O sarcină din coadă: o listă de documente și ce se face cu fiecare."""

    def __init__(self, kind, title, paths, work, steps, finish):
        self.kind = kind            # clean / check / compare / title / versions
        self.title = title
        self.paths = list(paths)
        self.work = work            # work(path, progress) -> rezultat, pe firul de lucru
        self.steps = steps          # [(cheie, text)] pentru mesajul de progres
        self.finish = finish        # finish(job), pe firul principal
        self.results = []           # (idx, ok, rezultat)
        self.state = "waiting"      # waiting / running / paused / done / cancelled
        self.progress = 0.0
        self.step_text = "În așteptare"
        self.cancel = threading.Event()
        self.pause = threading.Event()
        self.queue = queue.Queue()

    @property
    def outputs(self):
        return [r for _i, ok, r in self.results if ok]


class DocxCleanApp:
    def __init__(self, root, settings=None):
        self.root = root
        self.settings = settings or Settings()
        # starea interfeței se declară aici, nu se creează „din mers”
        self.files = []             # documentele adăugate, în ordine
        self.checked = set()        # bifate în tabel; nimic bifat = toate
        self.current = None         # documentul arătat în panoul de detalii
        self.results = {}           # cale -> {"clean": {...}, "check": {...}}
        self.last_output = None     # ultimul fișier salvat
        self.jobs = []              # coada: sarcina care rulează și cele care așteaptă
        self.done_jobs = []
        self._update_q = queue.Queue()
        self.update_info = None
        self.pages = {}
        self.page = None
        self.mode = "clean"
        self.mini = None
        self.tray = None
        self.watch = None
        self._build_window()

    # ------------------------------------------------------------ construcție
    def _build_window(self):
        root = self.root
        theme.use_style(self.settings.get("window_style"), self.settings.get("accent"))
        icons.clear_cache()
        theme.load_fonts(root)
        theme.resolve_family(root)
        ctk.set_appearance_mode(self.settings.get("appearance"))
        ui_scale = self.settings.get("ui_scale")
        root.title("DocxClean MD")
        root.minsize(880, 600)
        if isinstance(root, ctk.CTk):
            root.configure(fg_color=C["bg"])
            if not getattr(root, "_docxclean_sized", False):
                # fereastra nu iese din ecran nici la 150% pe un laptop cu 768 px;
                # geometria se dă înainte de scalare, ca s-o preia customtkinter
                scale = theme.window_scale(root, ui_scale)
                width = min(1180, int((root.winfo_screenwidth() - 80) / scale))
                height = min(760, int((root.winfo_screenheight() - 80) / scale))
                root.geometry(f"{max(width, 880)}x{max(height, 600)}")
                root._docxclean_sized = True
        theme.apply_scale(ui_scale)
        self.fonts = theme.Fonts()

        self.shell = ctk.CTkFrame(root, fg_color=C["bg"], corner_radius=0)
        self.shell.pack(fill="both", expand=True)
        self.shell.grid_columnconfigure(1, weight=1)
        self.shell.grid_rowconfigure(0, weight=1)
        self._build_nav()
        self.content = ctk.CTkFrame(self.shell, fg_color=C["page"], corner_radius=0,
                                    border_width=1 if theme.STYLES[theme.STYLE]["nav_bar"] else 0,
                                    border_color=C["border"])
        self.content.grid(row=0, column=1, sticky="nsew")
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)
        self._build_status_bar()
        self.pages = {}
        self._register_drop(self.shell)

        root.bind("<Control-o>", lambda e: self.browse())
        root.bind("<Control-O>", lambda e: self.browse())
        root.bind("<Control-comma>", lambda e: self.open_settings())
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.bind("<Return>", self._on_enter)
        if not self.settings.get("setup_done"):
            self.show_page("wizard")
        else:
            self.show_page(self.settings.get("page"))
        theme.enable_keyboard(root)

    def rebuild(self):
        """După schimbarea stilului sau a accentului: fereastra se face din nou,
        cu aceleași documente și rezultate."""
        page = self.page if self.page not in ("viewer", "review") else "settings"
        for p in self.pages.values():
            if hasattr(p, "destroy"):
                p.destroy()
        self.shell.destroy()
        self._build_window()
        self.show_page(page)

    def _build_nav(self):
        spec = theme.STYLES[theme.STYLE]
        nav = ctk.CTkFrame(self.shell, fg_color=C["bg"], corner_radius=0, width=NAV_WIDTH)
        nav.grid(row=0, column=0, sticky="nsw")
        nav.grid_propagate(False)
        nav.pack_propagate(False)
        head = ctk.CTkFrame(nav, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(14, 12))
        mark = ctk.CTkFrame(head, width=22, height=22, corner_radius=5, fg_color="#1e2327")
        mark.pack(side="left")
        mark.pack_propagate(False)
        ctk.CTkFrame(mark, width=9, height=12, corner_radius=1, fg_color="#fbfbf9").place(
            relx=0.5, rely=0.5, anchor="center")
        label(head, self.fonts, "DocxClean MD", kind="strong").pack(side="left", padx=(10, 0))
        self.nav_buttons = {}
        for key, text, name in NAV:
            self.nav_buttons[key] = self._nav_button(nav, key, text, name, spec)
        bottom = ctk.CTkFrame(nav, fg_color="transparent")
        bottom.pack(side="bottom", fill="x", pady=(0, 10))
        self.nav_buttons["settings"] = self._nav_button(bottom, "settings", "Setări", "settings",
                                                        spec)
        self.nav = nav

    def _nav_button(self, parent, key, text, name, spec):
        row = ctk.CTkFrame(parent, fg_color="transparent", height=38)
        row.pack(fill="x", padx=6, pady=1)
        row.pack_propagate(False)
        btn = ctk.CTkButton(row, text=text, image=icons.icon(name, 18), compound="left",
                            anchor="w", font=self.fonts.body, height=36,
                            corner_radius=theme.RADIUS_CTRL, fg_color="transparent",
                            hover_color=C["surface_alt"], text_color=C["text"],
                            command=lambda k=key: self.show_page(k))
        btn.pack(fill="both", expand=True)
        btn.bar = ctk.CTkFrame(row, width=3, height=16, corner_radius=2, fg_color=C["accent"])
        btn.use_bar = spec["nav_bar"]
        return btn

    def _mark_nav(self, key):
        for k, btn in self.nav_buttons.items():
            on = k == key
            btn.configure(fg_color=C["surface_alt"] if on else "transparent",
                          font=self.fonts.body_strong if on and not btn.use_bar else self.fonts.body,
                          text_color=C["accent_text"] if on and not btn.use_bar else C["text"])
            if on and btn.use_bar:
                btn.bar.place(x=0, rely=0.5, anchor="w")
                btn.bar.lift()
            else:
                btn.bar.place_forget()

    def _build_status_bar(self):
        bar = ctk.CTkFrame(self.shell, fg_color=C["bg"], corner_radius=0, height=30)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew")
        bar.pack_propagate(False)
        self.status = label(bar, self.fonts, "", kind="small")
        self.status.pack(side="left", padx=12)
        self.count_label = label(bar, self.fonts, "", kind="small")
        self.count_label.pack(side="right", padx=12)
        self.update_btn = theme.button(bar, self.fonts, "", lambda: None, kind="link", height=24)
        if sys.platform == "win32":
            theme.button(bar, self.fonts, "Ascunde lângă ceas", self.hide_to_tray, kind="link",
                         height=24, font=self.fonts.small).pack(side="right", padx=(0, 8))
        self.status_bar = bar

    def _register_drop(self, widget):
        """Documentele se pot trage oriunde în fereastră."""
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self.on_drop)
        except (tk.TclError, AttributeError):
            pass
        for child in tk.Misc.winfo_children(widget):
            self._register_drop(child)

    # ------------------------------------------------------------ pagini
    def _make_page(self, key):
        from .pages import PAGE_CLASSES
        page = PAGE_CLASSES[key](self, self.content)
        page.frame.grid(row=0, column=0, sticky="nsew")
        self._register_drop(page.frame)
        theme.enable_keyboard(page.frame)
        return page

    def show_page(self, key, **kw):
        from .pages import PAGE_CLASSES
        key = key if key in PAGE_CLASSES else "home"
        if key not in self.pages:
            self.pages[key] = self._make_page(key)
        page = self.pages[key]
        page.frame.tkraise()
        self.page = key
        if key in MODES:
            self.mode = key
            self.settings.set("mode", key, save=False)
        if key in dict((k, 1) for k, _t, _i in NAV) or key == "settings":
            self.settings.set("page", key)
        if key == "wizard":
            self.nav.grid_remove()
        else:
            self.nav.grid()
        self._mark_nav(key)
        page.show(**kw)
        return page

    def set_mode(self, mode, save=True):
        """Compatibilitate: „Curățare” și „Verificare” sunt acum pagini."""
        self.show_page(mode if mode in MODES else "clean")
        if save:
            self.settings.save()

    def refresh_pages(self, *names):
        for key in names or list(self.pages):
            page = self.pages.get(key)
            if page is not None:
                page.refresh()
        self._update_counts()

    def on_settings_changed(self):
        """Rezumatul de pe pagini (profilul, tipurile verificate) urmează setările."""
        self.refresh_pages()
        self.root.after(50, lambda: theme.enable_keyboard(self.root))

    def open_settings(self, category="Aspect"):
        return self.show_page("settings", category=category)

    # ------------------------------------------------------------ stare
    def set_status(self, text, kind="normal", changes=None, issues=None):
        """Bara de stare jos. Starea se vede din text („Salvat”, „Eroare”),
        culoarea doar o întărește."""
        color = {"error": C["danger"], "warning": C["warning"],
                 "success": C["success"]}.get(kind, C["muted"])
        self.status.configure(text=text, text_color=color)

    def _update_counts(self):
        n = len(self.files)
        text = "" if not n else ("1 document" if n == 1 else f"{n} documente")
        if self.checked and n:
            text += f" · {len(self.checked)} bifate"
        if self.running:
            job = self.running
            text = (text + " · " if text else "") + f"{job.title}: {round(job.progress * 100)}%"
        self.count_label.configure(text=text)

    @property
    def running(self):
        return next((j for j in self.jobs if j.state in ("running", "paused")), None)

    @property
    def _working(self):
        return self.running is not None

    @property
    def file_path(self):
        return self.current or (self.files[0] if self.files else None)

    def targets(self):
        """Documentele pe care lucrează butoanele: cele bifate sau, dacă nu e
        bifat niciunul, toate."""
        return [p for p in self.files if p in self.checked] or list(self.files)

    # ------------------------------------------------------------ fișiere
    def on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except tk.TclError:
            paths = [event.data.strip("{}")]
        self.add_paths([p.strip("{}").strip() for p in paths])
        if self.page not in ("clean", "check", "compare", "groups", "title"):
            self.show_page(self.mode)

    def add_paths(self, paths, replace=False):
        exts = FILE_EXTS["check" if self.page in ("check", "compare", "groups") else self.mode]
        accepted, skipped = expand_input_paths(paths, exts)
        if accepted:
            self._set_files(accepted if replace else self.files + accepted)
        elif not skipped:
            self.set_status("În folder nu sunt documente.", kind="warning")
        if skipped:
            self.set_status(f"{skipped} fișiere ignorate: formatul lor nu e suportat.",
                            kind="warning")

    def _add_paths(self, paths):
        self.add_paths(paths)

    def browse(self):
        exts = " ".join(f"*{e}" for e in sorted(FILE_EXTS[self.mode]))
        paths = filedialog.askopenfilenames(
            title="Alege documentele",
            filetypes=[("Documente", exts), ("Document Word", "*.docx")])
        if paths:
            self.add_paths(list(paths))

    def browse_folder(self):
        folder = filedialog.askdirectory(title="Alege folderul cu documente")
        if folder:
            self.add_paths([folder])

    def _set_file(self, path: str):
        """Un singur document (folosit și de testele automate)."""
        self._set_files([path])

    def _set_files(self, paths):
        self.files = list(dict.fromkeys(os.path.normpath(p) if os.path.exists(p) else p
                                        for p in paths))
        self.checked &= set(self.files)
        if self.current not in self.files:
            self.current = self.files[0] if self.files else None
        if self.files:
            self.settings.add_recent([p for p in self.files if os.path.isfile(p)])
        self.set_status(self._ready_text())
        self.refresh_pages()

    def clear_files(self):
        self._set_files([])

    def remove_files(self, paths):
        self._set_files([p for p in self.files if p not in set(paths)])

    def select(self, path):
        self.current = path
        self.refresh_pages(self.page)

    def toggle_check(self, path, on):
        (self.checked.add if on else self.checked.discard)(path)
        self.refresh_pages(self.page)

    def _ready_text(self):
        if not self.files:
            return "Trage documentele în fereastră sau apasă „Adaugă fișiere”."
        return f"Gata: {len(self.files)} " + ("document" if len(self.files) == 1 else "documente")

    def result(self, path, kind):
        return self.results.get(path, {}).get(kind)

    # ------------------------------------------------------------ coada de lucru
    def enqueue(self, kind, title, paths, work, steps, finish):
        job = Job(kind, title, paths, work, steps, finish)
        self.jobs.append(job)
        if self.running is None:
            self._start_next()
        else:
            self.set_status(f"{title}: în coadă, după sarcina curentă.")
        self.refresh_pages("activity")
        return job

    def _start_next(self):
        job = next((j for j in self.jobs if j.state == "waiting"), None)
        if job is None:
            return
        job.state = "running"
        job.step_text = "Pornește..."
        self.set_status(f"{job.title}...")
        batch.start_batch(job.paths, job.work, job.queue, job.cancel, job.pause)
        self.root.after(100, lambda: self._poll(job))
        self.refresh_pages()

    def _poll(self, job):
        """Citește mesajele firului de lucru DOAR din firul principal."""
        try:
            while True:
                try:
                    msg = job.queue.get_nowait()
                except queue.Empty:
                    break
                self._handle(job, msg)
        except Exception:
            log.exception("Eroare la afișarea rezultatului")
            job.state = "done"
        if job.state in ("running", "paused"):
            self.root.after(100, lambda: self._poll(job))
        else:
            self._job_finished(job)

    def _handle(self, job, msg):
        kind = msg[0]
        total = max(1, len(job.paths))
        keys = [k for k, _ in job.steps]
        if kind == "progress":
            _, idx, key = msg
            step = keys.index(key) if key in keys else 0
            prefix = f"Documentul {idx + 1} din {total}. " if total > 1 else ""
            job.step_text = f"{prefix}Pasul {step + 1} din {len(job.steps)}: {job.steps[step][1]}"
            job.progress = (idx + (step + 1) / len(job.steps)) / total
            job.current = job.paths[idx]
        elif kind == "done":
            _, idx, ok, payload = msg
            job.results.append((idx, ok, payload))
            self._store_result(job, idx, ok, payload)
        elif kind == "cancelled":
            job.results.append((msg[1], False, "Procesarea a fost anulată."))
            job.state = "cancelled"
        elif kind == "finished":
            if job.state != "cancelled":
                job.state = "done"
            job.progress = 1.0
        self._update_counts()
        if self.page in ("activity", job.kind):
            self.pages[self.page].on_progress(job)

    def _store_result(self, job, idx, ok, payload):
        if job.kind not in MODES:
            return
        path = job.paths[idx]
        entry = ({"ok": True, "value": payload} if ok else {"ok": False, "error": payload})
        self.results.setdefault(path, {})[job.kind] = entry

    def _job_finished(self, job):
        self.jobs.remove(job)
        self.done_jobs.insert(0, job)
        try:
            job.finish(job)
        except Exception:
            log.exception("Rezultatul sarcinii nu s-a afișat: %s", job.title)
            self.set_status("Nu am putut afișa rezultatul. Detaliile sunt în jurnal.",
                            kind="error")
        self.refresh_pages()
        self._start_next()

    def pause_job(self, job):
        if job.state == "running":
            job.pause.set()
            job.state = "paused"
        elif job.state == "paused":
            job.pause.clear()
            job.state = "running"
        self.refresh_pages("activity")

    def cancel_job(self, job):
        if job.state == "waiting":
            self.jobs.remove(job)
        else:
            job.pause.clear()
            job.cancel.set()
            job.step_text = "Se anulează după pasul curent..."
        self.refresh_pages("activity")

    def cancel(self):
        if self.running:
            self.cancel_job(self.running)

    # ------------------------------------------------------------ acțiunile principale
    def _on_enter(self, _event=None):
        page = self.pages.get(self.page)
        if page is not None and hasattr(page, "primary"):
            page.primary()

    def start_clean(self, paths=None):
        from .pages.documents import start_clean
        return start_clean(self, paths)

    def start_check(self, paths=None):
        from .pages.documents import start_check
        return start_check(self, paths)

    def record(self, kind, files, outputs, summary):
        history.add(kind, files, outputs, summary)
        self.refresh_pages("activity", "home")

    def notify(self, title, text, actions=()):
        """Notificare în colțul ecranului când fereastra nu e în față
        (ascunsă în tavă, minimizată sau în spatele altui program)."""
        if not self.settings.get("notify"):
            return None
        try:
            visible = self.root.winfo_viewable() and self.root.focus_displayof() is not None
        except (tk.TclError, KeyError):
            visible = False
        if visible:
            return None
        return Toast(self.root, self.fonts, title, text, actions)

    # ------------------------------------------------------------ actualizări
    def start_update_check(self):
        """Pornită din main(), nu din constructor: testele creează fereastra fără rețea."""
        if not self.settings.get("check_updates"):
            return
        threading.Thread(target=lambda: self._update_q.put(newer_release()),
                         daemon=True).start()
        self.root.after(500, self._poll_update)

    def _poll_update(self):
        try:
            found = self._update_q.get_nowait()
        except queue.Empty:
            self.root.after(500, self._poll_update)
            return
        if not found:
            return
        version, url = found
        self.update_info = found
        self.update_btn.configure(text=f"Versiune nouă: {version}",
                                  command=lambda: webbrowser.open(url))
        self.update_btn.pack(side="right", padx=(0, 8))
        self.refresh_pages("home")

    # ------------------------------------------------------------ fișiere rezultat
    def open_path(self, path):
        if path and os.path.exists(path):
            os.startfile(path)   # Word pentru .docx, browserul pentru .html

    def open_document(self):
        self.open_path(self.last_output)

    def show_in_folder(self, path):
        if path and os.path.exists(path):
            # listă de argumente: fără interpretarea ghilimelelor din nume de fișier
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])

    def open_result(self):
        self.show_in_folder(self.last_output)

    # ------------------------------------------------------------ fereastra mini și tava
    def open_mini(self):
        from .mini import MiniWindow
        if self.mini is None or not self.mini.alive():
            self.mini = MiniWindow(self)
        self.mini.show()
        return self.mini

    def hide_to_tray(self):
        from .tray import TrayIcon
        if self.tray is None:
            self.tray = TrayIcon(self)
        self.root.withdraw()

    def restore(self):
        self.root.deiconify()
        self.root.lift()
        self.root.focus_force()

    def on_close(self):
        """Crucea ferestrei: dacă programul pornește cu Windows sau stă deja în tavă,
        fereastra doar se ascunde (folderul urmărit și coada merg mai departe);
        altfel programul se închide. Ieșirea de tot e din meniul iconiței."""
        from .. import integration
        try:
            keep = self.tray is not None or integration.autostart_enabled()
        except OSError:
            keep = False
        if keep and sys.platform == "win32":
            self.hide_to_tray()
            if self.settings.get("notify") and not getattr(self, "_told_tray", False):
                self._told_tray = True
                Toast(self.root, self.fonts, "DocxClean MD rulează lângă ceas",
                      "Clic pe iconiță deschide fereastra. Ieșirea e din meniul ei.")
        else:
            self.quit()

    def quit(self):
        if self.watch is not None:
            self.watch.stop()
        if self.tray is not None:
            self.tray.remove()
        self.root.destroy()
