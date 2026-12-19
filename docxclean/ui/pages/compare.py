"""Pagina „Comparare”: textul comun între lucrări (matrice) și două versiuni
ale aceleiași lucrări (revizii Word)."""

import os

import customtkinter as ctk

from ...compare.similarity import (
    HIGH_SHARE,
    MIN_SHOWN,
    compare_group,
    compare_versions,
    write_group_report,
)
from ..theme import PAD_PAGE, C, label
from ..widgets import card, command_bar, empty_state, icon_button, page_title
from .base import Page

MAX_MATRIX = 14      # peste atât matricea nu mai încape; rămâne lista perechilor
MAX_PAIRS = 12


def share_colors(value):
    """Culoarea celulei: cu cât mai mult text comun, cu atât mai închisă."""
    if value is None:
        return C["surface_alt"], C["muted"]
    if value >= HIGH_SHARE:
        return C["danger"], C["on_accent"]
    if value >= 10:
        return ("#f1b6b9", "#7a2a2e"), C["text"]
    if value >= MIN_SHOWN:
        return ("#fde7e9", "#4a2326"), C["text"]
    return C["surface"], C["muted"]


def matrix_grid(parent, fonts, names, shares, on_cell):
    """Tabel elev × elev cu procentul de text comun; clic pe celulă deschide raportul."""
    grid = ctk.CTkFrame(parent, fg_color="transparent")
    short = [n if len(n) <= 12 else n[:11] + "…" for n in names]
    label(grid, fonts, "", kind="small").grid(row=0, column=0)
    for j, name in enumerate(short, start=1):
        head = label(grid, fonts, name, kind="small")
        head.configure(anchor="center")
        head.grid(row=0, column=j, padx=2, sticky="ew")
        grid.grid_columnconfigure(j, minsize=64, weight=1)
    for i, name in enumerate(names, start=1):
        label(grid, fonts, short[i - 1], kind="small").grid(row=i, column=0, sticky="w",
                                                            padx=(0, 8))
        for j, other in enumerate(names, start=1):
            value = None if name == other else shares.get((name, other), 0)
            bg, fg = share_colors(value)
            cell = ctk.CTkButton(grid, text="" if value is None else f"{value}%", height=34,
                                 corner_radius=3, fg_color=bg, hover_color=C["accent_hover"],
                                 text_color=fg, font=fonts.small,
                                 state="disabled" if value is None else "normal",
                                 command=lambda a=name, b=other: on_cell(a, b))
            cell.grid(row=i, column=j, padx=2, pady=2, sticky="ew")
    return grid


class ComparePage(Page):
    def build(self):
        page_title(self.frame, self.fonts, "Comparare",
                   "Se compară documentele din listă (aceleași ca la Curățare și Verificare). "
                   "Compararea nu caută pe internet, doar între lucrările date.")
        bar = command_bar(self.frame)
        icon_button(bar, self.fonts, "Adaugă fișiere", self.app.browse, "add").pack(side="left")
        icon_button(bar, self.fonts, "Adaugă folder", self.app.browse_folder, "folder_add").pack(
            side="left", padx=(6, 0))
        self.group_btn = icon_button(bar, self.fonts, "Compară lucrările", self.start_group,
                                     "compare", kind="primary")
        self.group_btn.pack(side="right")
        self.versions_btn = icon_button(bar, self.fonts, "Compară două versiuni",
                                        self.start_versions, "sync")
        self.versions_btn.pack(side="right", padx=(0, 6))
        self.body = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.body.pack(fill="x")
        self.result = None        # ("group", result) sau ("versions", r)

    def primary(self):
        self.start_group()

    def refresh(self):
        files = self.app.files
        busy = self.app.running is not None and self.app.running.kind in ("compare", "versions")
        self.group_btn.configure(state="normal" if len(files) >= 2 and not busy else "disabled")
        self.versions_btn.configure(state="normal" if len(files) == 2 and not busy
                                    else "disabled")
        self.clear(self.body)
        if len(files) < 2 and not self.result:
            empty_state(self.body, self.fonts, "Adaugă cel puțin două lucrări",
                        "Lucrările unei grupe: se vede ce perechi au mult text comun. Două "
                        "versiuni ale aceleiași lucrări: se vede ce s-a schimbat.",
                        ("Adaugă fișiere", self.app.browse, "add"))
            return
        if self.result and self.result[0] == "group":
            self._show_group(self.result[1])
        elif self.result and self.result[0] == "versions":
            self._show_versions(self.result[1])
        else:
            label(self.body, self.fonts, f"{len(files)} lucrări în listă. Apasă „Compară "
                  "lucrările”.", kind="small").pack(fill="x", padx=PAD_PAGE)

    # ---- lucrările unei grupe
    def start_group(self):
        paths = list(self.app.targets())
        if len(paths) < 2:
            return

        def work(_path, progress):
            progress("compare")
            return compare_group(paths)

        def finish(job):
            if not job.outputs:
                self.app.set_status(job.results[0][2] if job.results else "Compararea a eșuat.",
                                    kind="error")
                return
            result = job.outputs[0]
            self.result = ("group", result)
            high = sum(p["share"] >= HIGH_SHARE for p in result["pairs"])
            text = (f"Am comparat {len(result['docs'])} lucrări: " +
                    ("nicio pereche cu multe părți comune" if not high else
                     "o pereche are multe părți comune" if high == 1 else
                     f"{high} perechi au multe părți comune") + ".")
            self.app.set_status(text, kind="warning" if high else "success")
            self.app.record("compare", paths, [], text)
            self.app.show_page("compare")

        self.app.enqueue("compare", f"Comparare: {len(paths)} lucrări", [paths[0]], work,
                         [("compare", "Compar lucrările între ele")], finish)
        self.refresh()

    def _show_group(self, result):
        names = [os.path.basename(d["path"]) for d in result["docs"]]
        shares = {}
        for p in result["pairs"]:
            a, b = os.path.basename(p["a"]["path"]), os.path.basename(p["b"]["path"])
            shares[(a, b)] = shares[(b, a)] = p["share"]
        by_name = {os.path.basename(d["path"]): d["path"] for d in result["docs"]}
        if len(names) <= MAX_MATRIX:
            label(self.body, self.fonts, "Text comun între lucrări", kind="strong").pack(
                fill="x", padx=PAD_PAGE, pady=(8, 6))
            matrix_grid(self.body, self.fonts, names, shares,
                        lambda a, b: self.open_pair(by_name[a], by_name[b])).pack(
                fill="x", padx=PAD_PAGE)
            label(self.body, self.fonts, "Celula arată ce parte din lucrarea mai scurtă apare "
                  "și în cealaltă. Apasă pe ea ca să vezi fragmentele.", kind="small").pack(
                fill="x", padx=PAD_PAGE, pady=(6, 0))
        label(self.body, self.fonts, "Perechile cu cel mai mult text comun", kind="strong").pack(
            fill="x", padx=PAD_PAGE, pady=(16, 6))
        shown = [p for p in result["pairs"] if p["share"] >= MIN_SHOWN][:MAX_PAIRS]
        if not shown:
            label(self.body, self.fonts, f"Nicio pereche peste {MIN_SHOWN}%.", kind="small").pack(
                fill="x", padx=PAD_PAGE)
        for p in shown:
            row = card(self.body, self.fonts,
                       f"{os.path.basename(p['a']['path'])} și {os.path.basename(p['b']['path'])}",
                       f"{p['share']}% text comun")
            icon_button(row.right, self.fonts, "Vezi fragmentele",
                        lambda a=p["a"]["path"], b=p["b"]["path"]: self.open_pair(a, b),
                        height=28).pack()
        for path, msg in result["errors"]:
            card(self.body, self.fonts, os.path.basename(path), msg, icon_name="error")
        row = card(self.body, self.fonts, "Raportul complet", "Toate perechile, cu textul "
                   "comun evidențiat, într-o pagină HTML.", icon_name="open")
        icon_button(row.right, self.fonts, "Deschide", self.open_full_report, height=28).pack()

    def open_pair(self, a, b):
        folder = self.settings.get("output", "folder") or os.path.dirname(a)
        path, _r = write_group_report([a, b], folder)
        self.app.open_path(path)

    def open_full_report(self):
        result = self.result[1]
        paths = [d["path"] for d in result["docs"]]
        folder = self.settings.get("output", "folder") or os.path.dirname(paths[0])
        path, _r = write_group_report(paths, folder)
        self.app.open_path(path)

    # ---- două versiuni
    def start_versions(self):
        if len(self.app.files) != 2:
            return
        # versiunea veche e fișierul modificat mai demult
        old, new = sorted(self.app.files, key=os.path.getmtime)
        out_dir = self.settings.get("output", "folder")

        def work(_path, progress):
            progress("compare")
            r = compare_versions(old, new, out_dir)
            r.update(old=old, new=new)
            return r

        def finish(job):
            if not job.outputs:
                self.app.set_status(job.results[0][2] if job.results else "Compararea a eșuat.",
                                    kind="error")
                return
            r = job.outputs[0]
            self.result = ("versions", r)
            self.app.last_output = r["path"]
            text = f"Salvat: {os.path.basename(r['path'])}"
            self.app.set_status(text, kind="success")
            self.app.record("versions", [old, new], [r["path"]], text)
            self.app.show_page("compare")

        self.app.enqueue("versions", "Comparare versiuni", [new], work,
                         [("compare", "Compar versiunile")], finish)
        self.refresh()

    def _show_versions(self, r):
        label(self.body, self.fonts, "Două versiuni", kind="strong").pack(
            fill="x", padx=PAD_PAGE, pady=(8, 6))
        card(self.body, self.fonts, "Versiunea veche", os.path.basename(r["old"]), icon_name="doc")
        card(self.body, self.fonts, "Versiunea nouă", os.path.basename(r["new"]), icon_name="doc")
        stats = ctk.CTkFrame(self.body, fg_color="transparent")
        stats.pack(fill="x", padx=PAD_PAGE, pady=(8, 8))
        for col, (value, text) in enumerate(((r["paragraphs"], "paragrafe schimbate"),
                                             (r["inserted"], "cuvinte adăugate"),
                                             (r["deleted"], "cuvinte șterse"))):
            stats.grid_columnconfigure(col, weight=1, uniform="s")
            box = ctk.CTkFrame(stats, fg_color=C["surface"], border_width=1,
                               border_color=C["border"])
            box.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 6, 0))
            ctk.CTkLabel(box, text=str(value), font=self.fonts.page, text_color=C["text"],
                         anchor="w").pack(fill="x", padx=14, pady=(10, 0))
            label(box, self.fonts, text, kind="small").pack(fill="x", padx=14, pady=(0, 10))
        row = card(self.body, self.fonts, os.path.basename(r["path"]),
                   "Modificările se văd în Word ca revizii (Revizuire › Urmărire modificări).",
                   icon_name="doc")
        icon_button(row.right, self.fonts, "Deschide în Word",
                    lambda: self.app.open_path(r["path"]), height=28).pack()
