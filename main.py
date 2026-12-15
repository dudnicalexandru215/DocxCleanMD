#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DocxClean MD — Curățare documente Word generate cu AI sau python-docx.

- Interfață minimalistă (customtkinter, Dark Mode, 420x520 fix)
- Drag & Drop (tkinterdnd2) + click pentru selectare
- Protecție totală pentru imagini (w:drawing / w:pict)
- Curățare "AI slop" + XML
- Scanare AI fără modificări (scan_ai_traces) + curățare profundă: invizibile
  Unicode, text ascuns XML (vanish/alb/font mic), revizii acceptate, citări
  oaicite/turn, parametri utm AI în linkuri, proprietăți custom AI
- Standard academic Republica Moldova (A4, TNR 12pt, interlat 1.5,
  preseturi de margini — implicit Colegiul Tehnic Feroviar 30/10/20/20 mm,
  titluri H1/H2/H3, TOC, numerotare pagini, cod Courier New 10pt, limba ro-RO,
  generator de foaie de titlu)
"""

import collections
import json
import logging
import logging.handlers
import math
import os
import queue
from datetime import datetime, timezone
import re
import subprocess
import sys
import threading
import unicodedata
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

# Jurnal: in exe-ul --windowed nu exista consola, deci erorile se scriu in
# fisierul docxclean.log de langa setari (vezi setup_logging). Pana la
# setup_logging() loggerul nu are handler si nu scrie nimic (ex. in teste).
log = logging.getLogger("docxclean")

__version__ = "1.2.0"

import customtkinter as ctk
from tkinterdnd2 import DND_FILES, TkinterDnD
import tkinter as tk
from tkinter import filedialog, messagebox


def _patch_plain_tk_windows_dpi():
    """CustomTkinter ScalingTracker.check_dpi_scaling(): la schimbarea DPI
    pune fereastra la alpha=0.15, apelează window.block_update_dimensions_
    event() și abia apoi revine la alpha=1. Ferestrele tk obișnuite
    (rădăcina TkinterDnD.Tk, Toplevel-uri interne tkdnd) NU au metodele
    block/unblock (le au doar CTk/CTkToplevel) → AttributeError înainte de
    restaurarea alpha → fereastra rămâne semi-transparentă („fantomă”) și
    bucla DPI se oprește. Metode no-op pe tk.Tk/tk.Toplevel repară ambele:
    ferestrele plain nu au handler de dimensiuni de blocat, alpha se
    restaurează normal în bibliotecă. CTkToplevel își păstrează metodele
    proprii (MRO înaintea tk.Toplevel)."""
    for cls in (tk.Tk, tk.Toplevel):
        if not hasattr(cls, "block_update_dimensions_event"):
            cls.block_update_dimensions_event = lambda self: None
            cls.unblock_update_dimensions_event = lambda self: None


_patch_plain_tk_windows_dpi()

from docx import Document
from docx.shared import Pt, Cm, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run
from docx.text.paragraph import Paragraph

# nsmap-ul python-docx nu contine prefixele VML/Office folosite de Word in
# documentele reale (w:pict cu v:shape/v:textpath/v:textbox/v:imagedata —
# casete-text, watermark-uri, sigle, semnaturi). Fara inregistrare, orice
# qn("v:...") arunca KeyError 'v' si _strip_watermarks crapa toata curatarea
# (verificat: document cu un pict VML simplu esua la procesare). Le adaugam
# noi, cu URI-urile standard, inainte de orice procesare.
try:
    from docx.oxml.ns import nsmap as _docx_nsmap
    _docx_nsmap.setdefault("v", "urn:schemas-microsoft-com:vml")
    _docx_nsmap.setdefault("o", "urn:schemas-microsoft-com:office:office")
    _docx_nsmap.setdefault(
        "wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape")
    _docx_nsmap.setdefault(
        "mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
except Exception:
    log.debug("ignorat", exc_info=True)

# ---------------------------------------------------------------------------
# Constante de curățare / standardizare
# ---------------------------------------------------------------------------

FONT_MAIN = "Times New Roman"
NORMAL_SIZE = 12.0
H1_SIZE = 14.0
H2_SIZE = 12.0
TABLE_SIZE = 11.0  # ghiduri RM (USM/ANACEC): text în tabele TNR 11pt, interlat 1
INDENT_CM = 1.25

# Culori "AI blue" cele mai comune (orice culoare -> negru, lista e informativă)
AI_BLUE_COLORS = {"2F5496", "0F4761", "1F4E79", "2E74B5", "4472C4",
                  "5B9BD5", "1F3864", "3B3838", "44546A", "6874A2", "697E90"}

# Elemente rPr demne de curățat (fără a atinge imaginile)
RPR_JUNK_TAGS = [
    "w:highlight", "w:shd", "w:shadow", "w:emboss", "w:imprint",
    "w:effect", "w:specVanish", "w:webHidden", "w:bdr",
    "w14:textFill", "w14:textOutline", "w14:shadow",
    "w14:reflection", "w14:glow", "w14:props3d",
]
# Elemente pPr demne de curățat (cadre/umbrire decorative)
PPR_JUNK_TAGS = ["w:shd", "w:pBdr"]

# Tag-uri de conținut dintr-un w:r care previn ștergerea run-ului gol
RUN_KEEP_TAGS = {qn("w:rPr")}  # celelalte tag-uri facultative din w:r contează drept conținut

CAPTION_RE = re.compile(r"^\s*(fig\.?|figura|tabelul|tabel)\s*[\d\-\.]*", re.IGNORECASE)
CAPTION_FIG_RE = re.compile(r"^\s*(fig\.?|figura)\s*[\d\-\.]*", re.IGNORECASE)
CAPTION_TAB_RE = re.compile(r"^\s*(tabelul|tabel)\s*[\d\-\.]*", re.IGNORECASE)
LIST_STYLE_RE = re.compile(r"(?i)list")

# Titluri: cuvinte-parazit interzise + numerotare + text de pe pagina de titlu
HEADING_JUNK_RE = re.compile(
    r"^\s*(capitolul?|subcapitolul?|paragraful?|sec[țțt]iunea?)\s*"
    r"(?:[\dIVXivx]+[\d\.\s]*)?\s*[-–—\.:]?\s*", re.IGNORECASE)
HEADING_NUM_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)[\.\)]?\s+\S")
HEADING_SKIP_RE = re.compile(
    r"(?i)^(introducere|concluz|bibliograf|anex|cuprins|con[țt]inut|continut|"
    r"rezumat|abstract|bibliografie)")
TITLE_PAGE_WORDS = ("ministerul", "raport", "proiect", "tema", "specialitatea",
                    "calificarea", "efectuat", "verificat", "nota", "colegiul",
                    "universitatea", "facultatea", "catedra", "elaborat",
                    "chișinău", "chisinau", "bălți", "balti", "autorul", "autori")

# Blocuri de cod: Consolas / Courier / orice monospace
CODE_FONT_RE = re.compile(r"(?i)courier|consolas|mono")
CODE_FONT = "Courier New"

LANG_RO = "ro-RO"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ---------------------------------------------------------------------------
# Preseturi de margini (A4) — ordinea valorilor: stânga / dreapta / sus / jos,
# în milimetri (se convertesc prin Mm(), ca în restul codului).
#
# Sursa presetului implicit „Colegiul Tehnic Feroviar”: «Model Raport proiect»,
# IP Colegiul Tehnic Feroviar din Bălți — marginea stângă 30 mm, de sus 20 mm,
# de jos 20 mm, de dreapta 10 mm.
# ---------------------------------------------------------------------------

MARGIN_PRESETS = [
    # (id, etichetă în GUI, stânga, dreapta, sus, jos) — valori în mm
    ("ctf",       "Colegiul Tehnic Feroviar (30/10/20/20)", 30, 10, 20, 20),
    ("universal", "Universal (25/15/20/20)",                25, 15, 20, 20),
    ("usm",       "USM/CNAA (30/15/25/25)",                 30, 15, 25, 25),
]
DEFAULT_PRESET_ID = "ctf"          # Colegiul Tehnic Feroviar — implicit
_PRESET_BY_ID = {p[0]: p for p in MARGIN_PRESETS}

# Stilul paragrafelor foii de titlu generate (ca formatarea să reziste la
# o re-curățare ulterioară: interlat single, nu 1.5)
TITLE_PAGE_STYLE = "Foaie de titlu DocxClean"

# Câmpurile foii de titlu: (cheie, etichetă, valoare implicită, obligatoriu)
TITLE_FIELDS = [
    ("tema",          "Tema proiectului",        "", True),
    ("efectuat",      "Efectuat (Nume Prenume)", "", True),
    ("grupa",         "Grupa",                   "", True),
    ("specialitatea", "Specialitatea",           "", False),
    ("calificarea",   "Calificarea",             "", False),
    ("verificat",     "Verificat",               "", False),
    ("nota",          "Nota",                    "______", False),
]

# ---------------------------------------------------------------------------
# Config JSON (presetul de margini + ultimele valori din foaia de titlu)
# ---------------------------------------------------------------------------


def _config_path() -> str:
    """Calea fișierului JSON de setări: lângă exe/script, altfel în %APPDATA%."""
    base = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False)
                                           else __file__))
    path = os.path.join(base, "docxclean_settings.json")
    try:
        with open(path, "a", encoding="utf-8"):
            pass
        return path
    except OSError:
        pass
    appdata = os.environ.get("APPDATA")
    if appdata:
        d = os.path.join(appdata, "DocxCleanMD")
        try:
            os.makedirs(d, exist_ok=True)
            return os.path.join(d, "docxclean_settings.json")
        except OSError:
            pass
    return path


def load_config() -> dict:
    try:
        with open(_config_path(), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_config(cfg: dict):
    try:
        with open(_config_path(), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        # setările nu pot bloca curățarea documentului, dar eroarea rămâne în jurnal
        log.warning("Nu pot salva setările în %s", _config_path(), exc_info=True)


def log_file_path() -> str:
    """Jurnalul stă lângă fișierul de setări (lângă exe sau în %APPDATA%)."""
    return os.path.join(os.path.dirname(_config_path()), "docxclean.log")


def setup_logging():
    """Pornește scrierea jurnalului în docxclean.log (rotit la 512 KB, 2 copii).
    Implicit doar INFO și mai grav; cu variabila DOCXCLEAN_DEBUG=1 se scriu și
    excepțiile ignorate intenționat (log.debug), utile la depanare."""
    if log.handlers:
        return
    level = logging.DEBUG if os.environ.get("DOCXCLEAN_DEBUG") == "1" else logging.INFO
    log.setLevel(level)
    try:
        handler = logging.handlers.RotatingFileHandler(
            log_file_path(), maxBytes=512 * 1024, backupCount=2, encoding="utf-8")
    except OSError:
        return  # folder fără drept de scriere: aplicația merge și fără jurnal
    handler.setFormatter(logging.Formatter(
        "%(asctime)s %(levelname)s %(funcName)s: %(message)s"))
    log.addHandler(handler)


# ---------------------------------------------------------------------------
# Utilitare XML
# ---------------------------------------------------------------------------


def _run_has_image(r_elem) -> bool:
    """PROTECȚIE IMAGINI: un run cu w:drawing sau w:pict nu se atinge niciodată."""
    return (r_elem.find(qn("w:drawing")) is not None
            or r_elem.find(qn("w:pict")) is not None)


def _get_or_make(parent, tag_name: str):
    el = parent.find(qn(tag_name))
    if el is None:
        el = OxmlElement(tag_name)
        parent.append(el)
    return el


def _strip_junk(container):
    """Șterge dintr-un rPr/pPr toate elementele-decor din listele de junk."""
    if container is None:
        return
    tags_rpr = [qn(t) for t in RPR_JUNK_TAGS]
    tags_ppr = [qn(t) for t in PPR_JUNK_TAGS]
    for child in list(container):
        if child.tag in tags_rpr or child.tag in tags_ppr:
            container.remove(child)


# Ordinea elementelor în CT_RPr (schema OOXML) — inserarea unui element nou
# trebuie să respecte această secvență, altfel Word ignoră/repară proprietatea.
_RPR_ORDER = (
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps",
    "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow",
    "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish",
    "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position",
    "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
    "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
    "w:eastAsiaLayout", "w:specVanish", "w:oMath",
)
_RPR_ORDER_IDX = {t: i for i, t in enumerate(_RPR_ORDER)}


def _insert_rpr_child(rPr, el):
    """Inserează el în rPr la poziția cerută de schema CT_RPr."""
    idx = _RPR_ORDER_IDX.get(el.tag)
    if idx is None:
        rPr.append(el)
        return el
    for child in rPr:
        cidx = _RPR_ORDER_IDX.get(child.tag)
        if cidx is not None and cidx > idx:
            child.addprevious(el)
            return el
    rPr.append(el)
    return el


def _ensure_rpr(container):
    """w:rPr existent sau nou, inserat corect pentru w:r / w:pPr / w:style."""
    rPr = container.find(qn("w:rPr"))
    if rPr is not None:
        return rPr
    try:
        return container.get_or_add_rPr()
    except Exception:
        log.debug("ignorat", exc_info=True)
    rPr = OxmlElement("w:rPr")
    if container.tag == qn("w:r"):
        container.insert(0, rPr)  # rPr e primul copil al lui w:r
    elif container.tag == qn("w:pPr"):
        anchor = container.find(qn("w:sectPr"))
        if anchor is not None:
            anchor.addprevious(rPr)
        else:
            container.append(rPr)
    else:  # w:style: rPr urmează după pPr
        anchor = container.find(qn("w:pPr"))
        if anchor is not None:
            anchor.addnext(rPr)
        else:
            container.append(rPr)
    return rPr


def _set_lang_in_rpr(rPr, value=LANG_RO):
    """w:lang ro-RO, order-safe: înainte de eastAsiaLayout/specVanish/oMath
    (un simplu append la final încălca secvența CT_RPr și Word o ignora)."""
    if rPr is None:
        return
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        _insert_rpr_child(rPr, lang)
    lang.set(qn("w:val"), value)
    for attr in ("w:eastAsia", "w:bidi"):
        lang.attrib.pop(qn(attr), None)


def _get_or_make_rpr_child(rPr, tag_name: str):
    el = rPr.find(qn(tag_name))
    if el is None:
        el = OxmlElement(tag_name)
        _insert_rpr_child(rPr, el)
    return el


def _strip_watermarks(doc):
    """Șterge watermark-urile detectate automat, indiferent de document:
    - elementul w:background al documentului;
    - forme plutitoare (wp:anchor) cu text în antete/subsoluri/corp
      (behindDoc sau în header/footer) — ștampila clasică de tip „DRAFT”;
    - w:pict VML cu v:textpath/v:textbox (fără imagine) — tot watermark.
    Imaginile inline (sigle, capturi) NU se ating. Antetul-paragraf normal
    (run-uri obișnuite) nu e watermark și nu se șterge aici."""
    removed = 0
    bg = doc.element.find(qn("w:background"))
    if bg is not None:
        doc.element.remove(bg)
        removed += 1
    roots = [doc.element.body]
    for section in doc.sections:
        for part in (section.header, section.first_page_header,
                     section.footer, section.first_page_footer):
            try:
                if part is not None:
                    roots.append(part._element)
            except Exception:
                log.debug("ignorat", exc_info=True)
    for root_el in roots:
        if root_el is None:
            continue
        is_hf = root_el is not doc.element.body
        targets = []
        for dr in root_el.iter(qn("w:drawing")):
            anchor = None
            for el in dr.iter():
                if el.tag.endswith("}anchor"):
                    anchor = el
                    break
            if anchor is None:
                continue  # inline -> imagine legitimă
            has_text = any((t.text or "").strip() for t in dr.iter(qn("w:t")))
            if not has_text:
                continue
            behind = anchor.get("behindDoc") in ("1", "true", "on")
            if behind or is_hf:
                targets.append(dr)
        for pict in root_el.iter(qn("w:pict")):
            has_img = pict.find(".//" + qn("v:imagedata")) is not None
            has_textmark = (pict.find(".//" + qn("v:textpath")) is not None
                            or pict.find(".//" + qn("v:textbox")) is not None)
            if has_textmark and not has_img:
                targets.append(pict)
        for el in targets:
            tgt = el
            parent = el.getparent()
            if parent is not None and parent.tag.endswith("}AlternateContent"):
                tgt = parent
            if tgt is not None and tgt.getparent() is not None:
                tgt.getparent().remove(tgt)
                removed += 1
    return removed


def _normalize_table_bw(doc, table):
    """Tabel alb-negru indiferent de document: stil fără culori + fără
    umbrire directă. Tabelele AI folosesc des stiluri colorate
    (ex. „Light Shading Accent 1” cu fill albastru) — ștergerea w:shd
    direct nu ajunge, stilul însuși trebuie înlocuit cu „Table Grid”.
    Bordurile (negre, simple) se setează separat, în _set_table_borders."""
    tbl = table._tbl
    try:
        grid_id = doc.styles["Table Grid"].style_id
    except Exception:
        grid_id = None
    tblPr = tbl.tblPr
    st = tblPr.find(qn("w:tblStyle")) if tblPr is not None else None
    if grid_id:
        if st is None:
            st = OxmlElement("w:tblStyle")
            tblPr.insert(0, st)
        st.set(qn("w:val"), grid_id)
        # nici stilul Table Grid nu trebuie să aibă umbrire proprie remanentă
        try:
            gel = doc.styles["Table Grid"].element
            for shd in list(gel.iter(qn("w:shd"))):
                shd.getparent().remove(shd)
        except Exception:
            log.debug("ignorat", exc_info=True)
    elif st is not None:
        tblPr.remove(st)
    # umbrire directă: tblPr / trPr / tcPr (celule, rânduri, tabel întreg)
    for holder in list(tbl.iter()):
        if holder.tag in (qn("w:tblPr"), qn("w:trPr"), qn("w:tcPr")):
            for shd in list(holder.iter(qn("w:shd"))):
                shd.getparent().remove(shd)


def _sweep_session_ids(doc) -> int:
    """Măturare pe TOATE părțile XML ale pachetului (corp, stiluri, setări,
    antete/subsoluri, footnotes, endnotes, comments): șterge identificatorii
    de sesiune și artefactele de randare pe care Word/python-docx le lasă în
    fișier — atributele w14:paraId/w14:textId (textId identic „77777777" la
    toate paragrafele e el însuși amprentă de generator), wp14:anchorId/
    editId de pe desene, elementele w:rsid din definițiile de stiluri
    (distincte de atributele w:rsid*), w:lastRenderedPageBreak și
    w:proofErr (Word le regenerează la deschidere/editare). În settings:
    docId-urile persistente (w14/w15) șterse, themeFontLang -> ro-RO fără
    eastAsia, mathFont -> Times New Roman, compatibilityMode -> 15."""
    removed = 0
    _W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    _attr_junk = {"paraId", "textId", "anchorId", "editId"}
    _elem_junk = {"rsid", "rsids", "lastRenderedPageBreak", "proofErr"}
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        parts = []
    for part in parts:
        root_el = getattr(part, "_element", None)
        if root_el is None:
            continue
        pname = str(part.partname).lower()
        is_settings = pname.endswith("settings.xml")
        removals = []
        for el in root_el.iter():
            for attr in list(el.attrib):
                if attr.split("}")[-1] in _attr_junk or attr.startswith(_W + "rsid"):
                    del el.attrib[attr]
                    removed += 1
            if not isinstance(el.tag, str):
                continue
            local = el.tag.split("}")[-1]
            if local in _elem_junk or (is_settings and local == "docId"):
                removals.append(el)
            elif is_settings and local == "themeFontLang":
                el.set(qn("w:val"), LANG_RO)
                el.attrib.pop(qn("w:eastAsia"), None)
            elif is_settings and local == "mathFont":
                for k in list(el.attrib):
                    if k.split("}")[-1] == "val":
                        el.attrib[k] = FONT_MAIN
            elif (is_settings and el.tag == qn("w:compatSetting")
                    and el.get(qn("w:name")) == "compatibilityMode"):
                el.set(qn("w:val"), "15")
        for el in removals:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                removed += 1
    return removed


def _fix_dangling_pstyles(doc) -> int:
    """pStyle-uri din antete/subsoluri care indică stiluri inexistente în
    styles.xml (ex. header2/footer2 din șablon cu val="Header"/"Footer"
    după tăierea stilurilor) -> stilul Normal. Word repară tăcut astfel
    de referințe, dar ele rămân urme vizibile în XML."""
    changed = 0
    try:
        styles_el = doc.styles.element
        valid = {el.get(qn("w:styleId")) for el in styles_el.findall(qn("w:style"))}
        normal_id = None
        for el in styles_el.findall(qn("w:style")):
            nm = el.find(qn("w:name"))
            if nm is not None and (nm.get(qn("w:val")) or "").strip().lower() == "normal":
                normal_id = el.get(qn("w:styleId"))
                break
        if normal_id is None:
            normal_id = "a1" if "a1" in valid else None
    except Exception:
        return 0
    if not normal_id:
        return 0
    roots = []
    try:
        for section in doc.sections:
            for part in (section.header, section.first_page_header,
                         section.footer, section.first_page_footer):
                try:
                    if part is not None and getattr(part, "_element", None) is not None:
                        roots.append(part._element)
                except Exception:
                    log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    for root_el in roots:
        for el in root_el.iter(qn("w:pStyle")):
            if el.get(qn("w:val")) not in valid:
                el.set(qn("w:val"), normal_id)
                changed += 1
    return changed


def _clean_metadata(doc):
    """Amprente de generator dincolo de text: core properties + rsid-uri.
    - created din era template-ului python-docx (2013) -> data modificării;
      modified = acum; last_modified_by aliniat la author (dacă există).
    - toți atributii w:rsid* eliminați din document/stiluri/antete/setări
      și elementul w:rsids din settings șters (Word le regenerează la editare).
    - părțile customXml (ex. surse bibliografice APA goale) orfane prin
      ștergerea relațiilor — nu mai sunt scrise la salvare."""
    try:
        cp = doc.core_properties
        now = datetime.now(timezone.utc)
        # author implicit al template-ului („python-docx”) e tot amprentă:
        # dacă last_modified_by e un nume real, îl promovăm autor
        if (not cp.author or cp.author == "python-docx") and cp.last_modified_by and cp.last_modified_by != "python-docx":
            cp.author = cp.last_modified_by
        if cp.author and cp.last_modified_by != cp.author:
            cp.last_modified_by = cp.author
        # fără nume real în spate (template gol), „python-docx” rămas ca autor
        # e el însuși amprenta generatorului -> golim ambele câmpuri
        if (cp.author or "").strip().lower() == "python-docx":
            cp.author = ""
        if (cp.last_modified_by or "").strip().lower() == "python-docx":
            cp.last_modified_by = ""
        if cp.created is not None and cp.created.year < 2020:
            cp.created = cp.modified or now
        cp.modified = now
        try:
            cp.revision = 1  # contorul moștenit din șablonul generatorului
        except Exception:
            log.debug("ignorat", exc_info=True)
        # „generated by python-docx” din șablonul implicit -> golit
        for _attr in ("comments", "keywords", "category"):
            try:
                _v = getattr(cp, _attr) or ""
                if "python-docx" in _v.lower():
                    setattr(cp, _attr, "")
            except Exception:
                log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # docProps/app.xml: TotalTime 0 și Application șablon sunt amprente la fel
    # de vizibile în fereastra Proprietăți. În plus, contoarele rămân cele din
    # documentul-sursă (Words/Paragraphs nu se potriveau cu conținutul real
    # după curățare) — le RECALCULĂM din textul corpului. TotalTime: intervalul
    # created->modified dacă e plauzibil (1..480 min), altfel estimare din
    # numărul de cuvinte (documentele generate au created cu săptămâni înainte
    # de modified — plafonul vechi de 900 min ieșea rotunjit și suspect).
    # Application -> Microsoft Office Word.
    try:
        from lxml import etree
        _texts = " ".join((t.text or "") for t in doc.element.body.iter(qn("w:t")))
        _words = len(_texts.split())
        _chars_ws = len(_texts)
        _chars = _chars_ws - _texts.count(" ")
        _n_paras = sum(1 for _ in doc.element.body.iter(qn("w:p")))
        _lines = max(_n_paras, -(-_chars_ws // 90)) if _chars_ws else _n_paras
        _h1 = 0
        for _p in doc.paragraphs:
            try:
                _nm = (_p.style.name or "").lower() if _p.style is not None else ""
                _ol = _p._p.pPr.find(qn("w:outlineLvl")) if _p._p.pPr is not None else None
                if _nm in ("heading 1", "title") or (_ol is not None and _ol.get(qn("w:val")) == "0"):
                    _h1 += 1
            except Exception:
                log.debug("ignorat", exc_info=True)
        _mins = max(1, min(480, _words // 15)) if _words else 1
        try:
            if cp.created and cp.modified and cp.modified > cp.created:
                _span = int((cp.modified - cp.created).total_seconds() // 60)
                if 1 <= _span <= 480:
                    _mins = _span
        except Exception:
            log.debug("ignorat", exc_info=True)
        for part in doc.part.package.iter_parts():
            if str(part.partname).lower().endswith("docprops/app.xml"):
                el = etree.fromstring(part.blob)
                _hp_seen = False
                for node in el.iter():
                    local = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
                    if local == "TotalTime":
                        node.text = str(_mins)
                    elif local == "Application":
                        # implicitul template-ului e „Microsoft Macintosh Word” —
                        # pe Windows Word scrie „Microsoft Office Word”
                        node.text = "Microsoft Office Word"
                    elif local == "Words":
                        node.text = str(_words)
                    elif local == "Characters":
                        node.text = str(_chars)
                    elif local == "CharactersWithSpaces":
                        node.text = str(_chars_ws)
                    elif local == "Paragraphs":
                        node.text = str(_n_paras)
                    elif local == "Lines":
                        node.text = str(_lines)
                    elif local == "i4" and not _hp_seen:
                        # primul i4 din HeadingPairs (numărul de titluri nivel 1)
                        _anc = node
                        while _anc is not None and not (isinstance(_anc.tag, str)
                                                        and _anc.tag.split("}")[-1] == "HeadingPairs"):
                            _anc = _anc.getparent()
                        if _anc is not None:
                            node.text = str(_h1)
                            _hp_seen = True
                part._blob = etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # Măturare pe tot pachetul (nu doar corp/stiluri/setări/antete):
    # atribute w:rsid* + elemente w:rsid, paraId/textId, anchorId/editId,
    # lastRenderedPageBreak, proofErr, docId din settings — inclusiv
    # footnotes/endnotes/comments, care altfel rămâneau neatinse.
    _sweep_session_ids(doc)
    _fix_dangling_pstyles(doc)
    # customXml: elimină relațiile către părțile customXml din toate părțile
    try:
        pkg = doc.part.package
        custom = {id(p): p for p in pkg.iter_parts() if "customxml" in str(p.partname).lower()}
        if custom:
            for owner in list(pkg.iter_parts()):
                for rId in list(owner.rels.keys()):
                    rel = owner.rels[rId]
                    if not rel.is_external and id(rel.target_part) in custom:
                        owner.drop_rel(rId)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # thumbnail.jpeg din șablonul python-docx (Word nu îl scrie implicit în docx)
    try:
        pkg = doc.part.package
        for owner in [pkg] + list(pkg.iter_parts()):
            try:
                rids = list(owner.rels.keys())
            except Exception:
                continue
            for rId in rids:
                try:
                    rel = owner.rels[rId]
                    if rel.is_external:
                        continue
                    _tp = str(rel.target_part.partname).lower()
                except Exception:
                    continue
                if "thumbnail" in _tp:
                    try:
                        owner.drop_rel(rId)  # Part-uri obișnuite
                    except Exception:
                        try:
                            del owner.rels[rId]  # Package: Relationships nu are drop_rel
                        except Exception:
                            log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)


def _clean_theme_and_fonts(doc, clean_font_table=False):
    """Tema + fontTable fără amprenta template-ului generator:
    fonturile temei (major/minor latin/ea/cs) -> Times New Roman,
    culorile accent1-6/hlink -> negru. FontTable: păstreazâ doar
    fonturile folosite efectiv în document/stiluri + Times New Roman
    (șterge Cambria/Calibri/MS Mincho etc. nefolosite)."""
    # theme/stylesWithEffects sunt părți blob în python-docx (fără _element
    # parsat) -> le procesăm prin lxml direct pe blob și rescriem _blob.
    try:
        from lxml import etree
        for part in doc.part.package.iter_parts():
            pname = str(part.partname).lower()
            if "theme" not in pname and "styleswitheffects" not in pname:
                continue
            el = etree.fromstring(part.blob)
            changed = False
            for node in el.iter():
                local = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
                if local in ("latin", "ea", "cs") and node.get("typeface") not in (None, FONT_MAIN):
                    node.set("typeface", FONT_MAIN)
                    changed = True
                elif local == "font" and node.get("typeface") not in (None, FONT_MAIN):
                    node.set("typeface", FONT_MAIN)
                    changed = True
                elif local in ("accent1", "accent2", "accent3", "accent4",
                                 "accent5", "accent6", "hlink"):
                    for clr in node.iter():
                        if isinstance(clr.tag, str) and clr.tag.split("}")[-1] == "srgbClr" and clr.get("val") != "000000":
                            clr.set("val", "000000")
                            changed = True
            if changed:
                part._blob = etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    if not clean_font_table:
        return
    try:
        used = {FONT_MAIN}
        roots = [doc.element, doc.styles.element]
        for section in doc.sections:
            for part in (section.header, section.first_page_header,
                         section.footer, section.first_page_footer):
                try:
                    if part is not None:
                        roots.append(part._element)
                except Exception:
                    log.debug("ignorat", exc_info=True)
        for root_el in roots:
            if root_el is None:
                continue
            for rf in root_el.iter(qn("w:rFonts")):
                for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                    v = rf.get(qn(a))
                    if v:
                        used.add(v)
        from lxml import etree
        # fontTable e tot parte blob în python-docx -> procesare prin lxml
        for part in doc.part.package.iter_parts():
            if str(part.partname).lower().endswith("fonttable.xml"):
                f_el = etree.fromstring(part.blob)
                have_tnr = False
                for f in list(f_el.findall(qn("w:font"))):
                    nm = f.get(qn("w:name")) or ""
                    if nm == FONT_MAIN:
                        have_tnr = True
                    if nm not in used:
                        f_el.remove(f)
                if not have_tnr:
                    nf = OxmlElement("w:font")
                    nf.set(qn("w:name"), FONT_MAIN)
                    fam = OxmlElement("w:family"); fam.set(qn("w:val"), "roman"); nf.append(fam)
                    pitch = OxmlElement("w:pitch"); pitch.set(qn("w:val"), "variable"); nf.append(pitch)
                    f_el.append(nf)
                part._blob = etree.tostring(f_el, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)


def _normalize_styles_tree(root_el) -> int:
    """Neutralizează un arbore de stiluri (styles.xml sau stylesWithEffects.xml):
    fără w:shd/w:highlight, rFonts -> TNR fără atribute-theme, w:color -> negru
    fără themeColor/tint/shade, culori de bordură (atribut w:color pe
    w:top/w:bottom/...) -> 000000 fără themeColor (ex. 4F81BD accent1 din
    stilurile Title/Intense Quote ale șablonului)."""
    changed = 0
    removals = []
    for el in root_el.iter():
        if el.tag in (qn("w:shd"), qn("w:highlight")):
            removals.append(el)
        elif el.tag == qn("w:rFonts"):
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                el.set(qn(a), FONT_MAIN)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                el.attrib.pop(qn(a), None)
            changed += 1
        elif el.tag == qn("w:color"):
            _force_black(el)
        elif el.get(qn("w:color")) is not None:
            # culoare de bordură ca atribut (pBdr/tcBorders/tblBorders...)
            if el.get(qn("w:color")) != "000000":
                el.set(qn("w:color"), "000000")
                changed += 1
            for a in ("w:themeColor", "w:themeTint", "w:themeShade"):
                if el.attrib.pop(qn(a), None) is not None:
                    changed += 1
    for el in removals:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
            changed += 1
    return changed


def _normalize_all_styles(doc) -> int:
    """Neutralizează TOATE definițiile din styles.xml, nu doar stilurile folosite:
    font TNR (fără atribute-theme), culoare neagră (fără themeColor/tint/shade),
    zero w:shd/w:highlight, limba ro-RO pe rPr-ul direct al fiecărui stil și
    pe docDefaults. Șablonul python-docx aduce ~168 de stiluri (cca. 158
    nefolosite — tabele „Light Shading Accent N” etc.) cu sute de w:shd și
    themeColor albastre în definiții: invizibile în Word, dar rămân ca urme
    în fișier dacă nu sunt atinse. Verificat pe documente generate local."""
    changed = 0
    try:
        styles_el = doc.styles.element
    except Exception:
        return 0
    # docDefaults: font/culoare/lang pe rPrDefault (iter loop-ul de mai jos
    # acoperă rFonts/color existente; aici creăm rFonts dacă lipsește)
    try:
        dd = styles_el.find(qn("w:docDefaults"))
        rd = dd.find(qn("w:rPrDefault")) if dd is not None else None
        if rd is not None:
            rPr = _ensure_rpr(rd)
            rf = _get_or_make_rpr_child(rPr, "w:rFonts")
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), FONT_MAIN)
            _set_lang_in_rpr(rPr)
    except Exception:
        log.debug("ignorat", exc_info=True)
    changed += _normalize_styles_tree(styles_el)
    for st in styles_el.findall(qn("w:style")):
        rPr = st.find(qn("w:rPr"))
        if rPr is not None:
            _set_lang_in_rpr(rPr)
    return changed


_STYLE_ALWAYS_KEEP = {
    "normal", "normal table", "table grid", "heading 1", "heading 2",
    "heading 3", "title", "subtitle", "caption", "hyperlink",
    "footnote text", "endnote text", "toc heading", "list paragraph",
    "quote", "intense quote", TITLE_PAGE_STYLE.lower(),
}


def _prune_unused_styles(doc) -> int:
    """Șterge definițiile de stiluri nefolosite din styles.xml + excepțiile
    w:lsdException (latentStyles rămâne, cu count=0).

    Folosit = închidere de dependențe (ca în literatura de specialitate
    python-docx-ng `Styles.usage()`): semințe = referințele directe
    (w:pStyle/w:rStyle/w:tblStyle/w:styleLink/w:numStyleLink) din TOATE
    părțile XML ale pachetului (corp, antete/subsoluri, footnotes etc.),
    stilurile w:default="1" și lista scurtă esențială (Normal nu se șterge
    niciodată — Word repară documentul fără el); închiderea urmează
    basedOn/next/link și orice referință de stil din definiția însăși."""
    try:
        styles_el = doc.styles.element
    except Exception:
        return 0
    style_els = list(styles_el.findall(qn("w:style")))
    by_id = {}
    for el in style_els:
        sid = el.get(qn("w:styleId"))
        if sid:
            by_id[sid] = el

    def _name(el):
        n = el.find(qn("w:name"))
        return ((n.get(qn("w:val")) or "").strip().lower()) if n is not None else ""

    seed = set()
    for el in style_els:
        sid = el.get(qn("w:styleId"))
        if not sid:
            continue
        nm = _name(el)
        if el.get(qn("w:default")) == "1" or nm in _STYLE_ALWAYS_KEEP or \
                re.match(r"toc [1-9]$", nm) or nm == TITLE_PAGE_STYLE.lower():
            seed.add(sid)
    ref_tags = {qn(t) for t in ("w:pStyle", "w:rStyle", "w:tblStyle",
                                "w:styleLink", "w:numStyleLink")}
    try:
        for part in doc.part.package.iter_parts():
            root_el = getattr(part, "_element", None)
            if root_el is None or root_el is styles_el:
                continue
            for el in root_el.iter():
                if el.tag in ref_tags:
                    v = el.get(qn("w:val"))
                    if v:
                        seed.add(v)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # închidere de dependențe din definițiile stilurilor deja păstrate
    keep = set(seed)
    stack = list(seed)
    while stack:
        el = by_id.get(stack.pop())
        if el is None:
            continue
        for sub in el.iter():
            if sub.tag in ref_tags:
                v = sub.get(qn("w:val"))
                if v and v in by_id and v not in keep:
                    keep.add(v)
                    stack.append(v)
            elif sub.tag in (qn("w:basedOn"), qn("w:next"), qn("w:link")):
                v = sub.get(qn("w:val"))
                if v and v in by_id and v not in keep:
                    keep.add(v)
                    stack.append(v)
    removed = 0
    for el in style_els:
        sid = el.get(qn("w:styleId"))
        if sid and sid not in keep:
            styles_el.remove(el)
            removed += 1
    # latentStyles: fără excepții (galeria Word se regenerează din elementul
    # latentStyles însuși); numărul mare de lsdException e amprenta șablonului
    latent = styles_el.find(qn("w:latentStyles"))
    if latent is not None:
        for exc in list(latent.findall(qn("w:lsdException"))):
            latent.remove(exc)
            removed += 1
        latent.set(qn("w:count"), "0")
    return removed


def _prune_unused_numbering(doc) -> int:
    """Șterge definițiile w:num/w:abstractNum nefolosite + neutralizează
    culorile/fonturile-theme din numbering rămas (fonturile explicite de
    glifuri — Symbol/Wingdings — NU se ating, deservesc marcajele listei)."""
    removed = 0
    try:
        part = doc.part.numbering_part
    except Exception:
        part = None
    if part is None:
        return 0
    try:
        num_el = part.element
    except Exception:
        return 0
    used_num_ids = set()
    try:
        for other in doc.part.package.iter_parts():
            if other is part:
                continue
            root_el = getattr(other, "_element", None)
            if root_el is None:
                continue
            for el in root_el.iter(qn("w:numId")):
                v = el.get(qn("w:val"))
                if v:
                    used_num_ids.add(v)
    except Exception:
        log.debug("ignorat", exc_info=True)
    num_els = {}
    for el in num_el.findall(qn("w:num")):
        num_els[el.get(qn("w:numId"))] = el
    abs_els = {}
    for el in num_el.findall(qn("w:abstractNum")):
        abs_els[el.get(qn("w:abstractNumId"))] = el
    kept_abs = set()
    for nid in used_num_ids:
        nel = num_els.get(nid)
        if nel is not None:
            ref = nel.find(qn("w:abstractNumId"))
            if ref is not None and ref.get(qn("w:val")):
                kept_abs.add(ref.get(qn("w:val")))
    # lanțuri numStyleLink între abstractNum-uri păstrate
    growing = True
    while growing:
        growing = False
        for aid in list(kept_abs):
            ael = abs_els.get(aid)
            link = ael.find(qn("w:numStyleLink")) if ael is not None else None
            if link is not None:
                lv = link.get(qn("w:val"))
                if lv and lv not in kept_abs:
                    kept_abs.add(lv)
                    growing = True
    for nid, el in num_els.items():
        if nid not in used_num_ids:
            num_el.remove(el)
            removed += 1
    for aid, el in abs_els.items():
        if aid not in kept_abs:
            num_el.remove(el)
            removed += 1
    for el in num_el.iter():
        if el.tag == qn("w:color"):
            _force_black(el)
        elif el.tag == qn("w:rFonts"):
            had_theme = any(qn(a) in el.attrib for a in
                            ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"))
            if had_theme:
                for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                    el.set(qn(a), FONT_MAIN)
                for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                    el.attrib.pop(qn(a), None)
    return removed


def _clean_styles_with_effects(doc) -> int:
    """Curăță partea stylesWithEffects.xml (copia Word-2010 a stilurilor):
    python-docx o păstrează la salvare cu toată definițiile șablonului
    (~438 KB, >1000 themeColor). Păstrăm numai stilurile rămase în
    styles.xml după tăiere și le normalizăm ca acolo; umpluturile/efectele
    DrawingML (a:srgbClr/a:schemeClr) -> negru/dk1."""
    removed = 0
    try:
        kept_ids = {el.get(qn("w:styleId"))
                    for el in doc.styles.element.findall(qn("w:style"))}
    except Exception:
        return 0
    try:
        from lxml import etree
        for part in doc.part.package.iter_parts():
            if not str(part.partname).lower().endswith("styleswitheffects.xml"):
                continue
            el = etree.fromstring(part.blob)
            _normalize_styles_tree(el)
            for node in el.iter():
                local = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
                if local == "srgbClr" and node.get("val") not in (None, "000000"):
                    node.set("val", "000000")
                elif local == "schemeClr" and node.get("val") not in (None, "dk1", "phClr"):
                    node.set("val", "dk1")
            for st in list(el.findall(qn("w:style"))):
                sid = st.get(qn("w:styleId"))
                if sid and sid not in kept_ids:
                    el.remove(st)
                    removed += 1
            latent = el.find(qn("w:latentStyles"))
            if latent is not None:
                for exc in list(latent.findall(qn("w:lsdException"))):
                    latent.remove(exc)
                    removed += 1
                latent.set(qn("w:count"), "0")
            part._blob = etree.tostring(el, xml_declaration=True,
                                         encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    return removed


def _remove_empty_paragraphs(doc):
    """Paragrafe goale din corp (nu din tabele) eliminate, indiferent de
    document: spațierea rămâne pe spațierea de paragraf, nu pe linii goale.
    Se păstrează: cele cu stilul foii de titlu (liniile ei intenționate),
    imagine, page break, sectPr, câmpuri/bookmark-uri."""
    removed = 0
    for p in list(doc.paragraphs):
        if p.text.strip():
            continue
        try:
            if p.style is not None and p.style.name == TITLE_PAGE_STYLE:
                continue
        except Exception:
            log.debug("ignorat", exc_info=True)
        if _para_has_image(p):
            continue
        if any(br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br"))):
            continue
        pPr = p._p.pPr
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            continue
        if (p._p.find(".//" + qn("w:bookmarkStart")) is not None
                or p._p.find(".//" + qn("w:fldSimple")) is not None
                or p._p.find(".//" + qn("w:instrText")) is not None):
            continue
        parent = p._p.getparent()
        if parent is not None:
            parent.remove(p._p)
            removed += 1
    return removed


def _set_image_alt_texts(doc):
    """Alt-text pentru imaginile inline fără descr: legenda următoare de tip
    „Figura …” dacă există, altfel „Imagine N”. Imaginile rămân neatinse."""
    count = 0
    paras = list(doc.paragraphs)
    for idx, p in enumerate(paras):
        for r in p._p.iter(qn("w:r")):
            if not _run_has_image(r):
                continue
            for node in r.iter():
                if not node.tag.endswith("}docPr"):
                    continue
                if (node.get("descr") or "").strip():
                    continue
                caption = None
                for q in list(paras[idx + 1: idx + 4]) + list(reversed(paras[max(0, idx - 3):idx])):
                    if CAPTION_FIG_RE.match(q.text.strip()):
                        caption = q.text.strip()
                        break
                    if q.text.strip():
                        break
                text = caption or f"Imagine {count + 1}"
                node.set("descr", text)
                if not (node.get("title") or "").strip():
                    node.set("title", text[:80])
                count += 1
    return count


def _strip_tag_everywhere(container, tag_name: str):
    """Șterge TOATE instanțele unui tag dintr-un container (recursiv)."""
    removed = 0
    t = qn(tag_name)
    for el in list(container.iter(t)):
        el.getparent().remove(el)
        removed += 1
    return removed


def _force_black(color_el):
    if color_el is None:
        return
    color_el.set(qn("w:val"), "000000")
    for attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
        color_el.attrib.pop(qn(attr), None)


def _output_run_font(r_elem, parent_para, size=None, bold=None, black=True):
    """Setează fontul/color/dimensiune pe un run (fără a-l suprascrie integral)."""
    run = Run(r_elem, parent_para)
    run.font.name = FONT_MAIN
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if black:
        run.font.color.rgb = RGBColor(0, 0, 0)

    # rPr poate lipsi la run-urile create de AI: îl creăm (fără return timpuriu,
    # care pierdea w:lang pe run-urile fără rPr propriu)
    rPr = _ensure_rpr(r_elem)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        _insert_rpr_child(rPr, rFonts)
    rFonts.set(qn("w:ascii"), FONT_MAIN)
    rFonts.set(qn("w:hAnsi"), FONT_MAIN)
    rFonts.set(qn("w:cs"), FONT_MAIN)
    rFonts.set(qn("w:eastAsia"), FONT_MAIN)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rFonts.attrib.pop(qn(attr), None)
    if size is not None:
        szCs = _get_or_make_rpr_child(rPr, "w:szCs")
        szCs.set(qn("w:val"), str(int(size * 2)))
    # limba documentului -> ro-RO (verificare ortografie), order-safe
    _set_lang_in_rpr(rPr)


# ---------------------------------------------------------------------------
# Curățare text
# ---------------------------------------------------------------------------

# Markdown doar în context: "# Titlu", "*cuvânt*", "---" pe linie separată.
# Nu mai șterge #, * sau - din textul obișnuit (ex. "co--op", "*" de notă).
RE_MD_HASHES = re.compile(r"(?<!\S)#{1,6}(?=\s)")     # "# Titlu" / "### Subtitlu"
RE_MD_STARS = re.compile(r"\*{1,3}(?=\S)|(?<=\S)\*{1,3}")  # **bold** / *italic*
RE_MD_HRULE = re.compile(r"(?<!\S)-{3,}(?!\S)")        # "---" izolat
RE_INVISIBLE_LEGACY = re.compile("[\u200b\u200c\u200d\u2060\ufeff]")
RE_INVISIBLE = RE_INVISIBLE_LEGACY  # compatibilitate: setul „clasic” (curățare simplă)
RE_DOUBLE_SPACE = re.compile(r" {2,}")

# ---------------------------------------------------------------------------
# Detectare/curățare profundă AI: caractere invizibile Unicode, metadate ascunse
#
# Principiu: agresiv cu adevăratele invizibile din documentele latine/române,
# conservator cu caracterele legitime — ZWJ/ZWNJ păstrate în emoji și în text
# arab/persan, mărcile bidi păstrate în scriere RTL, selectorii de variație
# păstrați lângă emoji, textul alb de pe fond umbrit (antete de tabel) păstrat.
# Scanarea (scan_ai_traces) raportează tot, inclusiv ce se păstrează intenționat
# la curățare; indicatorii stilistici sunt raport, nu dovadă de autorat AI.
# ---------------------------------------------------------------------------

# Orice spațiu Unicode exotic -> spațiu normal (apoi se colapsează spațiul dublu)
_UNICODE_SPACE_CPS = ([0x00A0, 0x1680, 0x202F, 0x205F, 0x3000, 0x2028, 0x2029]
                      + list(range(0x2000, 0x200B)))
# Întotdeauna de eliminat (invizibile fără rol vizual în documente academice):
# ZWSP/WJ/BOM, soft hyphen, combining grapheme joiner, operatori matematici
# invizibili, 180E, caracterele-tag (smuggling/subdivision flags), caractere
# de control C0/C1 (cu excepția tab/newline, care în w:t nu apar ca atare).
_DEEP_REMOVE_CPS = (
    [0x200B, 0x2060, 0xFEFF, 0x00AD, 0x034F, 0x180E, 0x2065,
     0x2061, 0x2062, 0x2063, 0x2064]
    + list(range(0xE0001, 0xE0002)) + list(range(0xE0020, 0xE0080))
    + [cp for cp in range(0x00, 0x20) if cp not in (0x09, 0x0A, 0x0D)]
    + list(range(0x7F, 0xA0))
)
_DEEP_REMOVE_MAP = {cp: None for cp in _DEEP_REMOVE_CPS}
_DEEP_REMOVE_MAP.update({cp: 0x20 for cp in _UNICODE_SPACE_CPS})
# ZWJ/ZWNJ: eliminabile doar fără emoji/RTL în același fragment
_RE_ZWJ_ZWNJ = re.compile("[\u200c\u200d]")
# Bidi: în text latin se elimină tot; în RTL rămân mărcile de direcție, dar
# embeddings/overrides (202A-202E, „Trojan Source”) se elimină mereu.
_RE_BIDI_ALL = re.compile("[\u061c\u200e\u200f\u202a-\u202e\u2066-\u206f]")
_RE_BIDI_OVERRIDE = re.compile("[\u202a-\u202e]")
# Variation selectors: fără emoji în fragment sunt invizibile inutile
_RE_VAR_SELECTORS = re.compile("[\ufe00-\ufe0f\U000e0100-\U000e01ef]")


def _build_math_alnum_map() -> dict:
    """Traducere pentru litere/cifre „matematice” (𝐀, 𝘢, 𝟏…) și fullwidth
    (ＡＢＣ): NFKC le reduce la ASCII de bază — semnătură tipică de text
    generat/copiat, invizibilă ca diferență față de formatarea reală bold."""
    out = {}
    for cp in range(0x1D400, 0x1D800):
        ch = chr(cp)
        decomp = unicodedata.normalize("NFKC", ch)
        if decomp != ch and len(decomp) == 1 and decomp.isalnum():
            out[cp] = decomp
    for cp in range(0xFF01, 0xFF5F):  # fullwidth, incl. punctuație
        ch = chr(cp)
        decomp = unicodedata.normalize("NFKC", ch)
        if decomp != ch and len(decomp) == 1 and ord(decomp) < 0x80:
            out[cp] = decomp
    return out


_MATH_ALNUM_MAP = _build_math_alnum_map()

# Fragmente de citare rămase din chat-uri AI în textul copiat
AI_CITATION_RES = [
    ("oaicite_brackets", re.compile(r"【\s*(?:oaicite|oai[-_ ]?cite|turn\d|contentReference|cite)\b[^】]*】", re.IGNORECASE)),
    ("oaicite_paranteze", re.compile(r"\[\s*oaicite[^\]]*\]", re.IGNORECASE)),
    ("contentReference", re.compile(r"contentReference\s*\[[^\]]*\]", re.IGNORECASE)),
    ("turn_search", re.compile(r"\bturn\d+(?:search|view|fetch|news|images?|open)\d*\b", re.IGNORECASE)),
    ("oaicite_token", re.compile(r"\b(?:oaicite|oai[-_ ]cite|chatgpt[-_]citation|copilot[-_]citation)\b[^\s.,;:()\[\]{}]*", re.IGNORECASE)),
]

# Parametri de tracking AI într-un URL scris ca text simplu
_AI_TRACKING_TOKENS = ("chatgpt", "openai", "copilot", "claude", "gemini", "perplexity")
_RE_AI_UTM_MID = re.compile(
    r"([?&])utm_(?:source|medium|campaign|term|content)=[^&\s'\"<>\)]*?"
    r"(?:chatgpt|openai|copilot|claude|gemini|perplexity)[^&\s'\"<>\)]*&", re.IGNORECASE)
_RE_AI_UTM_END = re.compile(
    r"[?&]utm_(?:source|medium|campaign|term|content)=[^&\s'\"<>\)]*?"
    r"(?:chatgpt|openai|copilot|claude|gemini|perplexity)[^&\s'\"<>\)]*", re.IGNORECASE)
_RE_OAICITE_PARAM = re.compile(r"([?&])oaicite=[^&\s'\"<>\)]*&|[?&]oaicite=[^&\s'\"<>\)]*")


def _text_has_rtl(s: str) -> bool:
    return any(("\u0590" <= ch <= "\u08ff") or ("\ufb1d" <= ch <= "\ufdfd")
               or ("\ufe70" <= ch <= "\ufeff" and ch != "\ufeff") for ch in s)


def _text_has_emoji(s: str) -> bool:
    return any(ord(ch) >= 0x1F000 or 0x2600 <= ord(ch) <= 0x27BF
               or 0x2300 <= ord(ch) <= 0x23FF for ch in s)


def _strip_ai_tracking_in_text(s: str) -> str:
    """Elimină parametrii utm_* cu valori AI + oaicite= dintr-un URL-text."""
    s = _RE_AI_UTM_MID.sub(r"\1", s)
    s = _RE_AI_UTM_END.sub("", s)
    s = _RE_OAICITE_PARAM.sub(lambda m: (m.group(1) if m.group(1) else ""), s)
    # „url/?” rămas fără parametri -> scoate „?”-ul singuratic înainte de spațiu/final
    s = re.sub(r"\?(?=[\s.,;:\)\]]|$)", "", s)
    return s


def _fix_quotes(s: str) -> str:
    """Ghilimele românești: „deschidere” ... ”închidere”.
    "..."  -> „...”   (pereche, alternant)
    «...»  -> „...”
    “      -> „       (deschiderea AI) — închiderea ” rămâne corectă
    """
    out = []
    straight_open = True  # următorul " este de deschidere
    for ch in s:
        if ch == "\u201C":          # “
            out.append("\u201E")
        elif ch == "\u00AB":        # «
            out.append("\u201E")
        elif ch == "\u00BB":        # »
            out.append("\u201D")
        elif ch == '"':
            out.append("\u201E" if straight_open else "\u201D")
            straight_open = not straight_open
        else:
            out.append(ch)
    return "".join(out)


def clean_text(s: str, deep: bool = True) -> str:
    """Curățare text per fragment w:t.

    deep=False: comportamentul clasic (ZWSP/ZWNJ/ZWJ/WJ/BOM + NBSP + markdown).
    deep=True: + spații Unicode exotice, soft hyphen, tag/control chars,
    operatori invizibili, bidi (cu excepții RTL/emoji), litere matematice/
    fullwidth normalizate la ASCII, fragmente de citare AI și parametri
    utm AI din URL-urile scrise ca text."""
    if not s:
        return s
    if not deep:
        s = RE_INVISIBLE_LEGACY.sub("", s)
        s = s.replace("\u00a0", " ")
    else:
        for _label, rx in AI_CITATION_RES:
            s = rx.sub("", s)
        if _MATH_ALNUM_MAP:
            s = s.translate(_MATH_ALNUM_MAP)
        s = s.translate(_DEEP_REMOVE_MAP)
        if not (_text_has_rtl(s) or _text_has_emoji(s)):
            s = _RE_ZWJ_ZWNJ.sub("", s)
        if _text_has_rtl(s):
            s = _RE_BIDI_OVERRIDE.sub("", s)
        else:
            s = _RE_BIDI_ALL.sub("", s)
        if not _text_has_emoji(s):
            s = _RE_VAR_SELECTORS.sub("", s)
        s = _strip_ai_tracking_in_text(s)
    s = RE_MD_HASHES.sub("", s)
    s = RE_MD_STARS.sub("", s)
    s = RE_MD_HRULE.sub("", s)
    s = _fix_quotes(s)
    s = RE_DOUBLE_SPACE.sub(" ", s)
    return s


# ---------------------------------------------------------------------------
# Scanare AI (fără modificări) + curățare profundă a urmelor invizibile/ascunse
# ---------------------------------------------------------------------------

_RE_ANY_AI_CHAR = re.compile(
    "[\u00a0\u00ad\u034f\u061c\u1680\u180e\u2000-\u200d\u200f\u2028-\u202f"
    "\u205f\u2060-\u206f\u3000\ufe00-\ufe0f\ufeff\uff01-\uff5e"
    "\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f"
    "\U000e0001\U000e0020-\U000e007f\U000e0100-\U000e01ef\U0001d400-\U0001d7ff]")

AI_PHRASE_PATTERNS = [
    ("formulă „model de limbaj”", re.compile(r"\bca model de limbaj\b|\bmodel de limbaj AI\b", re.IGNORECASE)),
    ("formulă de concluzie", re.compile(r"(?:în|in) concluzie,?\s+este (important|esențial|esential|crucial)", re.IGNORECASE)),
    ("„este important să…”", re.compile(r"\beste (important|esențial|esential|crucial|necesar) (să\s+menționăm|sa mentionam|de menționat|de mentionat)\b", re.IGNORECASE)),
    ("„merită/trebuie menționat”", re.compile(r"\b(merită|merita|trebuie) menționat\b|\b(merita|trebuie) mentionat\b", re.IGNORECASE)),
    ("asistent AI (EN)", re.compile(r"as an AI language model|as an AI\b|i hope this helps", re.IGNORECASE)),
    ("deschideri „certainly/delve” (EN)", re.compile(r"\bcertainly[,!]\b|\bdelve into\b", re.IGNORECASE)),
    ("tranziții furthermore/moreover (EN)", re.compile(r"\bfurthermore\b|\bmoreover\b", re.IGNORECASE)),
]

AI_CUSTOM_PROP_RE = re.compile(
    r"chatgpt|openai|anthropic|claude|gemini|copilot|perplexity|python[-_ ]docx|"
    r"pandoc|generated[-_ ]?by|\bllm\b|\bai[-_ ]?(tool|generator|generated|source)\b",
    re.IGNORECASE)


def _ai_char_category(ch: str):
    cp = ord(ch)
    if cp == 0x00A0:
        return "nbsp"
    if cp in (0x2028, 0x2029):
        return "line_paragraph_sep"
    if cp in _UNICODE_SPACE_CPS:
        return "unicode_spaces"
    if cp == 0x200B:
        return "zwsp"
    if cp in (0x200C, 0x200D):
        return "zwj_zwnj"
    if cp in (0x2060, 0xFEFF, 0x180E):
        return "word_joiner_bom"
    if cp == 0x00AD:
        return "soft_hyphen"
    if cp in (0x200E, 0x200F, 0x061C):
        return "bidi_marks"
    if 0x202A <= cp <= 0x202E or 0x2066 <= cp <= 0x2069:
        return "bidi_controls"
    if 0x206A <= cp <= 0x206F:
        return "bidi_deprecated"
    if cp == 0x034F or cp == 0x2065 or 0x2061 <= cp <= 0x2064:
        return "invisible_operators"
    if cp == 0xE0001 or 0xE0020 <= cp <= 0xE007F:
        return "tag_chars"
    if 0xFE00 <= cp <= 0xFE0F or 0xE0100 <= cp <= 0xE01EF:
        return "variation_selectors"
    if (cp < 0x20 and cp not in (0x09, 0x0A, 0x0D)) or 0x7F <= cp <= 0x9F:
        return "control_chars"
    if cp >= 0x1D400 and cp in _MATH_ALNUM_MAP:
        return "math_alphanumeric"
    if 0xFF01 <= cp <= 0xFF5E:
        return "fullwidth"
    return None


def _visible_context(text: str, idx: int) -> str:
    start = max(0, idx - 28)
    end = min(len(text), idx + 29)
    out = []
    for ch in text[start:end]:
        if ch in "\r\n\t":
            out.append(" ")
        elif _ai_char_category(ch):
            out.append(f"<U+{ord(ch):04X}>")
        else:
            out.append(ch)
    return "".join(out).strip()


def _part_tree(part):
    """(rădăcină XML, necesită rescriere blob) pentru o parte de pachet."""
    root = getattr(part, "_element", None)
    if root is not None:
        return root, False
    try:
        from lxml import etree
        return etree.fromstring(part.blob), True
    except Exception:
        return None, False


def _write_part_tree(part, root):
    from lxml import etree
    part._blob = etree.tostring(root, xml_declaration=True,
                                 encoding="UTF-8", standalone=True)


def _extra_story_parts(doc):
    """Părți footnotes/endnotes/comments (pot fi blob neparsate de python-docx)."""
    out = []
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return out
    for part in parts:
        pname = str(getattr(part, "partname", "")).lower()
        if pname.endswith("footnotes.xml") or pname.endswith("endnotes.xml") \
                or pname.endswith("comments.xml"):
            out.append(part)
    return out


def _story_roots(doc, include_extra=True):
    """Corp + antete/subsoluri (+ footnotes/endnotes/comments dacă s-a cerut)."""
    roots, seen = [], set()

    def _add(el):
        if el is not None and id(el) not in seen:
            seen.add(id(el))
            roots.append(el)

    try:
        _add(doc.element.body)
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        for section in doc.sections:
            for part in (section.header, section.first_page_header,
                         section.footer, section.first_page_footer):
                try:
                    if part is not None:
                        _add(part._element)
                except Exception:
                    log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    if include_extra:
        for part in _extra_story_parts(doc):
            root, _parsed = _part_tree(part)
            _add(root)
    return roots


def _run_plain_text(r_elem) -> str:
    return "".join((t.text or "") for t in r_elem.iter(qn("w:t")))


def _xml_on(el) -> bool:
    if el is None:
        return False
    val = (el.get(qn("w:val")) or "").lower()
    return val not in ("0", "false", "off", "none")


def _run_on_shaded_background(r_elem) -> bool:
    """True dacă run-ul stă pe fond colorat (w:shd/w:highlight propriu sau pe
    paragraf/celulă) — atunci textul alb e legitim (ex. antet de tabel)."""
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is not None and (rPr.find(qn("w:shd")) is not None
                            or _xml_on(rPr.find(qn("w:highlight")))):
        return True
    el = r_elem.getparent()
    steps = 0
    while el is not None and steps < 14:
        # umbrirea e copil al w:p (w:pPr) / w:tc (w:tcPr), nu strămoș în sine
        pr = None
        if el.tag == qn("w:p"):
            pr = el.find(qn("w:pPr"))
        elif el.tag == qn("w:tc"):
            pr = el.find(qn("w:tcPr"))
        if pr is not None and pr.find(qn("w:shd")) is not None:
            return True
        if el.tag == qn("w:body"):
            break
        el = el.getparent()
        steps += 1
    return False


def _hidden_run_reason(r_elem):
    """Motivul pentru care un run e invizibil: vanish / tiny_font / white_text."""
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        return None
    for tag in ("w:vanish", "w:specVanish", "w:webHidden"):
        if _xml_on(rPr.find(qn(tag))):
            return "vanish"
    sz = rPr.find(qn("w:sz"))
    if sz is not None:
        try:
            if int(sz.get(qn("w:val")) or "999") <= 4:  # ≤2 pt (valori în ½ pt)
                return "tiny_font"
        except (TypeError, ValueError):
            pass
    color = rPr.find(qn("w:color"))
    if color is not None and (color.get(qn("w:val")) or "").upper() == "FFFFFF" \
            and not _run_on_shaded_background(r_elem):
        return "white_text"
    return None


def _clean_tree_hidden_runs(root) -> dict:
    counts = {"vanish": 0, "white_text": 0, "tiny_font": 0, "chars": 0}
    if root is None:
        return counts
    for r in list(root.iter(qn("w:r"))):
        if _run_has_image(r):
            continue  # protecție imagini: niciodată nu ștergem run cu imagine
        text = _run_plain_text(r)
        if not text.strip():
            continue  # run-uri de câmp (PAGE etc.) fără text vizibil rămân intacte
        reason = _hidden_run_reason(r)
        if reason is None:
            continue
        parent = r.getparent()
        if parent is not None:
            parent.remove(r)
            counts[reason] += 1
            counts["chars"] += len(text)
    counts["runs"] = counts["vanish"] + counts["white_text"] + counts["tiny_font"]
    return counts


def _clean_hidden_text(doc) -> dict:
    """Șterge run-urile invizibile din corp/antete (nu din note — vezi extra)."""
    total = {"vanish": 0, "white_text": 0, "tiny_font": 0, "chars": 0, "runs": 0}
    for root in _story_roots(doc, include_extra=False):
        c = _clean_tree_hidden_runs(root)
        for k in total:
            total[k] += c.get(k, 0)
    return total


def _clean_extra_story_parts(doc, deep=True) -> dict:
    """Curăță textul invizibil + run-urile ascunse din footnotes/endnotes/comments."""
    stats = {"extra_text_nodes": 0, "extra_hidden_runs": 0}
    for part in _extra_story_parts(doc):
        root, parsed = _part_tree(part)
        if root is None:
            continue
        changed = False
        hidden = _clean_tree_hidden_runs(root)
        stats["extra_hidden_runs"] += hidden.get("runs", 0)
        changed = changed or bool(hidden.get("runs"))
        for t in root.iter(qn("w:t")):
            old = t.text or ""
            new = clean_text(old, deep=deep)
            if new != old:
                t.text = new
                stats["extra_text_nodes"] += 1
                changed = True
        if changed and parsed:
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return stats


def _accept_tracked_in_tree(root) -> dict:
    """Acceptă toate reviziile dintr-un arbore: w:ins -> dezlewit (păstrat),
    w:del/w:moveFrom -> șters, marcaje *Change șterse (formatarea curentă rămâne)."""
    counts = {"insertions": 0, "deletions": 0, "format_changes": 0}
    if root is None:
        return counts
    for el in reversed(list(root.iter())):
        if not isinstance(el.tag, str):
            continue
        parent = el.getparent()
        if parent is None:
            continue
        local = el.tag.split("}")[-1]
        if local in ("ins", "moveTo"):
            idx = list(parent).index(el)
            for off, child in enumerate(list(el)):
                parent.insert(idx + off, child)
            parent.remove(el)
            counts["insertions"] += 1
        elif local in ("del", "moveFrom"):
            parent.remove(el)
            counts["deletions"] += 1
        elif local in ("moveFromRangeStart", "moveFromRangeEnd",
                       "moveToRangeStart", "moveToRangeEnd"):
            parent.remove(el)
        elif local.endswith("Change"):
            parent.remove(el)
            counts["format_changes"] += 1
    return counts


def _accept_tracked_changes(doc) -> dict:
    total = {"insertions": 0, "deletions": 0, "format_changes": 0}
    for root in _story_roots(doc, include_extra=False):
        c = _accept_tracked_in_tree(root)
        for k in total:
            total[k] += c[k]
    for part in _extra_story_parts(doc):
        root, parsed = _part_tree(part)
        if root is None:
            continue
        c = _accept_tracked_in_tree(root)
        for k in total:
            total[k] += c[k]
        if parsed and any(c.values()):
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return total


def _is_ai_tracking_param(name: str, value: str) -> bool:
    nl = (name or "").lower()
    vl = (value or "").lower()
    if nl in ("oaicite", "ai_source", "ai_referrer", "chatgpt_source"):
        return True
    return nl.startswith("utm_") and any(tok in vl for tok in _AI_TRACKING_TOKENS)


def _strip_ai_tracking_from_url(url: str):
    """(url nou, nr. parametri eliminați) — doar parametri AI, restul rămâne."""
    try:
        parts = urlsplit(url)
    except Exception:
        return url, 0
    if not parts.query:
        return url, 0
    try:
        pairs = parse_qsl(parts.query, keep_blank_values=True)
    except Exception:
        return url, 0
    kept = [(k, v) for k, v in pairs if not _is_ai_tracking_param(k, v)]
    removed = len(pairs) - len(kept)
    if not removed:
        return url, 0
    new = urlunsplit((parts.scheme, parts.netloc, parts.path,
                      urlencode(kept, doseq=True), parts.fragment))
    return new, removed


def _clean_ai_hyperlinks(doc) -> dict:
    stats = {"links_modified": 0, "params_removed": 0}
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return stats
    seen = set()
    for part in parts:
        try:
            rels = list(part.rels.values())
        except Exception:
            continue
        for rel in rels:
            if id(rel) in seen:
                continue
            seen.add(id(rel))
            try:
                if not rel.is_external:
                    continue
                target = rel.target_ref
            except Exception:
                continue
            if not isinstance(target, str):
                continue
            new_url, removed = _strip_ai_tracking_from_url(target)
            if removed:
                try:
                    rel._target = new_url
                    stats["links_modified"] += 1
                    stats["params_removed"] += removed
                except Exception:
                    log.debug("ignorat", exc_info=True)
    return stats


def _drop_package_part(doc, part):
    """Elimină relațiile către `part` (modelul folosit pentru thumbnail)."""
    try:
        pkg = doc.part.package
        owners = [pkg] + list(pkg.iter_parts())
    except Exception:
        return
    for owner in owners:
        try:
            rids = list(owner.rels.keys())
        except Exception:
            continue
        for rId in rids:
            try:
                rel = owner.rels[rId]
                if rel.is_external or rel.target_part is not part:
                    continue
            except Exception:
                continue
            try:
                owner.drop_rel(rId)
            except Exception:
                try:
                    del owner.rels[rId]
                except Exception:
                    log.debug("ignorat", exc_info=True)


def _custom_properties(doc):
    """[(nume, element Property, parte, rădăcină, parsată)] din docProps/custom.xml."""
    out = []
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return out
    for part in parts:
        if not str(getattr(part, "partname", "")).lower().endswith("docprops/custom.xml"):
            continue
        root, parsed = _part_tree(part)
        if root is None:
            continue
        for child in list(root):
            if isinstance(child.tag, str) and child.tag.split("}")[-1] == "Property":
                out.append((child.get("name") or "", child, part, root, parsed))
    return out


def _clean_ai_custom_properties(doc) -> int:
    """Șterge proprietățile custom care numesc un instrument AI/generator."""
    removed = 0
    by_part = {}
    for name, el, part, root, parsed in _custom_properties(doc):
        if AI_CUSTOM_PROP_RE.search(name or ""):
            by_part.setdefault(id(part), (part, root, parsed, []))[3].append(el)
    for part, root, parsed, els in by_part.values():
        for el in els:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                removed += 1
        remaining = [c for c in list(root)
                     if isinstance(c.tag, str) and c.tag.split("}")[-1] == "Property"]
        if not remaining:
            _drop_package_part(doc, part)
        elif parsed:
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return removed


def _clear_app_company_manager(doc) -> int:
    cleared = 0
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return 0
    for part in parts:
        if not str(getattr(part, "partname", "")).lower().endswith("docprops/app.xml"):
            continue
        root, parsed = _part_tree(part)
        if root is None or not parsed:
            continue
        changed = False
        for node in root.iter():
            if isinstance(node.tag, str) and node.tag.split("}")[-1] in ("Company", "Manager") \
                    and (node.text or "").strip():
                node.text = None
                cleared += 1
                changed = True
        if changed:
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return cleared


def _quick_problem_char_count(doc) -> int:
    total = 0
    for root in _story_roots(doc, include_extra=True):
        for t in root.iter(qn("w:t")):
            if t.text:
                total += len(_RE_ANY_AI_CHAR.findall(t.text))
    return total


def _paragraph_scan_text(p_el) -> str:
    """Textul unui paragraf, cu w:tab reprezentat ca '\\t' (pentru SNOW-cozi)."""
    parts = []
    for el in p_el.iter():
        if el.tag == qn("w:t"):
            parts.append(el.text or "")
        elif el.tag == qn("w:tab"):
            parts.append("\t")
        elif el.tag == qn("w:br") and el.get(qn("w:type")) == "page":
            parts.append("\n")
    return "".join(parts)


_AI_BLUE_FILLS = set(AI_BLUE_COLORS) | {
    "D9E2F3", "DDEBF7", "BDD7EE", "B4C6E7", "DAEEF3", "D9E1F2", "DBE5F1",
    "E7EAF1", "DCE6F1", "C5D9F1", "A9C4E4", "8EAADB", "2E75B6",
    "D3DFEE", "365F91", "4F81BD",  # accent1 din definițiile Light Shading
}


def _generator_fingerprint(doc, pkg_parts, meta, em_dash_per_1000=0.0, words_count=0) -> dict:
    """Amprentă de document generat programmatic/automat, dincolo de invizibile.

    Două familii de dovezi, punctate transparent (nu e „scor AI”):
    - generator: metadate/șablon (nume de generator în core properties, data
      exactă a șablonului implicit python-docx 2013-12-23, TotalTime=0,
      revizie mică cu decalaj mare created→modified, autor ≠ modificator,
      balast de șablon: ~164 stiluri + sute de excepții latentStyles,
      stylesWithEffects mare, părți customXml rămase de la șablon);
    - vizual/structură: toate tabelele în același stil colorat „Accent”
      (Light Shading Accent 1 → albastru din definiția stilului, nu din
      document), culori/umbrire/highlight directe, Title+Subtitle și tabel
      de identificare la început, antet-branding cu majuscule, anomalii de
      ierarhie a titlurilor (H1 folosit pentru tot, enumerări a) b) c)),
      formatare directă pe aproape fiecare run, temă Office ≠ font corp,
      frecvență mare a liniuțelor lungi.
    Un document uman „frumos” poate aduna câteva puncte vizuale; verdictul
    „confirmat” cade doar pe dovezi de generator (metadate/șablon)."""
    indicators = []
    human_indicators = []

    def add(code, label, points, detail, kind):
        indicators.append({"code": code, "label": label, "points": int(points),
                           "detail": detail, "kind": kind})

    def add_human(code, label, points, detail):
        """Dovezi de document uman/editare reală în Word (contrabalansează
        punctajul vizual la verdictul neconfirmat; nu anulează niciodată
        dovezile definitive de generator din metadate)."""
        human_indicators.append({"code": code, "label": label,
                                 "points": int(points), "detail": detail})

    # --- generator: nume de instrument în metadate ---
    try:
        cp = doc.core_properties
        core_vals = {}
        for attr in ("author", "last_modified_by", "title", "subject", "keywords",
                     "category", "comments", "identifier", "version"):
            val = getattr(cp, attr, None)
            if val:
                core_vals[attr] = str(val)
        gen_re = re.compile(r"python-docx|pandoc|libreoffice|generated by|"
                            r"generat\w*\s+de\s+(python|pandoc|libre)|docx\s*generator", re.IGNORECASE)
        gen_fields = [f"{k}={v}" for k, v in core_vals.items() if gen_re.search(v)]
        if gen_fields:
            add("generator_name_in_metadata",
                "Numele unui generator în metadate (core properties)", 35,
                "; ".join(gen_fields)[:160], "generator")
        created_dt, modified_dt = cp.created, cp.modified
        if created_dt is not None:
            cdate = created_dt.strftime("%Y-%m-%d")
            if cdate == "2013-12-23" or created_dt.year <= 2013:
                add("python_docx_default_date",
                    "Data creării = șablonul implicit python-docx (2013-12-23)", 20,
                    f"created={created_dt.isoformat()}", "generator")
            elif created_dt.year < 2020 and modified_dt is not None \
                    and (modified_dt - created_dt).days > 365 \
                    and (getattr(cp, "revision", None) or 99) <= 3:
                add("template_age_gap",
                    "Creat acum ani (șablon vechi), revizie mică, modificat recent", 8,
                    f"created={cdate}, modified={modified_dt.date()}, "
                    f"revision={getattr(cp, 'revision', None)}", "generator")
        author_v = (getattr(cp, "author", "") or "").strip()
        last_v = (getattr(cp, "last_modified_by", "") or "").strip()
        if author_v and last_v and author_v != last_v:
            add("author_modified_mismatch",
                "Autor ≠ ultima modificare (document „pe computer personal”?)", 6,
                f"author={author_v}, last_modified_by={last_v}", "generator")
    except Exception:
        log.debug("ignorat", exc_info=True)
    app = (meta or {}).get("app") or {}
    if str(app.get("TotalTime", "")).strip() == "0":
        add("total_time_zero", "TotalTime=0 în docProps/app.xml (editare de 0 minute)", 8,
            "TotalTime=0", "generator")
    # --- generator: balast de șablon ---
    try:
        styles_el = doc.styles.element
        style_count = len(styles_el.findall(qn("w:style")))
        latent = styles_el.find(qn("w:latentStyles"))
        latent_n = len(latent.findall(qn("w:lsdException"))) if latent is not None else 0
    except Exception:
        style_count, latent_n = None, 0
    template_bloat = False
    if style_count is not None and style_count >= 150 and latent_n >= 250:
        template_bloat = True
        add("template_style_bloat",
            "Balast de șablon implicit: ~164 stiluri + sute de excepții latent", 12,
            f"styles={style_count}, latentStyles={latent_n}", "generator")
    swe_kb = (meta or {}).get("styles_with_effects_kb")
    if swe_kb and swe_kb > 100 and not template_bloat:
        add("styles_with_effects_bloat",
            "stylesWithEffects.xml mare (copia șablonului generatorului)", 8,
            f"stylesWithEffects={swe_kb} KB", "generator")
    custom_xml_parts = [str(p.partname) for p in (pkg_parts or [])
                        if "customxml" in str(getattr(p, "partname", "")).lower()]
    if custom_xml_parts:
        add("customxml_template_parts",
            "Părți customXml rămase de la șablon/generator", 4,
            ", ".join(custom_xml_parts[:3]), "generator")
    # --- vizual: margini în afara preseturilor academice uzuale ---
    try:
        _allowed_margins = [(30, 15, 20, 20), (30, 10, 20, 20), (25, 15, 20, 20)]
        _bad_margins = []
        for _sec in doc.sections:
            _vals = tuple(round(float(getattr(_sec, a).mm)) if getattr(_sec, a) is not None else -1
                          for a in ("left_margin", "right_margin", "top_margin", "bottom_margin"))
            if _vals[0] > 0 and all(max(abs(a - b) for a, b in zip(_vals, preset, strict=True)) > 2
                                    for preset in _allowed_margins):
                _bad_margins.append(_vals)
        if _bad_margins:
            add("nonstandard_margins",
                "Margini nestandard (în afara preseturilor academice uzuale)", 4,
                f"secțiune: L/R/T/B={_bad_margins[0]} mm", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: definiții de numerotare umflate ---
    try:
        num_defs = 0
        for part in (pkg_parts or []):
            if str(getattr(part, "partname", "")).lower().endswith("numbering.xml"):
                root, _parsed = _part_tree(part)
                if root is not None:
                    num_defs = sum(1 for el in root.iter()
                                   if isinstance(el.tag, str)
                                   and el.tag.split("}")[-1] == "abstractNum")
                break
        if num_defs >= 10:
            add("numbering_bloat", f"Definiții de numerotare neutilizate din șablon ({num_defs})",
                4, f"abstractNum={num_defs}", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: tabele toate în același stil colorat „Accent” ---
    table_style_counts = collections.Counter()
    try:
        for t in doc.tables:
            try:
                nm = t.style.name if t.style is not None else ""
            except Exception:
                nm = ""
            table_style_counts[nm or "(fără stil)"] += 1
    except Exception:
        log.debug("ignorat", exc_info=True)
    total_tables = sum(table_style_counts.values())
    accent_tables = sum(n for nm, n in table_style_counts.items()
                        if nm and nm.lower() not in ("table grid", "normal table")
                        and ("accent" in nm.lower()
                             or re.search(r"\b(light|medium|dark)\b.*\b(shading|list|grid)\b",
                                          nm.lower())))
    if total_tables >= 2 and accent_tables >= 2 and accent_tables >= 0.8 * total_tables:
        top = ", ".join(f"{nm} ×{n}" for nm, n in table_style_counts.most_common(3))
        add("accent_table_styles",
            "Toate tabelele în același stil colorat „Accent” (șablon de generator)", 18,
            f"{accent_tables}/{total_tables} tabele: {top}", "visual")
    # --- vizual: tabele fără legendă deasupra („Tabelul 1 – …” / „Таблица 1 – …”) ---
    caption_before = 0
    try:
        _children = list(doc.element.body)
        for _i, _ch in enumerate(_children):
            if _ch.tag != qn("w:tbl"):
                continue
            _prev_text = ""
            for _j in range(_i - 1, max(-1, _i - 4), -1):
                _sib = _children[_j]
                if _sib.tag == qn("w:p"):
                    _candidate = "".join((t.text or "") for t in _sib.iter(qn("w:t"))).strip()
                    if _candidate:
                        _prev_text = _candidate
                        break
                else:
                    break
            if re.match(r"\s*(tabel|tablou|table|таблиц\w*)\b", _prev_text, re.IGNORECASE):
                caption_before += 1
        if total_tables >= 4 and caption_before <= 0.25 * total_tables:
            add("missing_table_captions",
                "Tabele fără legenda standard deasupra („Tabelul 1 – …”)", 8,
                f"legende înaintea tabelelor: {caption_before}/{total_tables}", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # culori din DEFINIȚIILE stilurilor de tabel folosite (albastru „din stil”)
    try:
        styles_el = doc.styles.element
        by_name = {}
        for st in styles_el.findall(qn("w:style")):
            nm_el = st.find(qn("w:name"))
            if nm_el is not None and nm_el.get(qn("w:val")):
                by_name[nm_el.get(qn("w:val")).lower()] = st
        style_fills = collections.Counter()
        for nm in table_style_counts:
            st = by_name.get((nm or "").lower())
            if st is None:
                continue
            for el in st.iter():
                if not isinstance(el.tag, str):
                    continue
                local = el.tag.split("}")[-1]
                if local == "shd":
                    fill = (el.get(qn("w:fill")) or "").upper()
                    theme_fill = el.get(qn("w:themeFill")) or ""
                    style_fills[fill or (f"theme:{theme_fill}" if theme_fill else "(fără fill)")] += 1
                elif local == "srgbClr":
                    style_fills[(el.get("val") or "").upper()] += 1
                elif local == "color":
                    cval = (el.get(qn("w:val")) or "").upper()
                    if cval:
                        style_fills[cval] += 1
                elif local in ("top", "bottom", "left", "right", "insideH", "insideV"):
                    bcval = (el.get(qn("w:color")) or "").upper()
                    if bcval:
                        style_fills[bcval] += 1
        blue_style = {c: n for c, n in style_fills.items()
                      if c in _AI_BLUE_FILLS or c.lower().startswith("theme:accent")}
        if blue_style and (accent_tables or sum(blue_style.values()) >= 3):
            add("style_definition_blue_fills",
                "Albastru de accent în definițiile stilurilor de tabel folosite", 10,
                ", ".join(f"{c}×{n}" for c, n in sorted(blue_style.items(), key=lambda kv: -kv[1])[:5]),
                "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: culori/umbrire/highlight directe în document ---
    try:
        shd_counter = collections.Counter()
        hl_counter = collections.Counter()
        color_counter = collections.Counter()
        border_colors = collections.Counter()
        theme_refs = 0
        for root in _story_roots(doc, include_extra=False):
            for el in root.iter():
                if not isinstance(el.tag, str):
                    continue
                local = el.tag.split("}")[-1]
                if local == "shd":
                    shd_counter[(el.get(qn("w:fill")) or "").upper()
                                or f"themeFill={el.get(qn('w:themeFill'))}"] += 1
                    if el.get(qn("w:themeFill")) not in (None, ""):
                        theme_refs += 1
                elif local == "highlight":
                    hl_counter[el.get(qn("w:val"))] += 1
                elif local == "color":
                    val = (el.get(qn("w:val")) or "").upper()
                    if val and val not in ("000000", "AUTO"):
                        color_counter[val] += 1
                    if el.get(qn("w:themeColor")) is not None:
                        theme_refs += 1
                elif local in ("top", "bottom", "left", "right", "insideH", "insideV"):
                    bc = (el.get(qn("w:color")) or "").upper()
                    if bc and bc not in ("000000", "AUTO"):
                        border_colors[bc] += 1
                    if el.get(qn("w:themeColor")) is not None:
                        theme_refs += 1
        shd_total = sum(shd_counter.values())
        hl_total = sum(hl_counter.values())
        blue_direct = {c: n for c, n in color_counter.items() if c in AI_BLUE_COLORS}
        if shd_total or hl_total or blue_direct or theme_refs >= 20 or sum(border_colors.values()) >= 4:
            pts = 6
            if shd_total >= 20 or len(blue_direct) >= 3 or hl_total >= 5:
                pts = 12
            bits = []
            if shd_total:
                bits.append(f"umbrire ×{shd_total} ({', '.join(f'{c}×{n}' for c, n in shd_counter.most_common(3))})")
            if hl_total:
                bits.append(f"highlight ×{hl_total}")
            if blue_direct:
                bits.append("culori albastre AI: " + ", ".join(f"{c}×{n}" for c, n in blue_direct.items()))
            if theme_refs:
                bits.append(f"referințe themeColor/themeFill ×{theme_refs}")
            if border_colors:
                bits.append("borduri colorate ×" + str(sum(border_colors.values())))
            add("direct_color_formatting",
                "Culori/umbrire/highlight aplicate direct, în afara standardului alb-negru",
                pts, "; ".join(bits)[:180], "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: fonturi, formatare directă, temă ---
    font_chars = collections.Counter()
    size_chars = collections.Counter()
    total_runs = direct_runs = 0
    try:
        for root in _story_roots(doc, include_extra=False):
            for r in root.iter(qn("w:r")):
                if _run_has_image(r):
                    continue
                txt = _run_plain_text(r)
                if not txt.strip():
                    continue
                total_runs += 1
                _rpr = r.find(qn("w:rPr"))
                if _rpr is not None:
                    direct_runs += 1
                    _sz = _rpr.find(qn("w:sz"))
                    if _sz is not None and (_sz.get(qn("w:val")) or "").isdigit():
                        size_chars[int(_sz.get(qn("w:val")))] += len(txt)
                fname = _run_font_name(r)
                if fname:
                    font_chars[fname] += len(txt)
        if total_runs >= 100 and direct_runs >= 0.8 * total_runs:
            add("direct_formatting_everywhere",
                "Formatare directă pe aproape fiecare run (tipic pentru scripturi)", 5,
                f"{direct_runs}/{total_runs} run-uri cu rPr propriu", "visual")
        # fonturi mixte (ex. Calibri lipit din Excel în tabele) = eroare umană
        # clasică la normocontrol, NU semn de generator — contrabalansează
        if len([f for f in font_chars if f]) >= 3:
            add_human("mixed_fonts_human",
                      "Fonturi mixte în document (lipituri din Excel/Word, tipic uman)", 4,
                      ", ".join(f"{f} ({n} car.)" for f, n in font_chars.most_common(5)))
        _explicit_chars = sum(size_chars.values())
        _small_chars = sum(n for szv, n in size_chars.items() if szv <= 18)  # ≤9 pt
        if _explicit_chars >= 1000 and _small_chars >= 0.5 * _explicit_chars:
            add("tiny_table_font",
                "Text predominant la 9 pt sau mai mic (tabele „îndesate” de script)", 4,
                f"{_small_chars}/{_explicit_chars} caractere cu dimensiune explicită ≤9 pt", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    main_font = font_chars.most_common(1)[0][0] if font_chars else ""
    try:
        theme_latins = []
        for part in (pkg_parts or []):
            pname = str(getattr(part, "partname", "")).lower()
            if "theme" in pname and pname.endswith(".xml"):
                root, _parsed = _part_tree(part)
                if root is not None:
                    for el in root.iter():
                        if isinstance(el.tag, str) and el.tag.split("}")[-1] == "latin":
                            tf = (el.get("typeface") or "").strip()
                            if tf:
                                theme_latins.append(tf)
                break
        if theme_latins and main_font and theme_latins[0].lower() != main_font.lower():
            add("theme_body_font_mismatch",
                "Tema Office (major) ≠ fontul corpului — document re-tematizat de generator", 4,
                f"temă major={theme_latins[0]}, corp={main_font}", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: titluri (anomalii de ierarhie) + structură academică umană ---
    try:
        heads = []
        for p in doc.paragraphs:
            try:
                if heading_level(p):
                    heads.append(p)
            except Exception:
                continue

        def _norm_heading(txt):
            dec = unicodedata.normalize("NFKD", txt or "")
            stripped = "".join(c for c in dec if not unicodedata.combining(c))
            return re.sub(r"^[\d\.\s]+", "", stripped.lower()).strip(" .:—-–")

        _structural = {
            "cuprins", "continut", "soderzhanie", "содержание", "contents",
            "introducere", "introducție", "introducție".replace("ție", "tie"),
            "введение", "introduction",
            "concluzii", "concluzie", "заключение", "conclusion", "conclusions",
            "bibliografie", "bibliograph", "referinte", "referințe",
            "список использованных источников", "список литературы",
            "references", "bibliography",
            "anexe", "anexa", "приложения", "appendices", "appendix",
            "abstract", "rezumat", "аннотация",
        }
        _structural.discard("bibliograph")
        _found_structural = set()
        for _p in heads:
            _n = _norm_heading(_p.text)
            for _phrase in _structural:
                if _n == _phrase or _n.startswith(_phrase + " "):
                    _found_structural.add(_phrase)
                    break
        if len(_found_structural) >= 2:
            add_human("structural_headings_human",
                      "Elemente structurale academice prezente ca titluri "
                      "(cuprins/introducere/concluzii/bibliografie…)",
                      6 if len(_found_structural) >= 3 else 4,
                      ", ".join(sorted(_found_structural)[:6]))
        _dot_leaders = sum(1 for _p in doc.paragraphs
                            if re.search(r"\.{5,}\s*\d+\s*$", _p.text or ""))
        if _dot_leaders >= 3:
            add_human("manual_toc_dot_leaders",
                      "Cuprins manual cu puncte de trecere (lucru manual în Word)", 5,
                      f"{_dot_leaders} rânduri cu puncte de trecere")
        try:
            _has_toc = bool(_doc_has_toc(doc))
        except Exception:
            _has_toc = False
        _toc_present = _has_toc or _dot_leaders >= 3 or any(
            _norm_heading(_p.text).startswith(("cuprins", "содержание", "contents"))
            for _p in heads)
        if (words_count or 0) >= 6000 and not _toc_present and len(_found_structural) < 2:
            add("missing_academic_structure",
                "Document lung fără structură academică clasică (cuprins/introducere/concluzii/bibliografie)",
                8, f"~{words_count} cuvinte, elemente structurale={len(_found_structural)}, TOC={_toc_present}",
                "visual")
        # aliniamente diferite la același nivel de titlu = neuniformitate umană
        _align_by_level = {}
        for _p in heads:
            if _p.alignment is not None:
                _align_by_level.setdefault(((_p.style.name or "").lower()),
                                           set()).add(str(_p.alignment))
        if any(len(v) >= 2 for v in _align_by_level.values()):
            add_human("heading_alignment_variance",
                      "Aliniamente diferite pentru titluri de același nivel (neuniformitate umană)", 3,
                      "; ".join(f"{k}: {len(v)} variante" for k, v in _align_by_level.items() if len(v) >= 2))
        # capitolele încep pe pagină nouă (H1) — practică umană GOST; flux continuu = script
        _body_children = list(doc.element.body)
        _child_index = {id(ch): i for i, ch in enumerate(_body_children)}
        _h1_paras = [p for p in heads if ((_p.style.name or "").lower() == "heading 1")]
        if len(_h1_paras) >= 5:
            def _preceded_by_pagebreak(_p):
                _pr = _p._p.pPr
                if _pr is not None and _pr.find(qn("w:pageBreakBefore")) is not None:
                    return True
                _idx = _child_index.get(id(_p._p))
                if _idx is not None and _idx > 0:
                    _prev = _body_children[_idx - 1]
                    return _prev.tag == qn("w:p") and any(
                        br.get(qn("w:type")) == "page" for br in _prev.iter(qn("w:br")))
                return False

            _pb_n = sum(1 for _p in _h1_paras if _preceded_by_pagebreak(_p))
            if _pb_n >= 0.8 * len(_h1_paras):
                add_human("chapters_start_new_page",
                          "Capitolele (H1) încep pe pagină nouă, ca la om", 4,
                          f"{_pb_n}/{len(_h1_paras)} titluri H1 cu început de pagină")
            elif _pb_n < 0.3 * len(_h1_paras):
                add("chapters_flow_continuous",
                    "Capitolele curg continuu, fără început de pagină nouă", 6,
                    f"doar {_pb_n}/{len(_h1_paras)} titluri H1 încep pagină nouă", "visual")
        if len(heads) >= 5:
            h1_n = sum(1 for p in heads
                       if (p.style.name or "").lower() == "heading 1")
            letter_n = sum(1 for p in heads
                           if re.match(r"^\s*[A-Za-zĂÂÎȘȚăâîșț]\s*\)\s+", p.text or ""))
            nonum_n = sum(1 for p in heads
                          if (p.text or "").strip() and not HEADING_NUM_RE.match((p.text or "").strip()))
            if letter_n >= 3 or h1_n >= 0.5 * len(heads):
                add("heading_hierarchy_anomalies",
                    "Ierarhie de titluri tipică generării: același nivel pentru tot / a) b) c)",
                    8, f"titluri={len(heads)}, Heading 1={h1_n}, enumerări literale={letter_n}, "
                       f"fără numerotare={nonum_n}", "visual")
        # figuri fără legendă (figure/рисунок/figura)
        try:
            _n_images = len(doc.inline_shapes)
        except Exception:
            _n_images = 0
        if _n_images >= 5:
            _fig_caps = sum(1 for _p in doc.paragraphs
                            if re.match(r"\s*(figura|fig\.|рисунок|figure)\b",
                                         _norm_heading(_p.text), re.IGNORECASE))
            if _fig_caps < 0.25 * _n_images:
                add("missing_figure_captions",
                    "Imagini multe, legende de figură aproape absente", 5,
                    f"{_fig_caps} legende la {_n_images} imagini", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: Title/Subtitle + tabel de identificare la început ---
    try:
        first_text_paras = [p for p in doc.paragraphs if (p.text or "").strip()][:2]
        title_style_n = sum(1 for p in first_text_paras
                            if (p.style.name or "").lower() in ("title", "subtitle", "titlu", "subtitlu"))
        control_table = False
        control_detail = ""
        body_children = list(doc.element.body)
        first_tbl_idx = next((i for i, ch in enumerate(body_children) if ch.tag == qn("w:tbl")), None)
        first_head_idx = None
        for i, ch in enumerate(body_children):
            if ch.tag == qn("w:p"):
                try:
                    # doar titluri reale de secțiune (Title/Subtitle nu contează aici)
                    para = Paragraph(ch, doc)
                    if (para.style.name or "").lower().startswith("heading"):
                        first_head_idx = i
                        break
                except Exception:
                    continue
        if first_tbl_idx is not None and first_tbl_idx <= 15 \
                and (first_head_idx is None or first_tbl_idx < first_head_idx) and doc.tables:
            t0 = doc.tables[0]
            if len(t0.rows) >= 3 and len(t0.columns) == 2:
                head0 = " ".join(c.text for c in t0.rows[0].cells).lower()
                labels = " ".join(r.cells[0].text for r in t0.rows[1:] if r.cells).lower()
                if re.search(r"valoare|value|detalii|informa", head0) \
                        or sum(1 for w in ("elev", "student", "autor", "grupa", "data",
                                           "produs", "tema", "nume")
                               if re.search(rf"\b{w}", labels)) >= 2:
                    control_table = True
                    control_detail = f"primul tabel ({len(t0.rows)}×2): „{t0.rows[0].cells[0].text.strip()} | {t0.rows[0].cells[1].text.strip()}”"
        # pagina de titlu umană: linii de semnătură / „admis” / oraș+an
        _first_paras = []
        _limit = first_head_idx if first_head_idx is not None else len(body_children)
        for _ch in body_children[:_limit]:
            if _ch.tag == qn("w:p"):
                _first_paras.append("".join((t.text or "") for t in _ch.iter(qn("w:t"))))
            elif _ch.tag == qn("w:tbl"):
                _first_paras.append(" ".join((t.text or "") for t in _ch.iter(qn("w:t"))))
        _first_text = "\n".join(_first_paras)
        _first_lower = _first_text.lower()
        _sig_score, _sig_bits = 0, []
        if re.search(r"_{3,}", _first_text):
            _sig_score += 3; _sig_bits.append("linii de semnătură (____)")
        if re.search(r"admis|допустит|допущен", _first_lower):
            _sig_score += 3; _sig_bits.append("mențiunea „admis/dopusțit”")
        if re.search(r"подпис|semnat|signature", _first_lower):
            _sig_score += 2; _sig_bits.append("cuvinte de semnătură")
        if any(re.match(r"^\s*[A-ZĂÂÎȘȚA-Я][\w\- ]{1,30}\s+(19|20)\d{2}\s*г?\.?\s*$", _t.strip())
               for _t in _first_paras if _t.strip()):
            _sig_score += 2; _sig_bits.append("oraș + an pe pagina de titlu")
        _sig_score = min(_sig_score, 8)
        if _sig_score:
            add_human("human_title_page_signatures",
                      "Pagina de titlu cu semnături / admis / oraș+an (șablon uman)", _sig_score,
                      "; ".join(_sig_bits))
        elif (words_count or 0) >= 1500 and (title_style_n or control_table):
            add("missing_title_requisites",
                "Fără pagina de titlu clasică: nicio linie de semnătură, fără „admis”, fără oraș+an",
                5, "în zona de început (înaintea primului titlu de secțiune)", "visual")
        if control_table and title_style_n:
            add("title_and_id_table",
                "Title/Subtitle + tabel de identificare la început (schelet de șablon)", 12,
                control_detail, "visual")
        elif control_table:
            add("id_table_at_start",
                "Tabel de identificare (label/valoare) chiar la început, înaintea titlurilor", 8,
                control_detail, "visual")
        elif title_style_n >= 2:
            add("title_subtitle_styles", "Deschidere cu stilurile Title + Subtitle", 4,
                "primele paragrafe: Title/Subtitle", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: antet-branding ---
    try:
        header_text = ""
        for section in doc.sections:
            for part in (section.header, section.first_page_header):
                try:
                    if part is not None and len(part.paragraphs):
                        txt = " ".join(p.text for p in part.paragraphs).strip()
                        if len(txt) > len(header_text):
                            header_text = txt
                except Exception:
                    continue
        if header_text:
            letters = [c for c in header_text if c.isalpha()]
            upper_ratio = (sum(1 for c in letters if c.isupper()) / len(letters)) if letters else 0
            separators = sum(header_text.count(c) for c in ("•", "|", "—"))
            if (letters and upper_ratio >= 0.7 and len(letters) >= 10) or separators >= 2:
                add("header_branding",
                    "Antet de tip „brand”: nume/grup + separatori, majuscule", 6,
                    f"„{header_text[:80]}”", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- uman: istoric de editare plauzibil, comentarii, PAGE, legende GOST ---
    try:
        _plaus, _plaus_bits = 0, []
        try:
            _cp2 = doc.core_properties
            _tt_raw = str(app.get("TotalTime", "")).strip()
            _tt = int(float(_tt_raw)) if _tt_raw else 0
        except Exception:
            _cp2, _tt = None, 0
        if _tt >= 10:
            _plaus += 3; _plaus_bits.append(f"TotalTime={_tt} min")
        if _cp2 is not None:
            try:
                if int(getattr(_cp2, "revision", 0) or 0) >= 3:
                    _plaus += 2; _plaus_bits.append(f"revision={_cp2.revision}")
            except Exception:
                log.debug("ignorat", exc_info=True)
            try:
                if _cp2.created is not None and _cp2.modified is not None \
                        and _cp2.modified > _cp2.created \
                        and (_cp2.modified - _cp2.created).days <= 365:
                    _plaus += 2; _plaus_bits.append("created→modified în același an")
            except Exception:
                log.debug("ignorat", exc_info=True)
            _a2 = (getattr(_cp2, "author", "") or "").strip()
            _l2 = (getattr(_cp2, "last_modified_by", "") or "").strip()
            if _a2 and _l2 and _a2 == _l2:
                _plaus += 2; _plaus_bits.append(f"autor=modificator ({_a2})")
        if _plaus >= 4:
            add_human("plausible_edit_history",
                      "Istoric de editare plauzibil pentru un autor uman", min(_plaus, 8),
                      "; ".join(_plaus_bits))
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        _comment_bits = []
        _n_comments = 0
        for _part in (pkg_parts or []):
            if not str(getattr(_part, "partname", "")).lower().endswith("comments.xml"):
                continue
            _root, _parsed = _part_tree(_part)
            if _root is None:
                continue
            for _el in _root.iter():
                if isinstance(_el.tag, str) and _el.tag.split("}")[-1] == "comment":
                    _n_comments += 1
                    _au = _el.get(qn("w:author")) or ""
                    if _au and _au not in _comment_bits:
                        _comment_bits.append(_au)
        if _n_comments:
            add_human("supervisor_comments",
                      "Comentarii de proces (corecții de conducător/profesor)", 3,
                      f"{_n_comments} comentarii" + (f" de la {', '.join(_comment_bits[:3])}" if _comment_bits else ""))
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        _has_page_field = False
        for _sec in doc.sections:
            for _part in (_sec.footer, _sec.first_page_footer):
                try:
                    if _part is not None and any(
                            "PAGE" in ((it.text or "").upper())
                            for it in _part._element.iter(qn("w:instrText"))):
                        _has_page_field = True
                except Exception:
                    continue
        if _has_page_field:
            add_human("page_number_field",
                      "Numerotare de pagină cu câmp PAGE în subsol", 2,
                      "instrText PAGE prezent în subsol")
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        if total_tables >= 2 and not accent_tables and caption_before >= 0.5 * total_tables:
            add_human("gost_table_captions_bw",
                      "Tabele alb-negru cu legendă deasupra (stil GOST/RM)", 4,
                      f"legende înaintea tabelelor: {caption_before}/{total_tables}, fără stiluri Accent")
    except Exception:
        log.debug("ignorat", exc_info=True)
    if em_dash_per_1000 and float(em_dash_per_1000) >= 10:
        add("em_dash_frequency",
            "Frecvență foarte mare a liniuțelor lungi (—)", 5,
            f"{em_dash_per_1000} la 1000 de cuvinte", "visual")

    gen_points = sum(i["points"] for i in indicators if i["kind"] == "generator")
    vis_points = sum(i["points"] for i in indicators if i["kind"] == "visual")
    overall = gen_points + vis_points
    human_points = sum(i["points"] for i in human_indicators)
    human_applied = min(human_points, 20)
    effective = max(0, overall - human_applied)
    codes = {i["code"] for i in indicators}
    if codes & {"generator_name_in_metadata", "python_docx_default_date"}:
        # dovezile definitive de generator nu se anulează cu elemente „umane”
        verdict_code = "confirmed_programmatic"
        verdict_ro = "GENERAT PROGRAMMATIC — confirmat tehnic (metadate/șablon)"
    elif effective >= 45:
        verdict_code = "likely_programmatic"
        verdict_ro = "Amprentă tipică generării automate — foarte probabilă"
    elif effective >= 25:
        verdict_code = "suspect_programmatic"
        verdict_ro = "Amprentă suspectă de generare automată — posibilă"
    elif effective >= 10:
        verdict_code = "weak_fingerprint"
        verdict_ro = "Câteva elemente atipice — neconcludent"
    else:
        verdict_code = "none"
        verdict_ro = "Nicio amprentă de generator/vizuală detectată"
    indicators.sort(key=lambda i: -i["points"])
    human_indicators.sort(key=lambda i: -i["points"])
    return {
        "verdict_code": verdict_code, "verdict_ro": verdict_ro,
        "generator_points": gen_points, "visual_points": vis_points,
        "overall_points": overall,
        "human_points": human_points, "human_points_applied": human_applied,
        "effective_points": effective,
        "indicators": indicators, "human_indicators": human_indicators,
        "table_styles": dict(table_style_counts.most_common(5)),
        "fonts": dict(font_chars.most_common(5)),
    }


def scan_ai_traces_doc(doc, source_name: str = "") -> dict:
    """Raport detaliat al urmelor AI/tehnice. NU modifică documentul."""
    rep = {
        "file": source_name or "",
        "paragraphs": 0, "words": 0,
        "invisible_unicode": {"total": 0, "by_category": {}, "nbsp": 0},
        "unicode_examples": [],
        "hidden_runs": {"total_runs": 0, "chars": 0, "by_reason": {}, "examples": []},
        "ai_citations": {"total": 0, "by_pattern": {}, "examples": []},
        "hyperlink_tracking": {"links": 0, "ai_params": 0, "hosts": []},
        "trailing_whitespace_paragraphs": 0,
        "metadata": {"core_populated": {}, "app": {}, "flags": [],
                     "style_count": None, "styles_with_effects_kb": None,
                     "session_ids": 0},
        "custom_properties": {"total": 0, "names": [], "ai_matched": []},
        "tracked_changes": {"insertions": 0, "deletions": 0, "comments": 0,
                            "footnotes": 0, "endnotes": 0},
        "style_indicators": {"em_dash": 0, "em_dash_per_1000_words": 0.0,
                             "phrases": {}, "examples": []},
        "generator_fingerprint": {
            "verdict_code": "none",
            "verdict_ro": "Nicio amprentă de generator/vizuală detectată",
            "generator_points": 0, "visual_points": 0, "overall_points": 0,
            "indicators": []},
        "technical_findings": 0,
    }
    roots = _story_roots(doc, include_extra=True)
    seen_para = set()
    keepalive = []  # ține proxy-urile lxml în viață: id() se poate reutiliza altfel
    examples_per_cat = {}
    for root in roots:
        for p_el in root.iter(qn("w:p")):
            keepalive.append(p_el)
            if id(p_el) in seen_para:
                continue
            seen_para.add(id(p_el))
            text = _paragraph_scan_text(p_el)
            rep["paragraphs"] += 1
            if not text.strip():
                continue
            rep["words"] += len(text.split())
            rep["style_indicators"]["em_dash"] += text.count("\u2014")
            if re.search(r"[ \t]{3,}$", text):
                rep["trailing_whitespace_paragraphs"] += 1
            if _RE_ANY_AI_CHAR.search(text):
                for idx, ch in enumerate(text):
                    cat = _ai_char_category(ch)
                    if not cat:
                        continue
                    byc = rep["invisible_unicode"]["by_category"]
                    byc[cat] = byc.get(cat, 0) + 1
                    rep["invisible_unicode"]["total"] += 1
                    if cat == "nbsp":
                        rep["invisible_unicode"]["nbsp"] += 1
                    if examples_per_cat.get(cat, 0) < 2 and len(rep["unicode_examples"]) < 25:
                        examples_per_cat[cat] = examples_per_cat.get(cat, 0) + 1
                        rep["unicode_examples"].append({
                            "category": cat, "codepoint": f"U+{ord(ch):04X}",
                            "context": _visible_context(text, idx)})
            for label, rx in AI_CITATION_RES:
                matches = list(rx.finditer(text))
                if matches:
                    rep["ai_citations"]["by_pattern"][label] = \
                        rep["ai_citations"]["by_pattern"].get(label, 0) + len(matches)
                    rep["ai_citations"]["total"] += len(matches)
                    if len(rep["ai_citations"]["examples"]) < 10:
                        rep["ai_citations"]["examples"].append(
                            {"pattern": label, "context": _visible_context(text, matches[0].start())})
            for label, rx in AI_PHRASE_PATTERNS:
                n = len(rx.findall(text))
                if n:
                    rep["style_indicators"]["phrases"][label] = \
                        rep["style_indicators"]["phrases"].get(label, 0) + n
                    if len(rep["style_indicators"]["examples"]) < 10:
                        m = rx.search(text)
                        rep["style_indicators"]["examples"].append(
                            {"pattern": label, "context": _visible_context(text, m.start())})
    # run-uri ascunse (vanish / alb / font minuscul)
    for root in roots:
        for r in root.iter(qn("w:r")):
            if _run_has_image(r):
                continue
            reason = _hidden_run_reason(r)
            if not reason:
                continue
            text = _run_plain_text(r)
            if not text.strip():
                continue
            byr = rep["hidden_runs"]["by_reason"]
            byr[reason] = byr.get(reason, 0) + 1
            rep["hidden_runs"]["total_runs"] += 1
            rep["hidden_runs"]["chars"] += len(text)
            if len(rep["hidden_runs"]["examples"]) < 10:
                rep["hidden_runs"]["examples"].append({
                    "reason": reason, "text": re.sub(r"\s+", " ", text).strip()[:80]})
    # revizii + comentarii/note
    for root in roots:
        for tag, key in (("w:ins", "insertions"), ("w:del", "deletions")):
            n = len(list(root.iter(qn(tag))))
            if n:
                rep["tracked_changes"][key] += n
    for part in _extra_story_parts(doc):
        pname = str(getattr(part, "partname", "")).lower()
        root, _parsed = _part_tree(part)
        if root is None:
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = el.tag.split("}")[-1]
            if local == "comment":
                rep["tracked_changes"]["comments"] += 1
            elif local in ("footnote", "endnote"):
                if (el.get(qn("w:type")) or "") in ("separator", "continuationSeparator",
                                                    "continuationNotice"):
                    continue
                if "".join((t.text or "") for t in el.iter(qn("w:t"))).strip():
                    rep["tracked_changes"][local + "s"] += 1
    # hyperlink-uri cu parametri de tracking AI
    hosts = set()
    try:
        pkg_parts = list(doc.part.package.iter_parts())
    except Exception:
        pkg_parts = []
    seen_rel = set()
    for part in pkg_parts:
        try:
            rels = list(part.rels.values())
        except Exception:
            continue
        for rel in rels:
            if id(rel) in seen_rel:
                continue
            seen_rel.add(id(rel))
            try:
                if not rel.is_external:
                    continue
                target = rel.target_ref
            except Exception:
                continue
            if not isinstance(target, str):
                continue
            _new, removed = _strip_ai_tracking_from_url(target)
            if removed:
                rep["hyperlink_tracking"]["links"] += 1
                rep["hyperlink_tracking"]["ai_params"] += removed
                host = urlsplit(target).hostname
                if host:
                    hosts.add(host)
    rep["hyperlink_tracking"]["hosts"] = sorted(hosts)
    # metadate + amprente de generator
    meta = rep["metadata"]
    try:
        cp = doc.core_properties
        for attr in ("author", "last_modified_by", "title", "subject", "keywords",
                     "category", "comments", "identifier", "version", "language"):
            val = getattr(cp, attr, None)
            if val:
                meta["core_populated"][attr] = str(val)
        for attr in ("created", "modified"):
            val = getattr(cp, attr, None)
            if val is not None:
                meta["core_populated"][attr] = val.isoformat()
        if getattr(cp, "revision", None):
            meta["core_populated"]["revision"] = str(cp.revision)
        blob = " ".join(meta["core_populated"].values()).lower()
        if "python-docx" in blob:
            meta["flags"].append("„python-docx” în metadate")
        created = meta["core_populated"].get("created", "")
        if str(created)[:4].isdigit() and int(str(created)[:4]) < 2020:
            meta["flags"].append(f"data creării din șablon vechi ({str(created)[:4]})")
    except Exception:
        log.debug("ignorat", exc_info=True)
    for part in pkg_parts:
        pname = str(getattr(part, "partname", "")).lower()
        try:
            blob = part.blob or b""
        except Exception:
            blob = b""
        if blob:
            meta["session_ids"] += len(re.findall(rb"rsid|paraId|textId", blob))
        if pname.endswith("styleswitheffects.xml"):
            meta["styles_with_effects_kb"] = len(blob) // 1024
        if pname.endswith("docprops/app.xml") and blob:
            root, _parsed = _part_tree(part)
            if root is not None:
                for node in root.iter():
                    if isinstance(node.tag, str):
                        local = node.tag.split("}")[-1]
                        if local in ("Application", "Company", "Manager", "Template",
                                     "TotalTime", "AppVersion") and (node.text or "").strip():
                            meta["app"][local] = node.text.strip()
    if meta["app"].get("Application") and meta["app"]["Application"] != "Microsoft Office Word":
        meta["flags"].append(f"Application = „{meta['app']['Application']}”")
    try:
        meta["style_count"] = len(doc.styles.element.findall(qn("w:style")))
    except Exception:
        log.debug("ignorat", exc_info=True)
    names = [name for name, _el, _p, _r, _parsed in _custom_properties(doc)]
    rep["custom_properties"] = {
        "total": len(names), "names": names[:30],
        "ai_matched": [n for n in names if AI_CUSTOM_PROP_RE.search(n or "")][:30]}
    if rep["custom_properties"]["ai_matched"]:
        meta["flags"].append("proprietăți custom care numesc un instrument AI/generator")
    if rep["words"]:
        rep["style_indicators"]["em_dash_per_1000_words"] = round(
            1000.0 * rep["style_indicators"]["em_dash"] / rep["words"], 1)
    # Amprenta vizuală/structurală + de generator (independentă de invizibile:
    # un document poate avea 0 invizibile și totuși fi generat programmatic)
    try:
        rep["generator_fingerprint"] = _generator_fingerprint(
            doc, pkg_parts, meta, rep["style_indicators"]["em_dash_per_1000_words"],
            words_count=rep["words"])
    except Exception:
        log.debug("ignorat", exc_info=True)
    rep["technical_findings"] = (
        rep["invisible_unicode"]["total"] + rep["hidden_runs"]["total_runs"]
        + rep["ai_citations"]["total"] + rep["hyperlink_tracking"]["ai_params"]
        + len(rep["custom_properties"]["ai_matched"]))
    return rep


def scan_ai_traces(src_path: str) -> dict:
    """Deschide documentul și îl scanează. Ridică ValueError cu mesaj clar."""
    if not os.path.isfile(src_path):
        raise ValueError(f"Fișierul nu există: {src_path}")
    if os.path.splitext(src_path)[1].lower() != ".docx":
        raise ValueError("Doar fișierele .docx sunt suportate.")
    try:
        doc = Document(src_path)
    except Exception as e:
        raise ValueError(
            f"Nu pot deschide documentul (posibil protejat cu parolă sau corupt): {e}") from e
    return scan_ai_traces_doc(doc, os.path.basename(src_path))


_AI_CAT_LABELS_RO = {
    "nbsp": "NBSP (U+00A0)", "unicode_spaces": "spații Unicode exotice",
    "line_paragraph_sep": "separatori de linie/paragraf invizibili",
    "zwsp": "zero-width space (U+200B)", "zwj_zwnj": "zero-width joiner/non-joiner",
    "word_joiner_bom": "word joiner / BOM / 180E", "soft_hyphen": "soft hyphen (U+00AD)",
    "bidi_marks": "mărci bidi LRM/RLM", "bidi_controls": "controale bidi (embeddings/overrides)",
    "bidi_deprecated": "controale bidi depreciate", "invisible_operators": "operatori matematici invizibili",
    "tag_chars": "caractere-tag invizibile (smuggling)", "variation_selectors": "variation selectors",
    "control_chars": "caractere de control", "math_alphanumeric": "litere/cifre matematice (fake bold)",
    "fullwidth": "caractere fullwidth",
}
_HIDDEN_REASON_LABELS_RO = {
    "vanish": "text ascuns (w:vanish/specVanish/webHidden)",
    "white_text": "text alb pe fond deschis (invizibil pe pagină)",
    "tiny_font": "font minuscul ≤2 pt",
}


def format_ai_scan_report(rep: dict) -> str:
    """Text românesc, lizibil în fereastra de dialog și salvabil ca .txt."""
    fp = rep.get("generator_fingerprint") or {}
    lines = [f"RAPORT SCANARE AI — {rep.get('file') or 'document.docx'}",
             "Documentul NU a fost modificat de scanare.",
             "",
             f"VERDICT: {fp.get('verdict_ro', 'Nicio amprentă de generator/vizuală detectată')}",
             f"  Scor amprentă generator (metadate/șablon): {fp.get('generator_points', 0)} pct; "
             f"vizual/structură: {fp.get('visual_points', 0)} pct "
             f"(total {fp.get('overall_points', 0)} pct — euristică transparentă, detalii mai jos)"]
    if fp.get("human_indicators"):
        lines.append(f"  Dovezi contrare (document uman/editare Word): {fp.get('human_points', 0)} pct "
                     f"(aplicate la verdict: −{fp.get('human_points_applied', 0)}, "
                     f"scor efectiv {fp.get('effective_points', fp.get('overall_points', 0))} pct)")
    if not rep.get("technical_findings") and fp.get("overall_points"):
        lines.append("  ⚠ Atenție: 0 urme invizibile NU înseamnă „document uman” — "
                     "verdictul de mai sus se bazează pe metadate și pe structura vizuală.")
    lines += ["",
              "=== REZUMAT TEHNIC (invizibile/ascunse) ===",
              f"Urme tehnice invizibile/ascunse/citări detectate (total): {rep.get('technical_findings', 0)}",
             f"  caractere invizibile Unicode: {rep['invisible_unicode']['total']}",
             f"  run-uri ascunse (XML): {rep['hidden_runs']['total_runs']} "
             f"({rep['hidden_runs']['chars']} caractere)",
             f"  fragmente de citare AI: {rep['ai_citations']['total']}",
             f"  parametri de tracking AI în linkuri: {rep['hyperlink_tracking']['ai_params']}",
             f"  proprietăți custom AI/generator: {len(rep['custom_properties']['ai_matched'])}",
             f"  ID-uri de sesiune Word (rsid/paraId/textId în XML): {rep['metadata']['session_ids']}",
             "    (acestea apar și în documente Word legitime; curățarea le elimină)",
             "",
             "=== CARACTERE INVIZIBILE (Unicode) ==="]
    byc = rep["invisible_unicode"]["by_category"]
    if byc:
        for cat, n in sorted(byc.items(), key=lambda kv: -kv[1]):
            lines.append(f"  {_AI_CAT_LABELS_RO.get(cat, cat)}: {n}")
        for ex in rep["unicode_examples"]:
            lines.append(f"    ex. <{ex['codepoint']}> …{ex['context']}…")
    else:
        lines.append("  Niciun caracter invizibil detectat.")
    lines += ["", "=== TEXT ASCUND ÎN XML (INVIZIBIL ÎN WORD) ==="]
    byr = rep["hidden_runs"]["by_reason"]
    if byr:
        for reason, n in sorted(byr.items(), key=lambda kv: -kv[1]):
            lines.append(f"  {_HIDDEN_REASON_LABELS_RO.get(reason, reason)}: {n} run-uri")
        for ex in rep["hidden_runs"]["examples"]:
            lines.append(f"    ex. [{ex['reason']}] „{ex['text']}”")
    else:
        lines.append("  Niciun run ascuns detectat.")
    lines += ["", "=== CITĂRI ȘI LINKURI AI ==="]
    if rep["ai_citations"]["total"]:
        for label, n in sorted(rep["ai_citations"]["by_pattern"].items(), key=lambda kv: -kv[1]):
            lines.append(f"  {label}: {n}")
        for ex in rep["ai_citations"]["examples"]:
            lines.append(f"    ex. …{ex['context']}…")
    else:
        lines.append("  Niciun fragment de citare AI detectat.")
    hl = rep["hyperlink_tracking"]
    lines.append(f"  linkuri cu parametri AI (ex. utm_source=chatgpt.com): {hl['links']} "
                 f"({hl['ai_params']} parametri"
                 + (f", gazde: {', '.join(hl['hosts'])}" if hl["hosts"] else "") + ")")
    lines += ["", "=== METADATE ȘI AMPRENTE DE GENERATOR ==="]
    for flag in rep["metadata"]["flags"]:
        lines.append(f"  ⚠ {flag}")
    if rep["metadata"]["core_populated"]:
        lines.append("  core properties completate: "
                     + ", ".join(f"{k}={v}" for k, v in rep["metadata"]["core_populated"].items()))
    if rep["metadata"]["app"]:
        lines.append("  docProps/app.xml: "
                     + ", ".join(f"{k}={v}" for k, v in rep["metadata"]["app"].items()))
    lines.append(f"  stiluri definite: {rep['metadata']['style_count']}, "
                 f"stylesWithEffects: {rep['metadata']['styles_with_effects_kb']} KB")
    cp = rep["custom_properties"]
    lines.append(f"  proprietăți custom: {cp['total']}"
                 + (f" ({', '.join(cp['names'])})" if cp["names"] else ""))
    if cp["ai_matched"]:
        lines.append(f"  ⚠ numesc un instrument AI/generator: {', '.join(cp['ai_matched'])}")
    if not rep["metadata"]["flags"] and not rep["metadata"]["core_populated"] \
            and not rep["metadata"]["app"] and not cp["ai_matched"]:
        lines.append("  Nicio amprentă de generator detectată în metadate.")
    lines += ["", "=== AMPRENTĂ VIZUALĂ/STRUCTURALĂ ȘI DE GENERATOR ==="]
    if fp.get("indicators"):
        for ind in fp["indicators"]:
            kind_ro = "generator" if ind.get("kind") == "generator" else "vizual"
            lines.append(f"  [{ind.get('points', 0)} pct · {kind_ro}] {ind.get('label', '')} — {ind.get('detail', '')}")
        lines.append("  Notă: culorile albastre pot veni din definițiile stilurilor "
                     "(ex. „Light Shading Accent 1”), nu doar din document — le analizăm și pe acelea.")
    else:
        lines.append("  Nicio amprentă vizuală/structurală de generator detectată.")
    if fp.get("human_indicators"):
        lines.append("  Dovezi contrare — semne de lucru uman în Word (comparate cu "
                     "diplome/cursuri reale: titlu cu semnături, conținut cu puncte de trecere, "
                     "structură clasică, istoric plauzibil):")
        for hind in fp["human_indicators"]:
            lines.append(f"    [−{hind.get('points', 0)} pct] {hind.get('label', '')} — {hind.get('detail', '')}")
    else:
        lines.append("  Nicio dovadă de editare umană detectată "
                     "(fără semnături pe titlu, fără conținut manual, fără istoric plauzibil).")
    tc = rep["tracked_changes"]
    lines += ["", "=== REVIZII, COMENTARII, NOTE ===",
              f"  modificări urmărite (track changes): inserări={tc['insertions']}, "
              f"ștergeri={tc['deletions']} (curățarea profundă le ACCEPTĂ)",
              f"  comentarii: {tc['comments']} (raportate, NU se șterg automat), "
              f"note de subsol: {tc['footnotes']}, note de sfârșit: {tc['endnotes']}"]
    if rep["trailing_whitespace_paragraphs"]:
        lines += ["", "=== SPAȚII FINALE SUSPECTE ===",
                  f"  {rep['trailing_whitespace_paragraphs']} paragrafe se termină cu ≥3 spații/taburi "
                  "(posibilă codificare SNOW; curățarea le taie)."]
    si = rep["style_indicators"]
    lines += ["", "=== INDICATORI STILISTICI (nu dovedesc autoratul AI) ===",
              f"  cuvinte: ~{rep['words']}, liniuțe lungi (—): {si['em_dash']} "
              f"({si['em_dash_per_1000_words']} la 1000 de cuvinte)"]
    if si["phrases"]:
        for label, n in sorted(si["phrases"].items(), key=lambda kv: -kv[1]):
            lines.append(f"  formulă „{label}”: {n}")
        for ex in si["examples"]:
            lines.append(f"    ex. …{ex['context']}…")
    else:
        lines.append("  Nicio formulă tipică AI detectată.")
    lines += ["",
              "Notă: indicatorii stilistici apar și în texte umane și nu constituie",
              "o dovadă de autorat AI. Curățarea elimină urmele tehnice de mai sus;",
              "nu garantează niciun scor la detectoare AI și nu înlocuiește",
              "obligația de a declara folosirea instrumentelor AI, unde e cerută."]
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Paragrafe / tabele: colectare
# ---------------------------------------------------------------------------


def iter_all_paragraphs(doc):
    yield from doc.paragraphs
    for table in doc.tables:
        yield from iter_table_paragraphs(table)


def iter_table_paragraphs(table, _seen=None):
    if _seen is None:
        _seen = set()
    collected = []
    for row in table.rows:
        for cell in row.cells:
            if cell._tc in _seen:
                continue
            _seen.add(cell._tc)
            collected.extend(cell.paragraphs)
            for nested in cell.tables:
                collected.extend(iter_table_paragraphs(nested, _seen))
    return collected


def iter_all_tables(doc):
    def walk(tables):
        for t in tables:
            yield t
            for row in t.rows:
                for cell in row.cells:
                    yield from walk(cell.tables)
    yield from walk(doc.tables)


# ---------------------------------------------------------------------------
# Pasul 1 — Curățare AI Slop & XML
# ---------------------------------------------------------------------------


def clean_ai_slop(doc, deep_ai: bool = True, stats=None) -> int:
    changed = 0
    body = doc.element.body
    deep_stats = {}

    # Curățare profundă AI — ÎNAINTE de strip_tag shd/highlight: detectarea
    # textului alb legitim (antete colorate) are nevoie de umbrirea originală.
    # 1) run-uri invizibile șterse (vanish/alb pe fond deschis/font ≤2pt);
    # 2) reviziile acceptate (inserările rămân ca text normal, ștergerile dispar).
    if deep_ai:
        hidden = _clean_hidden_text(doc)
        deep_stats["hidden_runs"] = hidden
        changed += hidden.get("runs", 0)
        tracked = _accept_tracked_changes(doc)
        deep_stats["tracked_accepted"] = tracked
        changed += sum(tracked.values())

    # Background de document (impozitat de AI: pagini colorate)
    bg = doc.element.find(qn("w:background"))
    if bg is not None:
        doc.element.remove(bg)
        changed += 1

    # Curățare globală: umbrire / evidențiere / borduri-decor paragraf
    for tag in ("w:shd", "w:highlight", "w:pBdr"):
        changed += _strip_tag_everywhere(body, tag)

    # Antete / subsoluri — curățare text (imaginile din antete sunt protejate)
    for section in doc.sections:
        for part in (section.header, section.footer):
            try:
                if part is None:
                    continue
                for p in part.paragraphs:
                    changed += _clean_paragraph_runs(p, force_black=True, deep=deep_ai)
            except Exception:
                log.warning("Antet/subsol necurățat", exc_info=True)

    # Corp + tabele
    for p in iter_all_paragraphs(doc):
        changed += _clean_paragraph_runs(p, force_black=True, deep=deep_ai)

    # Note de subsol/sfârșit/comentarii: același tratament de text + ascunse
    if deep_ai:
        extra = _clean_extra_story_parts(doc, deep=True)
        deep_stats["extra"] = extra
        changed += extra.get("extra_text_nodes", 0) + extra.get("extra_hidden_runs", 0)
        links = _clean_ai_hyperlinks(doc)
        deep_stats["hyperlinks"] = links
        changed += links.get("links_modified", 0)
        custom_removed = _clean_ai_custom_properties(doc)
        deep_stats["custom_properties_removed"] = custom_removed
        changed += custom_removed
        deep_stats["app_fields_cleared"] = _clear_app_company_manager(doc)

    # Watermark-uri plutitoare (detectate automat) + tabele alb-negru
    # (stil colorat -> Table Grid, umbrire eliminată), în orice document
    changed += _strip_watermarks(doc)
    for _t in iter_all_tables(doc):
        _normalize_table_bw(doc, _t)
    # Amprente de generator: paragrafe goale, alt-text imagini, metadate+rsid,
    # tema/fontTable (fără fonturi temă nefolosite), customXml eliminat
    changed += _remove_empty_paragraphs(doc)
    _set_image_alt_texts(doc)
    _clean_metadata(doc)
    # Curățare profundă styles.xml: definițiile nefolosite (sute de w:shd +
    # themeColor din șablon) dispar/normalizate ÎNAINTE de fontTable, altfel
    # fonturile lor ar fi păstrate ca „folosite” de _clean_theme_and_fonts.
    _normalize_all_styles(doc)
    _prune_unused_styles(doc)
    _prune_unused_numbering(doc)
    _clean_styles_with_effects(doc)
    _clean_theme_and_fonts(doc, clean_font_table=True)
    if stats is not None:
        stats["deep"] = deep_stats
    return changed


def _clean_paragraph_runs(para: Paragraph, force_black=True, deep: bool = True) -> int:
    changed = 0
    pPr = para._p.pPr
    if pPr is not None:
        p_rPr = pPr.find(qn("w:rPr"))
        _strip_junk(pPr)
        _strip_junk(p_rPr)
        if p_rPr is not None:
            c = p_rPr.find(qn("w:color"))
            if c is not None:
                _force_black(c)

    try:
        _is_code_para = _para_is_code(para)
    except Exception:
        _is_code_para = False
    for r in list(para._p.iter(qn("w:r"))):
        # PROTECȚIE IMAGINI — nu atingem runs cu drawing/pict
        if _run_has_image(r):
            continue

        # 1) text
        for t in r.findall(qn("w:t")):
            old = t.text or ""
            new = clean_text(old, deep=deep)
            if _is_code_para:
                # clean_text colapsează spațiile duble — restaurează indentarea codului
                _lead = len(old) - len(old.lstrip(" "))
                if _lead > 1:
                    new = " " * _lead + new.lstrip(" ")
            if new != old:
                t.text = new
                changed += 1
                if new.startswith(" ") or new.endswith(" "):
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

        # 2) rPr junk + culoare neagră
        rPr = r.find(qn("w:rPr"))
        before = list(rPr) if rPr is not None else []
        _strip_junk(rPr)
        if rPr is not None and len(rPr) != len(before):
            changed += 1
        if rPr is not None:
            c = rPr.find(qn("w:color"))
            if c is not None:
                _force_black(c)

        # 3) run gol -> eliminat (doar dacă nu are conținut real)
        has_content = any(ch.tag not in RUN_KEEP_TAGS and ch.tag != qn("w:t")
                          for ch in r)
        has_text = any((t.text or "") != "" for t in r.findall(qn("w:t")))
        if not has_content and not has_text:
            r.getparent().remove(r)
            changed += 1

    # Indentare manuală de început (spații/taburi în locul primei linii 1,25cm)
    if deep:
        changed += _strip_leading_manual_indent(para)

    # Cozi de spații/taburi la final de paragraf (codificare SNOW: spațiu/tab
    # ca biți) — tăiem doar FINALUL: elemente w:tab + spații din w:t de la
    # coadă înapoi până la primul conținut real; indentarea de început
    # (cod!) rămâne neatinsă.
    if deep:
        for el in reversed(list(para._p.iter())):
            if not isinstance(el.tag, str):
                continue
            anc, in_rpr = el.getparent(), False
            while anc is not None and anc.tag != qn("w:p"):
                if anc.tag == qn("w:rPr"):
                    in_rpr = True
                    break
                anc = anc.getparent()
            if in_rpr:
                continue
            if el.tag == qn("w:tab"):
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
                    changed += 1
                continue
            if el.tag == qn("w:t"):
                if not el.text:
                    continue
                trimmed = el.text.rstrip(" \t")
                if trimmed != el.text:
                    el.text = trimmed
                    changed += 1
                if trimmed.strip():
                    break
                parent = el.getparent()  # fragment doar spații la coadă -> eliminate
                if parent is not None:
                    parent.remove(el)
                continue
            if el.tag in (qn("w:r"), qn("w:p"), qn("w:hyperlink"), qn("w:ins"),
                          qn("w:smartTag"), qn("w:sdt"), qn("w:sdtContent")):
                continue
            break
    return changed


# ---------------------------------------------------------------------------
# Pasul 2 — Standard academic Republica Moldova
# ---------------------------------------------------------------------------


HEADING_DEPTH_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)[\.\)]?\s+\S")


def _heading_depth_from_numbering(p: Paragraph) -> int:
    """Adâncimea dedusă din numerotarea existentă din textul titlului:
    '3. Testele' -> 1, '3.1. Un test unitar' -> 2, '3.1.1. Detaliu' -> 3.
    Documentele generate cu AI stilizează adesea TOATE titlurile ca
    Heading 1, deși numerotarea arată ierarhia reală — fără deducere,
    subtitlurile ajung centrate/MAJUSCULE ca H1 și CUPRINS-ul e plat."""
    try:
        text = "".join((t.text or "") for t in p._p.iter(qn("w:t")))
    except Exception:
        return 0
    m = HEADING_DEPTH_RE.match(text.strip())
    if not m:
        return 0
    depth = m.group(1).count(".") + 1
    return depth if 2 <= depth <= 9 else 0


def _set_outline_level(p: Paragraph, lvl: int):
    """w:outlineLvl = lvl-1 pe paragraf — Word îl folosește pentru
    indentarea CUPRINS-ului (TOC) și panoul de navigare. Fără el,
    subtitlurile deduse din numerotare ('3.1.') rămân la nivelul 1
    din stilul Heading 1 și apar ne-indentate în cuprins."""
    if lvl < 1:
        return
    pPr = p._p.get_or_add_pPr()
    ol = pPr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = OxmlElement("w:outlineLvl")
        rpr = pPr.find(qn("w:rPr"))
        if rpr is not None:
            rpr.addprevious(ol)
        else:
            pPr.append(ol)
    ol.set(qn("w:val"), str(lvl - 1))


def heading_level(p: Paragraph) -> int:
    try:
        name = (p.style.name or "") if p.style is not None else ""
    except Exception:
        name = ""
    if name in ("Title", "Titlu"):
        return 1
    m = re.match(r"(?i)^(heading|titlu|capitol)\s*[»\"']?\s*(\d)", name)
    style_level = 0
    if m:
        num = int(m.group(2))
        if 1 <= num <= 9:
            style_level = num
    # numerotarea din text ('3.1.') bate stilul: majoritatea documentelor
    # AI au toate titlurile Heading 1, dar numerotarea e corectă ierarhic
    depth = _heading_depth_from_numbering(p)
    if depth > style_level:
        return depth
    if style_level:
        return style_level
    pPr = p._p.pPr
    if pPr is not None:
        ol = pPr.find(qn("w:outlineLvl"))
        if ol is not None:
            try:
                v = int(ol.get(qn("w:val"), "9"))
                if 0 <= v <= 8:
                    return v + 1
            except ValueError:
                pass
    return 0


def _is_list_paragraph(p: Paragraph) -> bool:
    pPr = p._p.pPr
    if pPr is not None and pPr.find(qn("w:numPr")) is not None:
        return True
    try:
        return bool(p.style is not None and LIST_STYLE_RE.search(p.style.name or ""))
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Utilitare standard RM: text, titluri, TOC, paginare, legendе, cod, limbă
# ---------------------------------------------------------------------------


def _para_full_text(p) -> str:
    return "".join((t.text or "") for t in p._p.iter(qn("w:t")))


def _set_para_text(p, new_text: str):
    ts = list(p._p.iter(qn("w:t")))
    if not ts:
        return
    ts[0].text = new_text
    if new_text.startswith(" ") or new_text.endswith(" "):
        ts[0].set(XML_SPACE, "preserve")
    for t in ts[1:]:
        t.text = ""


def _para_has_image(p) -> bool:
    return any(_run_has_image(r) for r in p._p.iter(qn("w:r")))


def _is_title_page_text(text: str) -> bool:
    low = text.strip().lower()
    return any(low.startswith(w) for w in TITLE_PAGE_WORDS)


# Marcaj literă după numerotarea arabă („10. C) DATE…”, „4.1. a) Scenariu”):
# standardul cere numerotare exclusiv arabă — litera se elimină, numărul rămâne.
_LETTER_ENUM_RE = re.compile(r"^(\d+(?:\.\d+)*)\.\s*[A-Za-zĂÂÎȘȚăâîșț]{1,2}\)\s+")


def _clean_heading_text(text: str) -> str:
    """Fără 'Capitol/Subcapitol/Paragraf/Secțiune', fără punct la final."""
    t = HEADING_JUNK_RE.sub("", text.strip())
    t = _LETTER_ENUM_RE.sub(r"\1. ", t)
    # și marcajul pur literă de la început („c) Date greșite…” — numerotarea
    # arabă automată îl va primi la pasul 2; fără aceasta recrea „10. c) …”)
    t = re.sub(r"^[A-Za-zĂÂÎȘȚăâîșț]{1,2}\)\s+", "", t)
    t = re.sub(r"\s{2,}", " ", t)
    return t.rstrip(" .,:;-–—")


def _norm_heading_key(text: str) -> str:
    """Cheie normalizată pentru compararea titlurilor structurale:
    fără diacritice, minuscule, fără numerotarea inițială și punctuație."""
    dec = unicodedata.normalize("NFKD", text or "")
    folded = "".join(c for c in dec if not unicodedata.combining(c))
    folded = re.sub(r"^\s*\d+(?:\.\d+)*\.?\s+", "", folded.lower())
    return re.sub(r"\s+", " ", folded).strip(" .:—-–")


_STRUCTURAL_FIRST_WORDS = {
    "cuprins", "continut", "contents", "содержание",
    "introducere", "introducție", "introduction", "введение",
    "concluzii", "concluzie", "conclusion", "conclusions", "заключение",
    "bibliografie", "bibliography", "referinte", "references",
    "список", "rezumat", "abstract", "аннотация",
    "anexe", "anexa", "appendices", "appendix", "приложения", "приложение",
}


def _is_structural_heading_text(text: str) -> bool:
    key = _norm_heading_key(text)
    if not key:
        return False
    first = re.split(r"[\s:.\-–—]+", key)[0]
    return first in _STRUCTURAL_FIRST_WORDS


def _is_bibliography_heading(text: str) -> bool:
    key = _norm_heading_key(text)
    return key.startswith(("bibliografie", "bibliography", "referinte",
                            "lista izvoarelor", "lista literaturii",
                            "список использованных источников", "список литературы"))


def _promote_structural_headings(doc) -> int:
    """Promovează la Heading 1 paragrafele-standalone cu nume structurale
    clasice (Introducere/Concluzii/Bibliografie/Anexe… RO/RU/EN), când au
    semne de titlu (bold majoritar, centrare, ≥14pt sau TOATE CAPS).
    CUPRINS-ul manual nu se promovează: rămâne titlu de secțiune simplu,
    iar insert_toc plasează câmpul TOC după el (ca să nu apară în TOC)."""
    changed = 0
    try:
        want = doc.styles["Heading 1"]
    except Exception:
        try:
            from docx.enum.style import WD_STYLE_TYPE
            want = doc.styles.add_style("Heading 1", WD_STYLE_TYPE.PARAGRAPH)
            want.base_style = doc.styles["Normal"]
        except Exception:
            return 0
    for p in list(doc.paragraphs):
        try:
            if heading_level(p):
                continue
        except Exception:
            continue
        text = _para_full_text(p).strip()
        if not text or len(text) > 70 or not _is_structural_heading_text(text):
            continue
        key = _norm_heading_key(text)
        if key.split()[0] in ("cuprins", "continut", "contents", "содержание"):
            continue
        total_chars = bold_chars = 0
        max_sz = 0
        for r in p._p.iter(qn("w:r")):
            if _run_has_image(r):
                continue
            t = _run_plain_text(r)
            if not t.strip():
                continue
            total_chars += len(t)
            rPr = r.find(qn("w:rPr"))
            if rPr is not None:
                if _xml_on(rPr.find(qn("w:b"))):
                    bold_chars += len(t)
                sz_el = rPr.find(qn("w:sz"))
                if sz_el is not None:
                    try:
                        max_sz = max(max_sz, int(sz_el.get(qn("w:val")) or 0))
                    except Exception:
                        log.debug("ignorat", exc_info=True)
        letters = [c for c in text if c.isalpha()]
        upper_ratio = (sum(1 for c in letters if c.isupper()) / len(letters)) if letters else 0
        evidence = ((total_chars and bold_chars >= 0.5 * total_chars)
                    or p.alignment == WD_ALIGN_PARAGRAPH.CENTER
                    or max_sz >= 28 or upper_ratio >= 0.8)
        if not evidence:
            continue
        try:
            if p.style is None or p.style.name != want.name:
                p.style = want
                changed += 1
        except Exception:
            log.debug("ignorat", exc_info=True)
    return changed


def _remove_manual_toc(doc) -> int:
    """Șterge rândurile de cuprins manual (cu puncte de trecere) de sub un
    titlu CUPRINS/CONTENTS/СОДЕРЖАНИЕ — insert_toc le înlocuiește cu câmp TOC
    real, care nu mai îmbătrânește când se schimbă paginile."""
    changed = 0
    paras = list(doc.paragraphs)
    for i, p in enumerate(paras):
        key = _norm_heading_key(_para_full_text(p))
        if key not in ("cuprins", "continut", "contents", "содержание"):
            continue
        to_remove = []
        for q in paras[i + 1:]:
            t = _para_full_text(q).strip()
            if not t:
                continue
            if re.search(r"\.{5,}\s*\d+\s*$", t):
                to_remove.append(q)
            else:
                break
        if len(to_remove) >= 2:
            for q in to_remove:
                parent = q._p.getparent()
                if parent is not None:
                    parent.remove(q._p)
                    changed += 1
        break
    return changed


def _strip_leading_manual_indent(para) -> int:
    """Elimină indentarea manuală de început (spații/taburi w:tab) din primul
    fragment — indentarea reală o pune formatarea (1,25 cm). Cod neatins."""
    if _para_is_code(para):
        return 0
    changed = 0
    for el in list(para._p.iter()):
        if not isinstance(el.tag, str):
            continue
        if el.tag == qn("w:tab"):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                changed += 1
            continue
        if el.tag in (qn("w:drawing"), qn("w:pict")):
            break
        if el.tag == qn("w:t") and el.text:
            if not el.text.strip():
                el.text = ""
                continue
            stripped = el.text.lstrip(" \t")
            if stripped != el.text:
                el.text = stripped
                changed += 1
            break
    return changed


def _prepare_headings(doc) -> int:
    """Curăță textul titlurilor și le numerotează 1. / 1.1. / 1.1.1.
    Numerotarea se aplică DOAR dacă niciun titlu nu are deja număr."""
    changed = _promote_structural_headings(doc)
    changed += _remove_manual_toc(doc)
    heads = [p for p in doc.paragraphs if heading_level(p)]

    # 1) curățare text
    for p in heads:
        raw = _para_full_text(p)
        if _is_title_page_text(raw):
            continue
        new = _clean_heading_text(raw)
        if new and new != raw.strip():
            _set_para_text(p, new)
            changed += 1

    if not heads:
        return changed

    # 2) numerotare automată (doar dacă titlurile nu sunt deja numerotate)
    if not any(HEADING_NUM_RE.match(_para_full_text(p).strip()) for p in heads):
        counters = [0, 0, 0]
        for p in heads:
            raw = _para_full_text(p).strip()
            lvl = heading_level(p)
            if lvl > 3 or _is_title_page_text(raw) or HEADING_SKIP_RE.match(raw):
                continue
            if lvl == 1:
                counters[0] += 1; counters[1] = 0; counters[2] = 0
                num = f"{counters[0]}."
            elif lvl == 2:
                counters[1] += 1; counters[2] = 0
                num = f"{counters[0]}.{counters[1]}."
            else:
                counters[2] += 1
                num = f"{counters[0]}.{counters[1]}.{counters[2]}."
            _set_para_text(p, f"{num} {raw}")
            changed += 1
    else:
        # completarea numerotării: titlurile deja numerotate sincronizează
        # contoarele; cele fără număr primesc numărul următor din secvență
        # (skip pentru structurale/titlu, ca mai sus — referințele rămân valide)
        counters = [0, 0, 0]
        for p in heads:
            raw = _para_full_text(p).strip()
            lvl = heading_level(p)
            mnum = re.match(r"^(\d+(?:\.\d+)*)\.?\s+\S", raw)
            if mnum:
                parts = [int(x) for x in mnum.group(1).split(".")]
                counters = [0, 0, 0]
                for _j, _val in enumerate(parts[:3]):
                    counters[_j] = _val
                continue
            nosep = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", raw)
            if lvl > 3 or _is_title_page_text(raw) \
                    or HEADING_SKIP_RE.match(raw) or HEADING_SKIP_RE.match(nosep):
                continue
            if lvl == 1:
                counters[0] += 1; counters[1] = 0; counters[2] = 0
                num = f"{counters[0]}."
            elif lvl == 2:
                if counters[0] == 0:
                    counters[0] = 1
                counters[1] += 1; counters[2] = 0
                num = f"{counters[0]}.{counters[1]}."
            else:
                if counters[0] == 0:
                    counters[0] = 1
                if counters[1] == 0:
                    counters[1] = 1
                counters[2] += 1
                num = f"{counters[0]}.{counters[1]}.{counters[2]}."
            _set_para_text(p, f"{num} {raw}")
            changed += 1

    # 3) H1 rămas nenumerotat (ex. sărit la numerotare ca text de pagină de
    # titlu, „Raportul de defecte…”), urmat de H2-uri: e sub-titlu al
    # capitolului anterior, nu capitol separat — îl coborâm la Heading 2,
    # fără renumerotare (referințele din text rămân valide).
    for _i, _p in enumerate(heads):
        if heading_level(_p) != 1 or HEADING_NUM_RE.match(_para_full_text(_p).strip()):
            continue
        if _i + 1 >= len(heads) or heading_level(heads[_i + 1]) != 2:
            continue
        try:
            _want2 = doc.styles["Heading 2"]
        except Exception:
            continue
        if _p.style is None or _p.style.name != _want2.name:
            _p.style = _want2
            changed += 1
    return changed


def _make_field_para(instr: str, placeholder: str):
    """Paragraf cu câmp Word (fldSimple) — ex. TOC."""
    p = OxmlElement("w:p")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color"); c.set(qn("w:val"), "808080"); rPr.append(c)
    i = OxmlElement("w:i"); rPr.append(i)
    r.append(rPr)
    t = OxmlElement("w:t"); t.text = placeholder
    r.append(t)
    fld.append(r)
    p.append(fld)
    return p


def _make_cuprins_heading():
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); pPr.append(jc)
    spcA = OxmlElement("w:spacing"); spcA.set(qn("w:before"), "240"); spcA.set(qn("w:after"), "120")
    pPr.append(spcA)
    p.append(pPr)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(a), FONT_MAIN)
    rPr.append(rFonts)
    rPr.append(OxmlElement("w:b"))
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "28")  # 14 pt
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t"); t.text = "CUPRINS"
    r.append(t)
    p.append(r)
    return p


def _make_page_break_para():
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br"); br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    return p


def _enable_update_fields(doc):
    """Word actualizează TOC + PAGE la deschiderea documentului."""
    try:
        settings = doc.settings.element
        if settings.find(qn("w:updateFields")) is None:
            uf = OxmlElement("w:updateFields")
            uf.set(qn("w:val"), "true")
            settings.append(uf)
    except Exception:
        log.debug("ignorat", exc_info=True)


def _doc_has_toc(doc) -> bool:
    body = doc.element.body
    for fld in body.iter(qn("w:fldSimple")):
        if "TOC" in (fld.get(qn("w:instr")) or ""):
            return True
    for instr in body.iter(qn("w:instrText")):
        if "TOC" in (instr.text or ""):
            return True
    return False


def insert_toc(doc) -> int:
    """Inserează câmp TOC după pagina de titlu (sau după paragraful 'Cuprins')."""
    if _doc_has_toc(doc):
        return 0
    body = doc.element.body
    toc = _make_field_para(' TOC \\o "1-3" \\h \\z \\u ',
                           "Cuprinsul se generează automat "
                           "(click dreapta → Update Field / F9).")

    # 1) există deja paragraf 'Cuprins'?
    for p in doc.paragraphs:
        if re.match(r"(?i)^\s*(cuprins|con[țt]inut|continut)\s*\.?\s*$", _para_full_text(p)):
            p._p.addnext(toc)
            _enable_update_fields(doc)
            return 1

    # 2) înaintea primului titlu real de secțiune (după pagina de titlu /
    # tabelul de identificare) — NICIODATĂ la primul page-break din document,
    # care poate fi la mijloc (ex. înaintea unui capitol târziu)
    anchor = None
    _prev_el = None
    for ch in list(body):
        if ch.tag == qn("w:p"):
            try:
                _para = Paragraph(ch, doc)
                _st = (_para.style.name or "").lower() if _para.style is not None else ""
                if heading_level(_para) and not _st.startswith("title"):
                    anchor = _prev_el
                    break
            except Exception:
                log.debug("ignorat", exc_info=True)
        _prev_el = ch
    if anchor is not None and anchor.tag == qn("w:sectPr"):
        anchor = anchor.getprevious()
    if anchor is None:
        # fallback: după primul page-break (sfârșitul paginii de titlu)
        for br in body.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                par = br.getparent()
                while par is not None and par.tag != qn("w:p"):
                    par = par.getparent()
                if par is not None:
                    anchor = par
                    break

    new_els = [_make_cuprins_heading(), toc, _make_page_break_para()]
    if anchor is not None:
        pos = anchor
        for el in new_els:
            pos.addnext(el)
            pos = el
    else:
        for el in reversed(new_els):
            body.insert(0, el)
    _enable_update_fields(doc)
    return 1


def _format_para_single_no_snap(p_el):
    """Paragraf de antet/subsol sănătos: spacing single, 0/0, snapToGrid oprit.
    Fără snapToGrid=false, grila moștenită din stil/docDefaults (pas 12pt,
    tipic pentru documentele AI) taie jumătatea superioară a literelor mici
    din antet — simptomul raportat în Word. Alinierea (jc) se păstrează."""
    try:
        pPr = p_el.get_or_add_pPr()
    except Exception:
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
    try:
        spacing = pPr.get_or_add_spacing()
    except Exception:
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            rpr = pPr.find(qn("w:rPr"))
            if rpr is not None:
                rpr.addprevious(spacing)
            else:
                pPr.append(spacing)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")  # single
    try:
        snap = pPr.get_or_add_snapToGrid()
    except Exception:
        snap = pPr.find(qn("w:snapToGrid"))
        if snap is None:
            snap = OxmlElement("w:snapToGrid")
            anchor = pPr.find(qn("w:rPr"))
            if anchor is not None:
                anchor.addprevious(snap)
            else:
                pPr.append(snap)
    snap.set(qn("w:val"), "0")
    mark = pPr.find(qn("w:rPr"))
    if mark is not None:
        _set_lang_in_rpr(mark)


def _format_header_footer(doc, header_text=None):
    """Formatează TOATE antetele/subsolurile (inclusiv prima pagină):
    TNR negru păstrând dimensiunea existentă, single spacing, space 0,
    snapToGrid=false. Rulează ÎNAINTE de _add_page_numbers (care rescrie
    subsolul cu PAGE). Paragrafele imbricate (sdt/txbx) primesc pPr corect
    prin plimbarea XML; run-urile lor primesc limba prin sweep-ul final.
    Dacă header_text e dat ȘI antetul documentului e gol, antetul principal
    (nu prima pagină) primește exact acest text (ex. „Lucrarea individuală
    nr. 3 — … | Nume | Grupa”), cu dimensiunea primului run existent
    (implicit 10pt) și alinierea existentă (implicit dreapta). Un antet
    existent propriu documentului nu se suprascrie niciodată (anti-watermark
    străin între documente) — doar se formatează."""
    seen = set()
    for section in doc.sections:
        for part, is_main_header in ((section.header, True),
                                     (section.first_page_header, False),
                                     (section.footer, False),
                                     (section.first_page_footer, False)):
            try:
                if part is None or id(part._element) in seen:
                    continue
                seen.add(id(part._element))
                # Anti-contaminare între documente: un antet existent propriu
                # documentului NU se suprascrie niciodată cu textul configurat
                # global (acela e pentru documente fără antet). Altel textul
                # „Lucrarea individuală nr. 3…” ajunge ca un watermark străin
                # pe Laborator 7 etc. Textul configurat se aplică doar dacă
                # antetul documentului e gol.
                _existing_hdr = "".join(_p.text for _p in part.paragraphs).strip() if is_main_header else "x"
                if is_main_header and header_text and not _existing_hdr:
                    hp0 = part.paragraphs[0] if part.paragraphs else part.add_paragraph()
                    _old_sz = None
                    for _r in list(hp0._p.iter(qn("w:r"))):
                        if _run_has_image(_r):
                            continue  # sigla din antet rămâne
                        if _old_sz is None:
                            _rPr = _r.find(qn("w:rPr"))
                            _sz = _rPr.find(qn("w:sz")) if _rPr is not None else None
                            if _sz is not None:
                                try:
                                    _old_sz = Pt(int(_sz.get(qn("w:val"))) / 2)
                                except Exception:
                                    log.debug("ignorat", exc_info=True)
                        _r.getparent().remove(_r)
                    if hp0.alignment is None:
                        hp0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    _new_run = hp0.add_run(header_text)
                    _new_run.font.size = _old_sz or Pt(10)
                for hp in part.paragraphs:
                    _format_para_single_no_snap(hp._p)
                    for r in list(hp._p.iter(qn("w:r"))):
                        if _run_has_image(r):
                            continue  # imaginile din antet rămân neatinse
                        # size=None/bold=None: mărimea/îngroșarea existente
                        # (ex. antet 8pt gri) se păstrează, doar fontul/culoarea/
                        # limba se standardizează
                        _output_run_font(r, hp, size=None, bold=None, black=True)
                for p_el in part._element.iter(qn("w:p")):
                    _format_para_single_no_snap(p_el)
            except Exception:
                log.debug("ignorat", exc_info=True)


def _add_page_numbers(doc) -> int:
    """Numerotare jos, centrat, TNR 12. Pagina de titlu e numărată, dar fără număr afișat."""
    changed = 0
    for section in doc.sections:
        try:
            section.different_first_page_header_footer = True
            fpf = section.first_page_footer
            fpf.is_linked_to_previous = False  # titlul rămâne fără număr
        except Exception:
            log.debug("ignorat", exc_info=True)
        footer = section.footer
        footer.is_linked_to_previous = False
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        for r in list(fp._p.iter(qn("w:r"))):
            if _run_has_image(r):
                continue
            r.getparent().remove(r)
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _format_para_single_no_snap(fp._p)
        run = fp.add_run()
        fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText"); instr.set(XML_SPACE, "preserve"); instr.text = " PAGE "
        fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
        run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
        run.font.name = FONT_MAIN
        run.font.size = Pt(NORMAL_SIZE)
        run.font.color.rgb = RGBColor(0, 0, 0)
        _set_lang_in_rpr(_ensure_rpr(run._r))
        changed += 1
    _enable_update_fields(doc)
    return changed


def _fix_captions(doc) -> int:
    """Mută legendеle în poziția corectă:
    figura -> legendа DUPĂ imagine; tabelul -> titlul ÎNAINTE de tabel."""
    moved = 0
    paras = doc.paragraphs
    fig_moves = []
    for i in range(len(paras) - 1):
        p = paras[i]
        if (CAPTION_FIG_RE.match(p.text.strip()) and not _para_has_image(p)
                and _para_has_image(paras[i + 1])):
            fig_moves.append((p._p, paras[i + 1]._p))
    for cap, img in fig_moves:
        img.addnext(cap)
        moved += 1
    for table in iter_all_tables(doc):
        tbl = table._tbl
        sib = tbl.getnext()
        if sib is not None and sib.tag == qn("w:p"):
            para = Paragraph(sib, table)
            if CAPTION_TAB_RE.match(para.text.strip()):
                tbl.addprevious(sib)
                moved += 1
    return moved


_CAPTION_FIG_FULL_RE = re.compile(
    r"^\s*(figura|fig\.?|рисунок|figure)\s*(\d+(?:\.\d+)?)?\s*[-–—\.:]?\s*(.*)$", re.IGNORECASE)
_CAPTION_TAB_FULL_RE = re.compile(
    r"^\s*(tabelul|tabel|tablou|таблица|table)\s*(\d+(?:\.\d+)?)?\s*[-–—\.:]?\s*(.*)$", re.IGNORECASE)


def _canonical_caption_label(kind, orig_label):
    low = (orig_label or "").lower().strip()
    if kind == "fig":
        if "рисунок" in low:
            return "Рисунок"
        if "figure" in low:
            return "Figure"
        return "Figura" if low.startswith("figura") else "Fig."
    if "таблиц" in low:
        return "Таблица"
    if "table" in low and not low.startswith("tab"):
        return "Table"
    if low.startswith("tablou"):
        return "Tablou"
    return "Tabelul"


def _parse_caption(text):
    """(kind, etichetă canonică, număr|None, restul titlului) sau None."""
    m = _CAPTION_FIG_FULL_RE.match(text or "")
    kind = "fig"
    if not m:
        m = _CAPTION_TAB_FULL_RE.match(text or "")
        kind = "tab"
    if not m:
        return None
    rest = (m.group(3) or "").strip().lstrip("-–—.: ").strip()
    return kind, _canonical_caption_label(kind, m.group(1)), m.group(2), rest


def _caption_candidates(doc):
    """Legende reale (stil Caption sau adiacente imaginii/tabelului), în ordine."""
    body_children = list(doc.element.body)
    index_by_id = {id(ch): i for i, ch in enumerate(body_children)}
    out = []
    for p in doc.paragraphs:
        parsed = _parse_caption(_para_full_text(p).strip())
        if not parsed:
            continue
        kind = parsed[0]
        idx = index_by_id.get(id(p._p))
        adjacent = False
        if idx is not None:
            for off in (-1, 1):
                j = idx + off
                if 0 <= j < len(body_children):
                    sib = body_children[j]
                    if kind == "tab" and sib.tag == qn("w:tbl"):
                        adjacent = True
                    elif kind == "fig" and sib.tag == qn("w:p") \
                            and _para_has_image(Paragraph(sib, doc)):
                        adjacent = True
        style_name = (p.style.name or "").lower() if p.style is not None else ""
        if adjacent or "caption" in style_name or "legend" in style_name:
            out.append((p, parsed))
    return out, body_children, index_by_id


def _renumber_captions(doc) -> int:
    """Renumerotează legendele figurilor/tabelelor secvențial (continuu sau
    pe capitole dacă numerotarea existentă e de forma 1.1)."""
    candidates, _body, _idx = _caption_candidates(doc)
    if not candidates:
        return 0
    cand_by_id = {id(p._p): parsed for p, parsed in candidates}
    per_chapter = sum(1 for _p, (_k, _l, num, _r) in candidates if num and "." in num) >= 2
    changed = 0
    counters = {"fig": 0, "tab": 0}
    chapter = 0
    chapter_counters = {"fig": 0, "tab": 0}
    for p in doc.paragraphs:
        try:
            if heading_level(p) == 1 and not (p.style.name or "").lower().startswith("title") \
                    and not _is_structural_heading_text(_para_full_text(p)):
                chapter += 1
                chapter_counters = {"fig": 0, "tab": 0}
        except Exception:
            log.debug("ignorat", exc_info=True)
        parsed = cand_by_id.get(id(p._p))
        if not parsed:
            continue
        kind, label, _num, rest = parsed
        if per_chapter:
            chapter_counters[kind] += 1
            desired = f"{max(1, chapter)}.{chapter_counters[kind]}"
        else:
            counters[kind] += 1
            desired = str(counters[kind])
        new_text = f"{label} {desired}. {rest}" if rest else f"{label} {desired}."
        if new_text != _para_full_text(p).strip():
            _set_para_text(p, new_text)
            changed += 1
    return changed


def _ensure_object_references(doc) -> int:
    """Adaugă referința în text înaintea obiectului („(Tabelul 1)” /
    „(Figura 1)”) dacă paragraful-sursă nu o menționează deja — cerință GOST.
    Nu atinge textul dacă în față e titlu, legendă, imagine sau tabel."""
    changed = 0
    _cands, body_children, index_by_id = _caption_candidates(doc)
    if not _cands:
        return 0

    def prev_text_para_before(idx):
        for j in range(idx - 1, max(-1, idx - 5), -1):
            el = body_children[j]
            if el.tag != qn("w:p"):
                return None
            para = Paragraph(el, doc)
            txt = _para_full_text(para).strip()
            if not txt:
                continue
            if heading_level(para) or _parse_caption(txt) or _para_has_image(para):
                return None
            return para
        return None

    def append_ref(para, label, num):
        full = _para_full_text(para)
        if re.search(rf"(?i)\b{re.escape(label)}\s*\.?\s*{re.escape(num)}\b", full):
            return 0
        ts = [t for t in para._p.iter(qn("w:t")) if t.text and t.text.strip()]
        if not ts:
            return 0
        last = ts[-1]
        last.text = (last.text or "").rstrip() + f" ({label} {num})"
        return 1

    for p in doc.paragraphs:
        parsed = _parse_caption(_para_full_text(p).strip())
        if not parsed or not parsed[2]:
            continue
        kind, label, num, _rest = parsed
        idx = index_by_id.get(id(p._p))
        if idx is None:
            continue
        prev = None
        if kind == "tab":
            nxt = body_children[idx + 1] if idx + 1 < len(body_children) else None
            if nxt is None or nxt.tag != qn("w:tbl"):
                continue
            prev = prev_text_para_before(idx)
        else:
            prv = body_children[idx - 1] if idx > 0 else None
            if prv is None or prv.tag != qn("w:p") or not _para_has_image(Paragraph(prv, doc)):
                continue
            prev = prev_text_para_before(idx - 1)
        if prev is not None:
            changed += append_ref(prev, label, num)
    return changed


def _run_font_name(r_elem) -> str:
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        return ""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return ""
    return rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi")) or ""


def _para_is_code(p) -> bool:
    for r in p._p.iter(qn("w:r")):
        if _run_has_image(r):
            continue
        name = _run_font_name(r)
        if name and CODE_FONT_RE.search(name):
            return True
    return False


def _force_code_run(r_elem, parent_para):
    """Cod: Courier New 10 pt, negru (fără a atinge imaginile)."""
    run = Run(r_elem, parent_para)
    run.font.name = CODE_FONT
    run.font.size = Pt(10.0)
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = _ensure_rpr(r_elem)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        _insert_rpr_child(rPr, rFonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(a), CODE_FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rFonts.attrib.pop(qn(a), None)
    sz = _get_or_make_rpr_child(rPr, "w:sz")
    sz.set(qn("w:val"), "20")  # 10 pt
    szCs = _get_or_make_rpr_child(rPr, "w:szCs")
    szCs.set(qn("w:val"), "20")
    _set_lang_in_rpr(rPr)


def _ancestor_para(r_elem, doc):
    el = r_elem.getparent()
    while el is not None and el.tag != qn("w:p"):
        el = el.getparent()
    return Paragraph(el, doc) if el is not None else None


def _set_doc_language(doc):
    """Limba ro-RO peste tot (verificare ortografie): docDefaults, TOATE
    stilurile (Heading incluse — fără ea Word arată limba moștenită en-US
    și subliniază tot textul românesc), toate run-urile din corp/antete/
    subsoluri/prima pagină (inclusiv cele din sdt/txbxContent, invizibile
    pentru iter_all_paragraphs) și marcajele de paragraf (pPr/rPr).
    Run-urile cu imagini nu se ating; run-urile de cod își păstrează
    fontul monospace, primesc doar limba. Dimensiunile/boldul existente
    se păstrează (doar fontul TNR + culoarea neagră + limba)."""
    # --- docDefaults ---
    try:
        dd = doc.styles.element.find(qn("w:docDefaults"))
        if dd is not None:
            rd = dd.find(qn("w:rPrDefault"))
            if rd is not None:
                _set_lang_in_rpr(_ensure_rpr(rd))
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- toate stilurile ---
    try:
        for style in doc.styles:
            try:
                _set_lang_in_rpr(_ensure_rpr(style.element))
            except Exception:
                log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- sweep XML: corp + antete/subsoluri (toate secțiunile) ---
    roots = [doc.element.body]
    seen = set()
    for section in doc.sections:
        for part in (section.header, section.first_page_header,
                     section.footer, section.first_page_footer):
            try:
                if part is None or id(part._element) in seen:
                    continue
                seen.add(id(part._element))
                roots.append(part._element)
            except Exception:
                log.debug("ignorat", exc_info=True)
    for root_el in roots:
        if root_el is None:
            continue
        # marcaje de paragraf (pPr/rPr) — afectează textul tastat ulterior
        for p_el in root_el.iter(qn("w:p")):
            pPr = p_el.find(qn("w:pPr"))
            if pPr is not None:
                mark = pPr.find(qn("w:rPr"))
                if mark is not None:
                    _set_lang_in_rpr(mark)
        for r_el in root_el.iter(qn("w:r")):
            if _run_has_image(r_el):
                continue  # PROTECȚIE IMAGINI
            existing = _run_font_name(r_el)
            if existing and CODE_FONT_RE.search(existing):
                _set_lang_in_rpr(_ensure_rpr(r_el))  # codul rămâne monospace
            else:
                _output_run_font(r_el, _ancestor_para(r_el, doc),
                                 size=None, bold=None, black=True)


def _format_bibliography(doc) -> int:
    """După titlul 'Bibliografie': numerotare secvențială [1], [2], … (dacă
    intrările arată a referințe numerice), DOI normalizat la https://doi.org/…,
    fără alineat, indent suspendat 1 cm, justified. Reformatarea completă
    SM ISO 690:2022 a fiecărei intrări rămâne manuală."""
    changed = 0
    in_bib = False
    entries = []
    for p in doc.paragraphs:
        text = _para_full_text(p).strip()
        lvl = heading_level(p)
        if lvl or not text:
            if lvl:
                in_bib = _is_bibliography_heading(text)
            continue
        if in_bib:
            entries.append(p)
    # numerotare: doar dacă intrările arată a sistem numeric (majoritatea au
    # deja [n] sau conțin an/DOI/ISBN/URL); listele alfabetice autor-date rămân.
    if len(entries) >= 2:
        bracketed = sum(1 for p in entries
                        if re.match(r"^\s*\[\d+\]", _para_full_text(p).strip()))
        looks_ref = sum(1 for p in entries
                        if re.search(r"\b(19|20)\d{2}\b|doi|isbn|issn|https?://|www\.",
                                     _para_full_text(p), re.IGNORECASE))
        renumber_bracket = bracketed >= max(1, len(entries) // 2)
        add_numbers = (not renumber_bracket and bracketed == 0
                       and looks_ref >= 0.5 * len(entries))
        if renumber_bracket or add_numbers:
            for n, p in enumerate(entries, start=1):
                ts = [t for t in p._p.iter(qn("w:t")) if t.text and t.text.strip()]
                if not ts:
                    continue
                first = ts[0]
                old = first.text or ""
                if renumber_bracket:
                    new, _nsub = re.subn(r"^\s*\[\d+\]\s*", f"[{n}] ", old)
                    if not _nsub:  # n-avea prefix numeric în primul fragment
                        new = f"[{n}] " + old.lstrip()
                else:
                    new = f"[{n}] " + old.lstrip()
                if new != old:
                    first.text = new
                    changed += 1
    for p in entries:
        for t in p._p.iter(qn("w:t")):
            if not t.text:
                continue
            new = re.sub(r"(?i)\bdoi:\s*(10\.\d{4,9}/[^\s\]\)]+)", r"https://doi.org/\1", t.text)
            new = re.sub(r"https://doi\.org/https?://doi\.org/", "https://doi.org/", new)
            if new != t.text:
                t.text = new
                changed += 1
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.left_indent = Cm(1.0)
        pf.first_line_indent = Cm(-1.0)  # indent suspendat
        pf.line_spacing = 1.5
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        changed += 1
    return changed


def apply_rm_standard(doc, strict=False, add_toc=True, preset=None, header_text=None):
    _strip_watermarks(doc)  # watermark plutitor detectat automat, orice document
    _remove_empty_paragraphs(doc)
    _clean_metadata(doc)  # rsid + date template + customXml (înainte de formatare)
    _clean_theme_and_fonts(doc)  # tema -> TNR/negru (fontTable la final, după sweep)
    # --- Titluri: curățare text + numerotare; legendе în poziția corectă ---
    _prepare_headings(doc)
    _fix_captions(doc)
    _renumber_captions(doc)
    _ensure_object_references(doc)

    # --- Pagină: A4; margini după preset (stânga/dreapta/sus/jos, în mm).
    # Sursa presetului „Colegiul Tehnic Feroviar”: «Model Raport proiect»,
    # IP Colegiul Tehnic Feroviar din Bălți (30/10/20/20 mm).
    if preset is None:
        preset = "usm" if strict else "universal"  # compatibilitate cu apelurile vechi
    _, _, lm_mm, rm_mm, tm_mm, bm_mm = _PRESET_BY_ID.get(preset, _PRESET_BY_ID["universal"])
    def _hf_distance(margin_mm):
        # 10 mm, dar obligatoriu < margine − 8 mm (distața originală de
        # 12.49 mm cu margine 20/25.4 mm înghesuia antetul de marginea paginii)
        limit = margin_mm - 8.0
        return 10.0 if 10.0 < limit else max(1.0, limit - 2.0)

    for section in doc.sections:
        # secțiunile landscape (anexe/tabele late) își păstrează orientarea
        _landscape = False
        try:
            _landscape = bool(section.page_width and section.page_height
                              and section.page_width > section.page_height)
        except Exception:
            log.debug("ignorat", exc_info=True)
        section.page_width = Mm(297) if _landscape else Mm(210)
        section.page_height = Mm(210) if _landscape else Mm(297)
        section.left_margin = Mm(lm_mm)
        section.right_margin = Mm(rm_mm)
        section.top_margin = Mm(tm_mm)
        section.bottom_margin = Mm(bm_mm)
        section.header_distance = Mm(_hf_distance(tm_mm))
        section.footer_distance = Mm(_hf_distance(bm_mm))

    # --- Stil implicit Normal ---
    try:
        normal = doc.styles["Normal"]
        normal.font.name = FONT_MAIN
        normal.font.size = Pt(NORMAL_SIZE)
        normal.font.color.rgb = RGBColor(0, 0, 0)
    except Exception:
        log.debug("ignorat", exc_info=True)

    # --- Stiluri Heading: TNR negru (fără ele, titlurile rămân albastre
    # Calibri din tema documentului AI ori de câte ori lipsește formatarea
    # directă pe run; Heading 2/3 lipsă se creează în bucla de paragrafe) ---
    for _lvl, _sz in ((1, H1_SIZE), (2, H2_SIZE), (3, H2_SIZE)):
        try:
            _hs = doc.styles[f"Heading {_lvl}"]
            _hs.font.name = FONT_MAIN
            _hs.font.size = Pt(_sz)
            _hs.font.bold = True
            _hs.font.italic = (_lvl >= 3)
            _hs.font.color.rgb = RGBColor(0, 0, 0)
        except Exception:
            log.debug("ignorat", exc_info=True)

    # --- Paragrafe ---
    in_table = {p._p for t in iter_all_tables(doc)
                for p in iter_table_paragraphs(t)}
    body_paras = list(doc.paragraphs)
    first_head = next((i for i, p in enumerate(body_paras) if heading_level(p)),
                      len(body_paras))
    # paragrafele imediat după un page-break explicit (foaia de titlu, TOC)
    _preceded_by_break = set()
    for _bi, _bp in enumerate(body_paras[:-1]):
        if any(br.get(qn("w:type")) == "page" for br in _bp._p.iter(qn("w:br"))):
            _preceded_by_break.add(body_paras[_bi + 1]._p)
    _seen_h1 = False

    for pi, p in enumerate(iter_all_paragraphs(doc)):
        if p._p in in_table:
            continue  # paragrafele din tabele se formează separat, mai jos
        pf = p.paragraph_format
        lvl = heading_level(p)
        text = p.text.strip()
        has_img = any(_run_has_image(r) for r in p._p.iter(qn("w:r")))

        if lvl:
            _strip_leading_manual_indent(p)
            # H1: 14pt bold, MAJUSCULE, centrat | H2: 12pt bold, stânga |
            # H3+: 12pt bold + italic, stânga. Interval: 12pt înainte / 6pt după.
            # Stilul se aliniază nivelului dedus din numerotare ('3.1.' ->
            # Heading 2): Word generează CUPRINS-ul după stilul titlului,
            # nu după w:outlineLvl direct pe paragraf.
            if lvl <= 6:
                try:
                    try:
                        want = doc.styles[f"Heading {lvl}"]
                    except KeyError:
                        # documentul AI nu definește Heading 2 (doar Heading 1)
                        from docx.enum.style import WD_STYLE_TYPE
                        want = doc.styles.add_style(f"Heading {lvl}",
                                                    WD_STYLE_TYPE.PARAGRAPH)
                        want.base_style = doc.styles["Normal"]
                        want.font.name = FONT_MAIN
                        want.font.size = Pt(H1_SIZE if lvl == 1 else H2_SIZE)
                        want.font.bold = True
                        want.font.color.rgb = RGBColor(0, 0, 0)
                    if p.style is None or p.style.name != want.name:
                        p.style = want
                except Exception:
                    log.debug("ignorat", exc_info=True)
            if lvl == 1:
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                size = H1_SIZE
                raw = text
                if raw and raw != raw.upper() and not _is_title_page_text(raw):
                    _set_para_text(p, raw.upper())
            else:
                pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
                size = H2_SIZE
            pf.line_spacing = 1.5
            pf.space_before = Pt(12)
            pf.space_after = Pt(6)
            pf.keep_with_next = True
            # ghiduri RM: capitolele (H1) fără alineat; H2/H3 cu alineat 1,25cm
            pf.first_line_indent = Cm(0) if lvl == 1 else Cm(INDENT_CM)
            pf.left_indent = Cm(0)
            if lvl == 1:
                # fiecare capitol începe pe pagină nouă; elementele structurale
                # (Introducere/Concluzii/Bibliografie/Anexe) la fel, chiar dacă
                # sunt primul H1 — decât dacă urmează deja un page-break propriu
                if (_seen_h1 or _is_structural_heading_text(text)) \
                        and p._p not in _preceded_by_break:
                    pf.page_break_before = True
                _seen_h1 = True
            _set_outline_level(p, lvl)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=size, bold=True, black=True)
                # H1/H2 fără italic; H3+ cu italic
                run = Run(r, p)
                run.font.italic = (lvl >= 3)
        elif has_img:
            # Paragraf imagine: centrat, alineat 0, keep_with_next (rămâne lângă "Fig. X.")
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            pf.keep_with_next = True
        elif pi < first_head and not _para_is_code(p) and (
                first_head < len(body_paras) or _is_title_page_text(text)):
            # Pagina de titlu (până la primul titlu): TNR 14, bold, centrat, alineat 0.
            # Garda „first_head < len(...)”: într-un document FĂRĂ niciun titlu,
            # first_head == len(body_paras), iar ramura asta formata TOT corpul
            # ca pagină de titlu (centrat/bold/14pt) — textul normal trebuie să
            # ajungă în ramura „Text normal” de mai jos.
            # Foaia de titlu generată de aplicație rămâne cu interlat single (nu 1.5).
            pPr_el = p._p.pPr
            ps_el = pPr_el.find(qn("w:pStyle")) if pPr_el is not None else None
            gen_title = (ps_el is not None
                         and ps_el.get(qn("w:val")) == TITLE_PAGE_STYLE)
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.line_spacing = 1.0 if gen_title else 1.5
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=H1_SIZE, bold=True, black=True)
        elif text and CAPTION_RE.match(text):
            # Legendă (Figura 1.2 / Tabelul 1.2): centrată, TNR 12, NU bold, alineat 0
            _strip_leading_manual_indent(p)
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            # figuri: legendа e DUPĂ imagine (nu se lipește de următorul paragraf);
            # tabele: titlul e ÎNAINTE de tabel (rămâne lipit de el)
            pf.keep_with_next = not CAPTION_FIG_RE.match(text)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=NORMAL_SIZE, bold=False, black=True)
        elif text and _para_is_code(p):
            # Cod: Courier New 10pt, stânga, interlat 1.0, fără alineat
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _force_code_run(r, p)
        else:
            # Text normal: TNR 12, negru, justified, 1.5, 0/0pt, alineat 1.25cm
            _strip_leading_manual_indent(p)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.line_spacing = 1.5
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            if not _is_list_paragraph(p):
                pf.first_line_indent = Cm(INDENT_CM)
                pf.left_indent = Cm(0)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                # bold/italic existente rămân păstrate în textul normal
                _output_run_font(r, p, size=NORMAL_SIZE, bold=None, black=True)

    # --- Tabele: TNR 10pt negru, single spacing, alineat 0 ---
    for table in iter_all_tables(doc):
        _normalize_table_bw(doc, table)  # fără culori: Table Grid + zero umbrire
        _set_table_borders(table)
        for p in iter_table_paragraphs(table):
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.first_line_indent = Cm(0)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=TABLE_SIZE, bold=None, black=True)

    # --- Antete/subsoluri: TNR negru păstrând alinierea și dimensiunea
    # existente (ex. 8pt), single spacing, space 0, snapToGrid=false —
    # ÎNAINTE de numerotarea paginilor. Subsolul e apoi refăcut cu PAGE.
    _format_header_footer(doc, header_text=header_text)

    # --- Cuprins (TOC) + numerotare pagini + limbă ro-RO + bibliografie ---
    if add_toc:
        insert_toc(doc)
    _add_page_numbers(doc)
    _set_doc_language(doc)
    _format_bibliography(doc)
    # Curățare profundă styles.xml (după TOC — stilurile TOC sunt păstrate
    # explicit în _prune_unused_styles): normalizare + tăiere nefolosite,
    # apoi fontTable ajunge să vadă doar fonturile documentului real.
    _normalize_all_styles(doc)
    _prune_unused_styles(doc)
    _prune_unused_numbering(doc)
    _clean_styles_with_effects(doc)
    _clean_theme_and_fonts(doc, clean_font_table=True)  # fonturi nefolosite după sweep
    _set_image_alt_texts(doc)


def _set_table_header_repeat(table):
    """Primul rând se repetă pe paginile următoare (w:tblHeader), iar rândurile
    nu se rup între pagini (w:cantSplit) — cerințe uzuale pentru tabele lungi."""
    try:
        rows = list(table.rows)
    except Exception:
        return
    for idx, row in enumerate(rows):
        try:
            trPr = row._tr.get_or_add_trPr()
        except Exception:
            continue
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if idx == 0 and len(rows) > 1:
            th = trPr.find(qn("w:tblHeader"))
            if th is None:
                th = OxmlElement("w:tblHeader")
                trPr.append(th)
            th.set(qn("w:val"), "true")


def _set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")        # 4/8 pt = 0.5 pt
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)
    _set_table_header_repeat(table)


# ---------------------------------------------------------------------------
# Foaia de titlu (generator) — Model Raport proiect,
# IP Colegiul Tehnic Feroviar din Bălți
# ---------------------------------------------------------------------------

_TITLE_SZ_HALF = "28"  # 14 pt (jumătăți de punct)


def _norm_ro(s: str) -> str:
    """Normalizare diacritice pentru potrivire (ț/ţ, ș/ş)."""
    return (s or "").lower().translate(str.maketrans({"ț": "ţ", "ș": "ş"}))


def _title_pPr(style_name=None):
    pPr = OxmlElement("w:pPr")
    if style_name:
        ps = OxmlElement("w:pStyle"); ps.set(qn("w:val"), style_name); pPr.append(ps)
    spc = OxmlElement("w:spacing")
    spc.set(qn("w:before"), "0"); spc.set(qn("w:after"), "0")
    spc.set(qn("w:line"), "240"); spc.set(qn("w:lineRule"), "auto")  # interlat single
    pPr.append(spc)
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); pPr.append(jc)
    return pPr


def _title_rPr():
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(a), FONT_MAIN)  # Times New Roman
    rPr.append(rFonts)
    rPr.append(OxmlElement("w:b"))
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), _TITLE_SZ_HALF); rPr.append(sz)
    szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), _TITLE_SZ_HALF); rPr.append(szCs)
    c = OxmlElement("w:color"); c.set(qn("w:val"), "000000"); rPr.append(c)
    lang = OxmlElement("w:lang"); lang.set(qn("w:val"), LANG_RO)  # ro-RO
    rPr.append(lang)
    return rPr


def _make_title_para(text: str = ""):
    """Paragraf de titlu: TNR 14 pt, bold, centrat, interlat single."""
    p = OxmlElement("w:p")
    pPr = _title_pPr(style_name=TITLE_PAGE_STYLE)
    p.append(pPr)
    if text:
        r = OxmlElement("w:r")
        r.append(_title_rPr())
        t = OxmlElement("w:t")
        t.text = text
        if text.startswith(" ") or text.endswith(" "):
            t.set(XML_SPACE, "preserve")
        r.append(t)
        p.append(r)
    else:
        pPr.append(_title_rPr())  # rPr din pPr — linia goală păstrează înălțimea 14 pt
    return p


def _ensure_title_style(doc):
    """Creează stilul paragrafelor foii de titlu (dacă nu există deja)."""
    try:
        from docx.enum.style import WD_STYLE_TYPE
        try:
            doc.styles.add_style(TITLE_PAGE_STYLE, WD_STYLE_TYPE.PARAGRAPH)
        except ValueError:
            pass  # există deja
        st = doc.styles[TITLE_PAGE_STYLE]
        try:
            st._element.set(qn("w:styleId"), TITLE_PAGE_STYLE)  # pStyle -> styleId
        except Exception:
            log.debug("ignorat", exc_info=True)
        st.base_style = doc.styles["Normal"]
        st.font.name = FONT_MAIN
        st.font.size = Pt(14)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        _set_lang_in_rpr(_ensure_rpr(st.element))
    except Exception:
        log.debug("ignorat", exc_info=True)


def build_title_page_paragraphs(fields: dict):
    """Elementele foii de titlu («Model Raport proiect», IP Colegiul Tehnic
    Feroviar din Bălți), în ordine; ultimul element = page break."""
    lines = [
        # ș/ț cu virgulă (U+0219/U+021B), ortografia corectă română;
        # ş/ţ cu sedilă rămân recunoscute la detectare prin _norm_ro
        "Ministerul Educației și Cercetării al Republicii Moldova",
        "IP Colegiul Tehnic Feroviar din Bălți",
        "", "",
        "RAPORT",
        "la proiectul de cercetare",
        "",
        f"TEMA: {fields['tema']}",
        "", "",
        f"Specialitatea: {fields['specialitatea']}",
        f"Calificarea: {fields['calificarea']}",
        "", "",
        f"Efectuat: {fields['efectuat']}",
        f"Grupa: {fields['grupa']}",
        "",
        f"Verificat: {fields['verificat']}",
        "",
        f"Nota: {fields['nota']}",
        "", "",
        # orașul și anul jos pe pagină, cerut de «Model Raport proiect»
        f"Bălți, {fields.get('anul') or datetime.now().year}",
    ]
    paras = [_make_title_para(t) for t in lines]
    paras.append(_make_page_break_para())  # după titlu — pagină nouă
    return paras


def doc_has_title_page(doc) -> bool:
    """Heuristică: primele paragrafe conțin 'Ministerul Educației' / 'IP Colegiul' /
    'Universitatea' (foaia de titlu a altei instituții trebuie și ea înlocuită,
    altfel documentul ajunge cu două foi de titlu)."""
    for p in doc.paragraphs[:15]:
        t = _norm_ro(_para_full_text(p)).strip()
        if ("ministerul educa" in t or t.startswith("ip colegiul")
                or t.startswith("universitatea")):
            return True
    return False


def _looks_like_title_line(text: str) -> bool:
    t = _norm_ro(text).strip()
    if not t:
        return True
    return (_is_title_page_text(text) or "raport" in t or "proiect" in t
            or "republicii moldova" in t or "colegiul" in t or "universitatea" in t)


def remove_title_page(doc) -> int:
    """Șterge paragrafele foii de titlu de la începutul documentului,
    până la (și inclusiv) primul page break. Oprire la primul titlu (heading)
    sau la primul paragraf de conținut care nu arată ca pagină de titlu."""
    body = doc.element.body
    removed = 0
    for child in list(body):
        if child.tag != qn("w:p"):
            break
        para = Paragraph(child, doc)
        if heading_level(para):
            break  # începe conținutul real (titlu) — nu se atinge
        text = _para_full_text(para)
        if text.strip() and not _looks_like_title_line(text):
            break
        has_break = any(br.get(qn("w:type")) == "page" for br in child.iter(qn("w:br")))
        if _run_has_image(child):
            break  # protecție imagini: nu ștergem paragrafe cu imagini
        child.getparent().remove(child)
        removed += 1
        if has_break:
            break  # sfârșitul paginii de titlu
    return removed


def insert_title_page(doc, fields: dict) -> int:
    """Inserează foaia de titlu la începutul documentului + page break."""
    _ensure_title_style(doc)
    els = build_title_page_paragraphs(fields)
    body = doc.element.body
    for el in reversed(els):
        body.insert(0, el)
    # pagina de titlu nu se numerotează (aceeași convenție ca la numerotare)
    try:
        for section in doc.sections:
            section.different_first_page_header_footer = True
            if section.first_page_footer is not None:
                section.first_page_footer.is_linked_to_previous = False
    except Exception:
        log.debug("ignorat", exc_info=True)
    return len(els)


def apply_title_page(src_path: str, fields: dict, replace_if_exists=True):
    """Deschide documentul, înlocuiește (opțional) titlul existent, inserează
    foaia de titlu și salvează ca *_Curat.docx.
    Returnează (out_path, actiune); actiune in {'inserted','replaced','exists'}."""
    if not os.path.isfile(src_path):
        raise ValueError(f"Fișierul nu există: {src_path}")
    if not os.path.splitext(src_path)[1].lower() == ".docx":
        raise ValueError("Doar fișierele .docx sunt suportate.")
    doc = Document(src_path)
    had_title = doc_has_title_page(doc)
    if had_title and not replace_if_exists:
        return None, "exists"
    if had_title:
        remove_title_page(doc)
    insert_title_page(doc, fields)
    return save_document(doc, src_path), ("replaced" if had_title else "inserted")


# ---------------------------------------------------------------------------
# Procesare completă
# ---------------------------------------------------------------------------


_CURAT_SUFFIX_RE = re.compile(r"_Curat(?:_\d+)?$", re.IGNORECASE)


def _output_candidates(src_path: str):
    """Numele posibile ale rezultatului, în ordine: <nume>_Curat.docx,
    <nume>_Curat_2.docx, ... Sufixul _Curat existent nu se mai dublează
    (foaie de titlu -> curățare dădea înainte „x_Curat_Curat.docx”), iar
    fișierul sursă nu e suprascris niciodată."""
    base, _ = os.path.splitext(src_path)
    base = _CURAT_SUFFIX_RE.sub("", base)
    src_norm = os.path.normcase(os.path.abspath(src_path))
    for i in range(1, 100):
        cand = f"{base}_Curat.docx" if i == 1 else f"{base}_Curat_{i}.docx"
        if os.path.normcase(os.path.abspath(cand)) != src_norm:
            yield cand


def save_document(doc, src_path: str) -> str:
    """Salvează ca <nume>_Curat.docx (cu fallback _Curat_2, _Curat_3... dacă
    fișierul e deschis în Word sau e protejat la scriere)."""
    out_path = None
    for out_path in _output_candidates(src_path):
        try:
            doc.save(out_path)
            return out_path
        except PermissionError:
            continue
    raise PermissionError(
        f"Nu pot salva {out_path}: fișierul este deschis în Word sau este protejat la scriere.")


def process_document(src_path: str, do_ai: bool, do_rm: bool,
                     strict=False, add_toc=True, preset=None, header_text=None,
                     deep_ai: bool = True, stats=None) -> str:
    if not os.path.isfile(src_path):
        raise ValueError(f"Fișierul nu există: {src_path}")

    _, ext = os.path.splitext(src_path)
    ext_l = ext.lower()
    if ext_l == ".doc":
        raise ValueError(
            "Formatul vechi .doc nu este suportat. Deschide documentul în Word "
            "și salvează-l ca .docx, apoi repetați curățarea.")
    if ext_l != ".docx":
        raise ValueError("Doar fișierele .docx sunt suportate.")

    try:
        doc = Document(src_path)
    except Exception as e:
        raise ValueError(
            f"Nu pot deschide documentul (posibil protejat cu parolă sau corupt): {e}") from e

    # Pentru raportul GUI/CLI: numărăm caracterele problematice înainte/după
    # (doar când ni se cere statistica — apelurile vechi rămân rapide ca înainte)
    if stats is not None and do_ai and deep_ai:
        try:
            stats["invisible_before"] = _quick_problem_char_count(doc)
        except Exception:
            stats["invisible_before"] = None
    if do_ai:
        clean_ai_slop(doc, deep_ai=deep_ai, stats=stats)
    if do_rm:
        apply_rm_standard(doc, strict=strict, add_toc=add_toc, preset=preset,
                          header_text=header_text)
    if not do_ai and not do_rm:
        raise ValueError("Selectează cel puțin o opțiune de curățare.")
    if stats is not None and do_ai and deep_ai and stats.get("invisible_before") is not None:
        try:
            after = _quick_problem_char_count(doc)
            stats["invisible_after"] = after
            stats["invisible_removed"] = max(0, stats["invisible_before"] - after)
        except Exception:
            log.debug("ignorat", exc_info=True)

    return save_document(doc, src_path)


def process_document_with_stats(src_path: str, do_ai: bool, do_rm: bool,
                                strict=False, add_toc=True, preset=None,
                                header_text=None, deep_ai: bool = True):
    """Ca process_document, dar returnează și statistica curățării profunde AI."""
    stats = {}
    out = process_document(src_path, do_ai, do_rm, strict=strict, add_toc=add_toc,
                           preset=preset, header_text=header_text,
                           deep_ai=deep_ai, stats=stats)
    return out, stats


# ---------------------------------------------------------------------------
# Interfața grafică
# ---------------------------------------------------------------------------

APP_BG = "#18181b"
ZONE_BG = "#202024"
ZONE_BORDER = "#3f3f46"
STATUS_FG = "#a1a1aa"


class DocxCleanApp:
    def __init__(self, root: TkinterDnD.Tk):
        self.root = root
        self.file_path = None
        self._result_q = queue.Queue()  # firul de lucru -> firul principal (fără apeluri Tk din fir)
        self._scan_q = queue.Queue()    # firul de scanare AI -> principal
        self._title_q = queue.Queue()   # firul foii de titlu -> principal
        self._scan_working = False
        self.cfg = load_config()   # setări persistente (JSON)
        # starea interfeței se declară aici, nu se creează „din mers” cu getattr
        self._working = False       # curățare / foaie de titlu în curs
        self.last_output = None     # ultimul fișier salvat (butonul „Deschide folderul”)
        self._arrow_phase = 0
        self._proc_dots = 0

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("dark-blue")

        root.title(f"DocxClean MD {__version__}")
        # Înălțimea fixă 740 depășește ecranele cu scalare mare (150% ->
        # ecran logic ~720px), iar butoanele de jos rămân tăiate/sub bara
        # de activități. Limităm înălțimea la ecranul disponibil.
        # Bug: rădăcina e tk.Tk simplu (TkinterDnD.Tk), deci geometry() e în
        # pixeli fizici, dar widgeturile CTk își scalează dimensiunile cu
        # DPI-ul ferestrei (ex. 1.25) → conținutul cerea ~925px într-o
        # fereastră de 740px, iar eticheta de status (expand) era stoarsă
        # la ~0px — mesajele „Fișier selectat”/„Salvat” invizibile.
        _screen_h = root.winfo_screenheight() or 740
        _scale = 1.0
        try:
            from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
            _scale = ScalingTracker.get_window_dpi_scaling(root) or 1.0
        except Exception:
            log.debug("ignorat", exc_info=True)
        _design_h = min(740, max(620, _screen_h / _scale - 70))
        _height = int(min(_design_h * _scale, max(480, _screen_h - 60)))
        root.geometry(f"420x{_height}")
        root.resizable(False, False)
        root.configure(bg=APP_BG)

        main = ctk.CTkFrame(root, fg_color=APP_BG, corner_radius=0)
        main.pack(fill="both", expand=True)
        self._main_frame = main

        # --- Titlu ---
        ctk.CTkLabel(main, text="DocxClean MD",
                     font=ctk.CTkFont(size=22, weight="bold"),
                     text_color=("#fafafa")).pack(pady=(18, 12))

        # --- Zona Drag & Drop ---
        self.drop_frame = ctk.CTkFrame(
            main, width=356, height=178, corner_radius=14,
            fg_color=ZONE_BG, border_width=1, border_color=ZONE_BORDER)
        self.drop_frame.pack(padx=32, pady=(0, 16))
        self.drop_frame.pack_propagate(False)

        self.drop_icon = ctk.CTkLabel(self.drop_frame, text="\u2193",
                                      font=ctk.CTkFont(size=34, weight="bold"),
                                      text_color="#71717a")
        self.drop_icon.pack(pady=(22, 2))
        self.drop_title = ctk.CTkLabel(self.drop_frame, text="Trage aici fișierul .docx",
                                       font=ctk.CTkFont(size=15, weight="bold"),
                                       text_color="#e4e4e7")
        self.drop_title.pack(pady=(2, 0))
        self.drop_sub = ctk.CTkLabel(self.drop_frame, text="sau apasă pentru a selecta",
                                     font=ctk.CTkFont(size=12),
                                     text_color="#71717a")
        self.drop_sub.pack(pady=(0, 14))

        for widget in (self.drop_frame, self.drop_icon, self.drop_title, self.drop_sub):
            widget.bind("<Button-1>", lambda e: self.browse())
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self.on_drop)
        # animație hover pe zona de drop (bordură verde la trecerea mouse-ului)
        self.drop_frame.bind("<Enter>", lambda e: self.drop_frame.configure(border_color="#22c55e"))
        self.drop_frame.bind("<Leave>", lambda e: self.drop_frame.configure(border_color=ZONE_BORDER))

        # --- Comutatoare ---
        self.sw_ai = ctk.CTkSwitch(main, text="Curăță AI Slop & XML",
                                   onvalue=1, offvalue=0,
                                   command=self._sync_switch_states,
                                   progress_color="#22c55e", width=320)
        self.sw_ai.select()
        self.sw_ai.pack(padx=34, anchor="w", pady=(2, 6))

        # Curățare profundă AI: invizibile Unicode, text ascuns în XML,
        # revizii acceptate, linkuri utm AI, proprietăți custom AI (implicit ON,
        # memorată în config). Legitimi: emoji ZWJ, bidi RTL, alb pe fond colorat.
        self.sw_deep = ctk.CTkSwitch(main, text="Șterge invizibile/ascunse AI + revizii",
                                     onvalue=1, offvalue=0,
                                     progress_color="#22c55e", width=320)
        if self.cfg.get("deep_ai", True):
            self.sw_deep.select()
        self.sw_deep.pack(padx=34, anchor="w", pady=(2, 6))

        self.sw_rm = ctk.CTkSwitch(main, text="Aplică standard academic RM",
                                   onvalue=1, offvalue=0,
                                   command=self._sync_switch_states,
                                   progress_color="#22c55e", width=320)
        self.sw_rm.select()
        self.sw_rm.pack(padx=34, anchor="w", pady=(2, 6))

        self.sw_toc = ctk.CTkSwitch(main, text="Inserează Cuprins automat (TOC)",
                                    onvalue=1, offvalue=0,
                                    progress_color="#22c55e", width=320)
        self.sw_toc.select()
        self.sw_toc.pack(padx=34, anchor="w", pady=(2, 6))

        # --- Preseturi de margini (A4), valori în mm: stânga/dreapta/sus/jos.
        # Implicit: Colegiul Tehnic Feroviar (30/10/20/20) — sursă:
        # «Model Raport proiect», IP Colegiul Tehnic Feroviar din Bălți.
        ctk.CTkLabel(main, text="Margini pagină (A4):",
                     font=ctk.CTkFont(size=12), text_color="#a1a1aa")\
            .pack(padx=34, anchor="w", pady=(4, 2))
        self.preset_var = ctk.StringVar(
            value=self.cfg.get("margin_preset", DEFAULT_PRESET_ID))
        if self.preset_var.get() not in _PRESET_BY_ID:
            self.preset_var.set(DEFAULT_PRESET_ID)
        self.preset_radios = []
        for pid, label, *_ in MARGIN_PRESETS:
            rb = ctk.CTkRadioButton(main, text=label, variable=self.preset_var,
                                    value=pid, command=self._on_preset_change,
                                    fg_color="#22c55e", hover_color="#22c55e",
                                    border_color="#52525b",
                                    font=ctk.CTkFont(size=13))
            rb.pack(padx=40, anchor="w", pady=(0, 3))
            self.preset_radios.append(rb)

        # --- Antet pagină (header): text configurabil, salvat în config.
        # Gol = se păstrează antetul existent din document (doar formatat). ---
        ctk.CTkLabel(main, text="Antet pagină (header):",
                     font=ctk.CTkFont(size=12), text_color="#a1a1aa")\
            .pack(padx=34, anchor="w", pady=(6, 2))
        self.header_entry = ctk.CTkEntry(
            main, height=30, border_width=1, border_color=ZONE_BORDER,
            fg_color=ZONE_BG,
            placeholder_text="Gol = păstrează antetul existent")
        _hdr_saved = self.cfg.get("header_text", "")
        if _hdr_saved:
            self.header_entry.insert(0, str(_hdr_saved))
        self.header_entry.pack(fill="x", padx=34, pady=(0, 4))
        self._sync_switch_states()

        # --- Buton: deschide folderul cu rezultatul ---
        self.open_btn = ctk.CTkButton(
            main, text="Deschide folderul cu rezultatul", height=32, corner_radius=10,
            font=ctk.CTkFont(size=12),
            fg_color="#3f3f46", hover_color="#52525b", text_color="#e4e4e7",
            state="disabled", command=self.open_result)
        self.open_btn.pack(padx=32, fill="x", side="bottom", pady=(0, 6))

        # --- Buton principal ---
        self.clean_btn = ctk.CTkButton(
            main, text="Curăță Documentul", height=44, corner_radius=10,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color="#e4e4e7", hover_color="#d4d4d8", text_color="#111113",
            command=self.start_clean)
        self.clean_btn.pack(padx=32, fill="x", side="bottom", pady=(4, 6))

        # --- Buton: generator foaie de titlu ---
        self.title_btn = ctk.CTkButton(
            main, text="Generează foaia de titlu", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#3f3f46", hover_color="#52525b", text_color="#e4e4e7",
            state="disabled", command=self.open_title_dialog)
        self.title_btn.pack(padx=32, fill="x", side="bottom", pady=(4, 0))

        # --- Buton: scanare AI fără modificări (raport detaliat) ---
        self.scan_btn = ctk.CTkButton(
            main, text="Scanează urme AI (fără modificări)", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#3f3f46", hover_color="#52525b", text_color="#e4e4e7",
            command=self.start_scan)
        self.scan_btn.pack(padx=32, fill="x", side="bottom", pady=(4, 0))

        # --- Status ---
        self.status = ctk.CTkLabel(main, text="Gata de utilizat.", height=38,
                                   font=ctk.CTkFont(size=12),
                                   text_color=STATUS_FG, wraplength=360)
        self.status.pack(side="bottom", fill="both", expand=True, pady=(6, 10))
        # După prima mapare, ScalingTracker aplică scalarea DPI (×1.25 etc.)
        # peste dimensiunile widgeturilor: înălțimea cerută reală poate
        # depăși geometry() inițială, storcând eticheta de status la ~1px.
        # Refitem înălțimea ferestrei la necesarul post-scalare.
        self.root.after(250, self._fit_window_height)
        self.root.after(1200, self._fit_window_height)  # după stabilizarea scalării DPI
        self.root.after(140, self._animate_arrow)  # animație săgeată zona de drop

    def _fit_window_height(self):
        try:
            self.root.update_idletasks()
            needed = self._main_frame.winfo_reqheight()
            cur_h = self.root.winfo_height()
            screen_h = self.root.winfo_screenheight() or (needed + 60)
            x = max(0, self.root.winfo_rootx())
            y = self.root.winfo_rooty()
            # bara de activități ~48px. Normalizăm mereu: înălțimea =
            # max(cerința post-scalare, cea curentă), limitată la ecran;
            # dacă fereastra (plasată de WM la y>0) iese sub ecran, o
            # urcăm la y=8. Altfel butonul de jos rămâne sub bara de activități.
            new_h = min(max(cur_h, needed + 4), max(480, screen_h - 56))
            if y < 0 or y + new_h > screen_h - 48:
                y = 8
            if new_h != cur_h or y != self.root.winfo_rooty():
                self.root.geometry(
                    f"{self.root.winfo_width()}x{new_h}+{x}+{y}")
        except Exception:
            log.debug("ignorat", exc_info=True)

    # --------------------------------------------------- Animații vizuale
    def _animate_arrow(self):
        """Săgeata ↓ din zona de drop „plutește” ușor sus/jos (buclă ~140ms)."""
        try:
            if self.root.state() == "iconic" or self.file_path:
                # fereastra minimizată sau fișier deja ales: animația nu se
                # vede / nu mai invită la drop, deci nu consumăm CPU degeaba
                self.root.after(500, self._animate_arrow)
                return
            self._arrow_phase = self._arrow_phase + 1
            off = int(round(3 * math.sin(self._arrow_phase * 0.45)))
            self.drop_icon.pack_configure(pady=(22 + off, 2))
        except Exception:
            return  # fereastra închisă -> bucla se oprește singură
        try:
            self.root.after(140, self._animate_arrow)
        except Exception:
            log.debug("ignorat", exc_info=True)

    def _animate_processing(self):
        """Puncte animate în status cât timp documentul se procesează."""
        if not self._working:
            return
        self._proc_dots = self._proc_dots + 1
        self.set_status("Se procesează documentul" + "." * ((self._proc_dots % 3) + 1))
        self.root.after(350, self._animate_processing)

    # ------------------------------------------------------------------ DnD
    def on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except Exception:
            paths = [event.data.strip("{}")]
        for path in paths:
            path = path.strip("{}").strip()
            if path.lower().endswith(".docx"):
                self._set_file(path)
                return
        self.set_status("⚠ Doar fișiere .docx sunt acceptate.", warn=True)

    def browse(self):
        path = filedialog.askopenfilename(
            title="Selectează document Word",
            filetypes=[("Document Word", "*.docx")])
        if path:
            self._set_file(path)

    def _set_file(self, path: str):
        self.file_path = path
        name = os.path.basename(path)
        if len(name) > 32:
            name = name[:29] + "..."
        self.drop_title.configure(text=name)
        self.drop_sub.configure(text="apasă din nou pentru alt fișier")
        self.title_btn.configure(state="normal")
        self.set_status(f"Fișier selectat: {os.path.basename(path)}")

    def _sync_switch_states(self):
        """Opțiunile dependente se dezactivează odată cu comutatorul lor:
        TOC, marginile și antetul se aplică doar în standardul RM, iar
        curățarea profundă doar împreună cu curățarea AI. Înainte rămâneau
        active și nu aveau niciun efect, ceea ce arăta ca un bug."""
        rm_state = "normal" if self.sw_rm.get() else "disabled"
        self.sw_toc.configure(state=rm_state)
        for rb in self.preset_radios:
            rb.configure(state=rm_state)
        self.header_entry.configure(state=rm_state)
        self.sw_deep.configure(state="normal" if self.sw_ai.get() else "disabled")

    # ------------------------------------------------------------- Preseturi
    def _on_preset_change(self):
        self.cfg["margin_preset"] = self.preset_var.get()
        save_config(self.cfg)

    # ------------------------------------------------------------------ Run
    def start_clean(self):
        if self._working:
            return
        if not self.file_path:
            self.set_status("⚠ Niciun fișier selectat. Trage sau alege un .docx.")
            return
        do_ai = bool(self.sw_ai.get())
        do_rm = bool(self.sw_rm.get())
        if not do_ai and not do_rm:
            self.set_status("⚠ Selectează cel puțin un comutator.")
            return
        do_toc = bool(self.sw_toc.get())
        deep_ai = bool(self.sw_deep.get())
        preset = self.preset_var.get()
        header_text = self.header_entry.get().strip()
        self.cfg["header_text"] = header_text
        self.cfg["deep_ai"] = deep_ai
        save_config(self.cfg)

        self._working = True
        self.clean_btn.configure(state="disabled", text="Se procesează...")
        self.scan_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.set_status("Se procesează documentul...")
        self.root.after(350, self._animate_processing)

        threading.Thread(target=self._worker,
                         args=(self.file_path, do_ai, do_rm, do_toc, preset, header_text, deep_ai),
                         daemon=True).start()
        self.root.after(100, self._poll_results)

    def _poll_results(self):
        """Citește rezultatul firului de lucru DOAR din firul principal.

        Bug reparat: firul de lucru apela root.after() direct — Tk/Tcl nu
        permite apeluri din alt fir (RuntimeError: main thread is not in main
        loop): excepția omora firul ÎNAINTE de _done(), butonul rămânea blocat
        pe „Se procesează...”, _working=True pentru totdeauna și niciun clic
        ulterior nu mai pornea curățarea (în exe-ul --windowed traceback-ul nu
        se vedea nicăieri). Acum firul pune rezultatul într-o coadă și această
        funcție (programată din firul principal) îl preia."""
        try:
            while True:
                try:
                    ok, msg, out = self._result_q.get_nowait()
                except queue.Empty:
                    break
                self._done(ok, msg, out)
        except Exception:
            log.debug("ignorat", exc_info=True)
        if self._working:
            try:
                self.root.after(100, self._poll_results)
            except Exception:
                log.debug("ignorat", exc_info=True)

    def _worker(self, path, do_ai, do_rm, do_toc, preset, header_text=None, deep_ai=True):
        try:
            out, stats = process_document_with_stats(
                path, do_ai, do_rm, add_toc=do_toc, preset=preset,
                header_text=header_text or None, deep_ai=deep_ai)
            aplicate = []
            if do_ai:
                aplicate.append("curățare AI")
            if do_rm:
                aplicate.append("standard RM")
            msg = f"✔ Salvat: {os.path.basename(out)} ({', '.join(aplicate)})"
            if do_ai and deep_ai:
                deep = stats.get("deep") or {}
                hidden = (deep.get("hidden_runs") or {}).get("runs", 0) \
                    + (deep.get("extra") or {}).get("extra_hidden_runs", 0)
                bits = []
                if stats.get("invisible_removed"):
                    bits.append(f"{stats['invisible_removed']} invizibile")
                if hidden:
                    bits.append(f"{hidden} ascunse")
                if bits:
                    msg += f" — eliminate: {', '.join(bits)}"
            if not do_rm:
                # fără mesajul ăsta, rezultatul parțial (doar AI) arată
                # ca un bug: fonturi/margini neschimbate în Word
                msg += " — ⚠ standardul RM NU a fost aplicat (comutatorul e oprit)"
            ok = True
        except Exception as e:
            out = None
            log.exception("Curățarea a eșuat: %s", path)
            msg = f"✖ Eroare: {e} (detalii în {log_file_path()})"
            ok = False
        # NICIODATĂ apeluri Tk de aici (fir secundar): rezultatul ajunge la
        # interfață prin coadă, preluat de _poll_results din firul principal.
        self._result_q.put((ok, msg, out))

    def _done(self, ok, msg, out=None):
        self._working = False
        self.clean_btn.configure(state="normal", text="Curăță Documentul")
        if not self._scan_working:
            self.scan_btn.configure(state="normal")
        if ok and out:
            self.last_output = out
            self.open_btn.configure(state="normal")
        self.set_status(msg, warn=not ok)
        if not ok:
            # eticheta de status taie mesajele lungi și nu se poate copia:
            # eroarea completă apare și într-un dialog (Ctrl+C funcționează)
            messagebox.showerror("DocxClean MD", msg)

    # --------------------------------------------------- Scanare AI
    def start_scan(self):
        if self._scan_working:
            self.set_status("Scanarea este deja în curs...")
            return
        if self._working:
            self.set_status("⚠ Așteptați terminarea curățării înainte de scanare.")
            return
        if not self.file_path:
            self.set_status("⚠ Niciun fișier selectat. Trage sau alege un .docx.")
            return
        self._scan_working = True
        self.scan_btn.configure(state="disabled", text="Se scanează...")
        self.set_status("Se scanează documentul pentru urme AI...")
        threading.Thread(target=self._scan_worker, args=(self.file_path,),
                         daemon=True).start()
        self.root.after(100, self._poll_scan)

    def _scan_worker(self, path):
        # NICIODATĂ apeluri Tk de aici: rezultatul vine prin coadă (_poll_scan)
        try:
            report = scan_ai_traces(path)
            try:
                text = format_ai_scan_report(report)
            except Exception:
                text = str(report)
            self._scan_q.put((True, report, text))
        except Exception as e:
            log.exception("Scanarea a eșuat: %s", path)
            self._scan_q.put((False, f"✖ Eroare la scanare: {e} (detalii în {log_file_path()})", ""))

    def _poll_scan(self):
        try:
            while True:
                try:
                    ok, payload, text = self._scan_q.get_nowait()
                except queue.Empty:
                    break
                self._scan_done(ok, payload, text)
        except Exception:
            log.debug("ignorat", exc_info=True)
        if self._scan_working:
            try:
                self.root.after(100, self._poll_scan)
            except Exception:
                log.debug("ignorat", exc_info=True)

    def _scan_done(self, ok, payload, text):
        self._scan_working = False
        self.scan_btn.configure(state="normal", text="Scanează urme AI (fără modificări)")
        if ok:
            report = payload if isinstance(payload, dict) else {}
            self._last_scan_report = report
            self._last_scan_text = text
            total = report.get("technical_findings", 0)
            fp = report.get("generator_fingerprint") or {}
            self.set_status(f"Scanare AI: {total} invizibile/ascunse · "
                            f"amprentă generator/vizuală {fp.get('effective_points', fp.get('overall_points', 0))} pct")
            self.open_scan_dialog(text)
        else:
            self.set_status(str(payload), warn=True)

    def open_scan_dialog(self, report_text):
        dlg = ctk.CTkToplevel(self.root)
        dlg.title("Raport scanare AI")
        _w, _h = 640, 620
        try:
            from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
            _scale = ScalingTracker.get_window_dpi_scaling(self.root) or 1.0
            _w = int(max(420, min(640, self.root.winfo_screenwidth() / _scale - 40)))
            _h = int(max(420, min(620, self.root.winfo_screenheight() / _scale - 100)))
        except Exception:
            log.debug("ignorat", exc_info=True)
        dlg.geometry(f"{_w}x{_h}")
        dlg.resizable(True, True)
        dlg.configure(fg_color=APP_BG)
        dlg.transient(self.root)

        def _activate():
            for _win in (dlg, self.root):
                try:
                    _win.attributes("-alpha", 1.0)
                except Exception:
                    log.debug("ignorat", exc_info=True)
            try:
                dlg.lift()
                dlg.focus_force()
                dlg.grab_set()
            except Exception:
                log.debug("ignorat", exc_info=True)

        dlg.after(80, _activate)

        # butoanele jos ÎNAINTEA textbox-ului (pack side=bottom), ca la titlu
        btns = ctk.CTkFrame(dlg, fg_color="transparent")
        btns.pack(side="bottom", fill="x", padx=16, pady=(6, 14))

        def _copy_report():
            try:
                dlg.clipboard_clear()
                dlg.clipboard_append(report_text)
                dlg.update()
            except Exception:
                log.debug("ignorat", exc_info=True)

        def _save_report():
            initial = (os.path.splitext(os.path.basename(self.file_path or "document.docx"))[0]
                       + "_raport_ai.txt")
            path = filedialog.asksaveasfilename(
                parent=dlg, title="Salvează raportul AI", initialfile=initial,
                initialdir=os.path.dirname(self.file_path or ""),
                defaultextension=".txt", filetypes=[("Fișier text", "*.txt")])
            if path:
                try:
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(report_text)
                except Exception as e:
                    messagebox.showerror("DocxClean MD", f"Nu pot salva raportul: {e}", parent=dlg)

        def _close():
            try:
                dlg.grab_release()
            except Exception:
                log.debug("ignorat", exc_info=True)
            dlg.destroy()

        ctk.CTkButton(btns, text="Copiază raportul", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13), fg_color="#3f3f46",
                      hover_color="#52525b", text_color="#e4e4e7", command=_copy_report)\
            .pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(btns, text="Salvează .txt", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13), fg_color="#3f3f46",
                      hover_color="#52525b", text_color="#e4e4e7", command=_save_report)\
            .pack(side="left", expand=True, fill="x", padx=6)
        ctk.CTkButton(btns, text="Închide", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13, weight="bold"), fg_color="#e4e4e7",
                      hover_color="#d4d4d8", text_color="#111113", command=_close)\
            .pack(side="left", expand=True, fill="x", padx=(6, 0))

        box = ctk.CTkTextbox(dlg, fg_color=ZONE_BG, border_width=1,
                             border_color=ZONE_BORDER, wrap="word",
                             font=ctk.CTkFont(size=12, family="Consolas"))
        box.pack(expand=True, fill="both", padx=16, pady=(14, 6))
        box.insert("1.0", report_text)
        box.configure(state="disabled")

    # --------------------------------------------------- Foaia de titlu
    def open_title_dialog(self):
        if not self.file_path:
            self.set_status("⚠ Selectează întâi un fișier .docx.", warn=True)
            return
        saved = self.cfg.get("title", {}) if isinstance(self.cfg.get("title"), dict) else {}

        dlg = ctk.CTkToplevel(self.root)
        dlg.title("Foaia de titlu")
        _dlg_h = 620
        try:  # la scalare 150% ecranul logic e ~720px: 620 fix tăia butonul OK
            from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
            _scale = ScalingTracker.get_window_dpi_scaling(self.root) or 1.0
            _dlg_h = max(420, min(620, int(self.root.winfo_screenheight() / _scale) - 100))
        except Exception:
            log.debug("ignorat", exc_info=True)
        dlg.geometry(f"470x{_dlg_h}")
        dlg.resizable(False, False)
        dlg.configure(fg_color=APP_BG)
        dlg.transient(self.root)

        def _activate_dialog():
            # după randare: opacitate deplină (asigurare contra -alpha rămas
            # de la ScalingTracker), în față + focus, apoi grab modal
            for _w in (dlg, self.root):
                try:
                    _w.attributes("-alpha", 1.0)
                except Exception:
                    log.debug("ignorat", exc_info=True)
            try:
                dlg.lift()
                dlg.focus_force()
                dlg.grab_set()
            except Exception:
                log.debug("ignorat", exc_info=True)

        dlg.after(80, _activate_dialog)

        # Butoanele Aplică/Ieșire + mesajul de eroare se fixează pe fundul
        # dialogului (pack side=bottom ÎNAINTEA câmpurilor): rămân mereu
        # vizibile, chiar dacă înălțimea calculată e mai mică decât
        # conținutul scalat DPI (înainte erau tăiate sub marginea dialogului).
        btns = ctk.CTkFrame(dlg, fg_color="transparent")
        btns.pack(side="bottom", fill="x", padx=24, pady=(10, 14))
        err = ctk.CTkLabel(dlg, text="", font=ctk.CTkFont(size=11),
                           text_color="#ef4444", wraplength=400)
        err.pack(side="bottom", fill="x", padx=24, pady=(8, 2))

        def _fit_dialog():
            # înălțimea cerută reală (post-scalare) -> geometry CTkToplevel
            # așteaptă valori nescalate; limităm la spațiul rămas pe ecran
            try:
                from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
                dlg.update_idletasks()
                _dscale = ScalingTracker.get_window_dpi_scaling(dlg) or 1.0
                _needed = dlg.winfo_reqheight() / _dscale
                _screen_h = dlg.winfo_screenheight() or 1080
                _y = dlg.winfo_rooty()
                if _y < 0 or _y + _needed * _dscale > _screen_h - 48:
                    _y = 8
                _avail = (_screen_h - 48 - _y) / _dscale
                _target = int(min(max(_needed + 4, _dlg_h), _avail))
                if _target != _dlg_h or _y != dlg.winfo_rooty():
                    dlg.geometry(f"470x{_target}+{max(0, dlg.winfo_rootx())}+{_y}")
            except Exception:
                log.debug("ignorat", exc_info=True)

        dlg.after(300, _fit_dialog)
        dlg.after(1300, _fit_dialog)

        ctk.CTkLabel(dlg, text="Generează foaia de titlu",
                     font=ctk.CTkFont(size=17, weight="bold"),
                     text_color="#fafafa").pack(pady=(14, 2))
        ctk.CTkLabel(dlg, text="Model Raport proiect — IP Colegiul Tehnic Feroviar din Bălți",
                     font=ctk.CTkFont(size=11),
                     text_color="#71717a").pack(pady=(0, 6))

        entries = {}
        for key, label, default, req in TITLE_FIELDS:
            ctk.CTkLabel(dlg, text=label + (" *" if req else ""),
                         font=ctk.CTkFont(size=12), text_color="#a1a1aa",
                         anchor="w").pack(fill="x", padx=24, pady=(7, 0))
            ent = ctk.CTkEntry(dlg, height=30, border_width=1,
                               border_color=ZONE_BORDER, fg_color=ZONE_BG)
            ent.insert(0, str(saved.get(key, default) or default))
            ent.pack(fill="x", padx=24, pady=(2, 0))
            entries[key] = ent

        # err + btns sunt create și fixate pe fund mai sus (pack side=bottom)

        def on_ok():
            values, missing = {}, []
            for key, label, _default, req in TITLE_FIELDS:
                v = entries[key].get().strip()
                values[key] = v
                if req and not v:
                    entries[key].configure(border_color="#ef4444")  # câmp gol -> roșu
                    missing.append(label)
                else:
                    entries[key].configure(border_color=ZONE_BORDER)
            if missing:
                err.configure(text="Completează câmpurile obligatorii: "
                              + ", ".join(missing))
                return
            # Ultimile valori (fără Nota) -> config JSON
            tcfg = self.cfg.setdefault("title", {})
            for key, _label, _default, _req in TITLE_FIELDS:
                if key != "nota":
                    tcfg[key] = values[key]
            save_config(self.cfg)
            try:
                dlg.grab_release()
            except Exception:
                log.debug("ignorat", exc_info=True)
            dlg.destroy()
            self._generate_title(values)

        def on_exit():
            try:
                dlg.grab_release()
            except Exception:
                log.debug("ignorat", exc_info=True)
            dlg.destroy()

        ctk.CTkButton(btns, text="Aplică", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13, weight="bold"),
                      fg_color="#e4e4e7", hover_color="#d4d4d8",
                      text_color="#111113", command=on_ok)\
            .pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(btns, text="Ieșire", height=34, corner_radius=10,
                      font=ctk.CTkFont(size=13),
                      fg_color="#3f3f46", hover_color="#52525b",
                      text_color="#e4e4e7", command=on_exit)\
            .pack(side="left", expand=True, fill="x", padx=(6, 0))

    def _generate_title(self, fields: dict, replace: bool = False):
        """Inserează foaia de titlu în documentul selectat (rezultat *_Curat.docx).

        Deschiderea/salvarea .docx rulează în fir separat, ca la curățare:
        pe un document mare cu imagini fereastra nu mai „îngheață”. Dacă
        documentul are deja foaie de titlu, firul se oprește fără modificări
        și întrebarea „Înlocuiți?” se pune din firul principal."""
        if self._working:
            return
        path = self.file_path
        self._working = True
        for btn in (self.clean_btn, self.scan_btn, self.title_btn, self.open_btn):
            btn.configure(state="disabled")
        self.set_status("Se generează foaia de titlu...")

        def _title_worker():
            try:
                out, action = apply_title_page(path, fields, replace_if_exists=replace)
                self._title_q.put((True, out, action))
            except Exception as e:
                log.exception("Generarea foii de titlu a eșuat: %s", path)
                self._title_q.put((False, f"✖ Eroare: {e} (detalii în {log_file_path()})", None))

        threading.Thread(target=_title_worker, daemon=True).start()
        self.root.after(100, lambda: self._poll_title(fields))

    def _poll_title(self, fields: dict):
        try:
            ok, out, action = self._title_q.get_nowait()
        except queue.Empty:
            self.root.after(100, lambda: self._poll_title(fields))
            return
        self._working = False
        self.clean_btn.configure(state="normal")
        self.scan_btn.configure(state="normal")
        self.title_btn.configure(state="normal")
        if self.last_output:
            self.open_btn.configure(state="normal")
        if not ok:
            self.set_status(out, warn=True)
            return
        if action == "exists":
            if messagebox.askyesno(
                    "DocxClean MD",
                    "Foaia de titlu există deja în document.\nÎnlocuiți?"):
                self._generate_title(fields, replace=True)
            else:
                self.set_status("Foaia de titlu — operațiune anulată.")
            return
        verb = "înlocuită" if action == "replaced" else "adăugată"
        # ca la „Curăță Documentul”: butonul de folder devine activ, iar
        # fișierul rezultat rămâne selectat — altfel utilizatorul trebuia
        # să-l caute manual și fluxul părea neterminat
        self.last_output = out
        self.open_btn.configure(state="normal")
        self._set_file(out)
        self.set_status(f"✔ Foaia de titlu {verb}: {os.path.basename(out)} "
                        f"— fișierul e selectat pentru curățare.")

    def open_result(self):
        path = self.last_output
        if path and os.path.isfile(path):
            # listă de argumente: fără interpretarea ghilimelelor din nume de fișier
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])

    def set_status(self, text, warn=False):
        self.status.configure(text=text,
                              text_color="#fbbf24" if warn else STATUS_FG)


def _resource_path(name: str):
    """Gaseste un fisier inclus in exe (--onefile) sau langa script."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    path = os.path.join(base, name)
    return path if os.path.exists(path) else None


def main():
    setup_logging()
    log.info("Pornire DocxClean MD")
    root = TkinterDnD.Tk()
    # Iconul aplicatiei in bara de titlu / taskbar (rastoonul)
    icon = _resource_path("icon.ico")
    if icon:
        try:
            root.iconbitmap(icon)
        except Exception:
            log.debug("ignorat", exc_info=True)
    DocxCleanApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
