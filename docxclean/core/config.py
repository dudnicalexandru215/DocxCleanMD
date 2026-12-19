"""Constante, preseturi de margini, câmpurile foii de titlu, setări JSON și jurnal."""

import contextlib
import contextvars
import json
import logging
import logging.handlers
import os
import re
import sys

from docx.oxml.ns import qn
from lxml import etree

# părțile din .docx vin de la studenți: fără entități, DTD și rețea (XXE, „billion laughs”)
_SAFE_XML = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False,
                            huge_tree=False)


def parse_part(blob: bytes):
    """Rădăcina XML a unei părți din pachet, citită cu parserul fără entități."""
    return etree.fromstring(blob, _SAFE_XML)

# Jurnal: in exe-ul --windowed nu exista consola, deci erorile se scriu in
# fisierul docxclean.log de langa setari (vezi setup_logging). Pana la
# setup_logging() loggerul nu are handler si nu scrie nimic (ex. in teste).
log = logging.getLogger("docxclean")

# rădăcina proiectului (folderul cu main.py), nu folderul pachetului docxclean/
# docxclean/core/config.py -> folderul proiectului, trei niveluri mai sus
PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

__version__ = "2.0.0"
# de aici se verifică versiunile noi (GitHub Releases)
GITHUB_REPO = "dudnicalexandru215/DocxCleanMD"
# ---------------------------------------------------------------------------
# Constante de curățare / standardizare
# ---------------------------------------------------------------------------

FONT_MAIN = "Times New Roman"
NORMAL_SIZE = 12.0
H1_SIZE = 14.0
H2_SIZE = 12.0
TABLE_SIZE = 11.0  # ghiduri RM (USM/ANACEC): text în tabele TNR 11pt, interlat 1
INDENT_CM = 1.25

# Fontul documentului procesat acum. Profilul de formatare îl schimbă doar pe
# durata unei procesări (using_font); ContextVar e separat pe fiecare fir, deci
# două documente procesate în paralel nu își amestecă fonturile.
_DOC_FONT = contextvars.ContextVar("doc_font", default=FONT_MAIN)


def doc_font() -> str:
    return _DOC_FONT.get()


@contextlib.contextmanager
def using_font(font: str):
    token = _DOC_FONT.set(font or FONT_MAIN)
    try:
        yield
    finally:
        _DOC_FONT.reset(token)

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
# și în rusă (grupele rusofone): „Рисунок 1.1”, „Рис. 2”, „Таблица 3”
CAPTION_FIG_RE = re.compile(r"^\s*(fig\.?|figura|рис\.|рисунок)\s*[\d\-\.]*", re.IGNORECASE)
CAPTION_TAB_RE = re.compile(r"^\s*(tabelul|tabel|таблица)\s*[\d\-\.]*", re.IGNORECASE)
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
                    "calificarea", "efectuat", "grupa", "verificat", "nota", "colegiul",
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
    ("institutia",    "Instituția",              "IP Colegiul Tehnic Feroviar din Bălți", True),
    ("tip_lucrare",   "Tipul lucrării",          "RAPORT", True),
    ("subtitlu",      "Subtitlu",                "la proiectul de cercetare", False),
    ("tema",          "Tema proiectului",        "", True),
    ("efectuat",      "Efectuat (Nume Prenume)", "", True),
    ("grupa",         "Grupa",                   "", True),
    ("specialitatea", "Specialitatea",           "", False),
    ("calificarea",   "Calificarea",             "", False),
    ("verificat",     "Verificat",               "", False),
    ("nota",          "Nota",                    "______", False),
    ("orasul",        "Orașul",                  "Bălți", False),
    ("anul",          "Anul",                    "", False),
]
TITLE_DEFAULTS = {key: default for key, _label, default, _req in TITLE_FIELDS}

# ---------------------------------------------------------------------------
# Config JSON (presetul de margini + ultimele valori din foaia de titlu)
# ---------------------------------------------------------------------------


def _config_path() -> str:
    """Calea fișierului JSON de setări: lângă exe/script, altfel în %APPDATA%."""
    base = (os.path.dirname(os.path.abspath(sys.executable))
            if getattr(sys, "frozen", False) else PROJECT_DIR)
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
