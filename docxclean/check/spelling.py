"""Ortografia: cuvintele care nu sunt în dicționarul limbii (română sau rusă).

Dicționarul (assets/dict/ro_RO.dic și .aff, Rospell 3.3.10, licență GPL 2.0 /
LGPL 2.1 / MPL 1.1 la alegere) e același ca în LibreOffice și Firefox. Îl citește
spylls, Hunspell scris în Python (licență MPL 2.0): merge și pe PC, și în
browserul telefonului (Pyodide), fără internet.

Ca să nu marcheze nume proprii și termeni, se sar cuvintele cu majusculă din
interiorul propoziției, abrevierile (MAJUSCULE), cuvintele cu cifre, adresele
web și cuvintele foarte scurte. Restul e un semn de verificat, nu o greșeală
sigură: termenii de specialitate pot lipsi din dicționar.
"""

import os
import re
import sys
import threading

from ..core.config import PROJECT_DIR, log

# în exe dicționarul stă lângă cod (DocxCleanMD.spec), ca fonturile din ui/theme.py
DICT_DIR = os.path.join(getattr(sys, "_MEIPASS", PROJECT_DIR), "assets", "dict")
# română: Rospell; rusă (grupele rusofone): dicționarul lui A. Lebedev din LibreOffice (BSD)
DICT_PATHS = {"ro": os.path.join(DICT_DIR, "ro_RO"), "ru": os.path.join(DICT_DIR, "ru_RU")}
# termenii IT în engleză (cspell, MIT), generați de tools/make_terms.py
TERMS_PATH = os.path.join(DICT_DIR, "terms_tech.txt")
# terminațiile românești puse cu cratimă după un termen străin: framework-ul, commit-urile
RO_ENDINGS = {"ul", "ului", "uri", "urile", "urilor", "le", "lor", "lui", "a", "ii", "iile"}
MIN_LEN = 3             # „și”, „o”, „e”: prea scurte ca să merite căutate
MAX_SUGGESTED = 10      # sugestiile durează (~0,5 s fiecare): doar primele cuvinte primesc
_WORD_RE = re.compile(r"[^\W\d_]+(?:[-'’][^\W\d_]+)*")
_SKIP_RE = re.compile(r"(?:https?://|www\.)\S+|\S+@\S+\.\w+", re.IGNORECASE)
_CEDILLA = str.maketrans("şţŞŢ", "șțȘȚ")      # sedila are regula ei în mistake_finder

_dictionaries = {}
_terms = None
_lock = threading.Lock()


def dictionary(lang: str = "ro"):
    """Dicționarul limbii, încărcat o singură dată (~1 s); None dacă lipsește spylls
    sau fișierul."""
    with _lock:
        if lang not in _dictionaries:
            path = DICT_PATHS.get(lang, DICT_PATHS["ro"])
            try:
                from spylls.hunspell import Dictionary
                _dictionaries[lang] = Dictionary.from_files(path)
            except (ImportError, OSError):
                log.warning("Dicționarul nu s-a încărcat: %s", path, exc_info=True)
                _dictionaries[lang] = None
    return _dictionaries[lang]


def tech_terms() -> set:
    """Termenii IT, cu litere mici; mulțime goală dacă fișierul lipsește."""
    global _terms
    with _lock:
        if _terms is None:
            try:
                with open(TERMS_PATH, encoding="utf-8") as f:
                    _terms = {line.strip().lower() for line in f
                              if line.strip() and not line.startswith("#")}
            except OSError:
                log.warning("Lista termenilor IT nu s-a încărcat: %s", TERMS_PATH, exc_info=True)
                _terms = set()
    return _terms


def _sentence_start(text: str, start: int) -> bool:
    before = text[:start].rstrip(" \t\"„«(–-")
    return not before or before[-1] in ".!?:…\n"


class Checker:
    """Verifică mai multe paragrafe la rând; ține minte ce cuvinte a căutat deja."""

    def __init__(self, lang: str = "ro", max_suggested: int = MAX_SUGGESTED, words=()):
        self.lang = lang
        self.dict = dictionary(lang)
        # termenii IT și „Cuvintele mele” din Reguli, fără să conteze literele mari
        self.terms = tech_terms() | {w.lower() for w in words}
        self.known = {}
        self.suggestions = {}
        self.max_suggested = max_suggested

    def _plain(self, word: str) -> bool:
        return bool(self.dict.lookup(word)) or word.lower() in self.terms

    def _ok(self, word: str) -> bool:
        if word not in self.known:
            ok = self._plain(word)
            if not ok and "-" in word:
                # „framework-ul”, „python-docx”: fiecare parte cunoscută, iar după
                # cratimă poate veni o terminație românească
                *parts, last = word.split("-")
                ending = self.lang == "ro" and last.lower() in RO_ENDINGS
                parts += [] if ending else [last]
                ok = all(self._plain(p) for p in parts)
            self.known[word] = ok
        return self.known[word]

    def _suggest(self, word: str) -> str:
        if word not in self.suggestions:
            found = ""
            if len(self.suggestions) < self.max_suggested:
                try:
                    found = next(iter(self.dict.suggest(word)), "")
                except (ValueError, IndexError, KeyError):
                    log.warning("Sugestia pentru %r a eșuat", word, exc_info=True)
            self.suggestions[word] = found
        return self.suggestions[word]

    def marks(self, text: str) -> list:
        """[{"start", "end", "kind": "typo", "message"}] pentru cuvintele necunoscute."""
        if self.dict is None:
            return []
        skipped = [(m.start(), m.end()) for m in _SKIP_RE.finditer(text)]
        out = []
        for m in _WORD_RE.finditer(text):
            word = m.group().translate(_CEDILLA)
            if len(word) < MIN_LEN or any(a <= m.start() < b for a, b in skipped):
                continue
            if word.isupper() or any(c.isupper() for c in word[1:]):
                continue                     # abrevieri, CamelCase, nume de produse
            if word[0].isupper():
                if not _sentence_start(text, m.start()):
                    continue                 # nume proprii
                if self._ok(word.lower()):
                    continue
            if self._ok(word):
                continue
            hint = self._suggest(word)
            message = f"cuvânt care nu e în dicționar: „{m.group()}”"
            if hint:
                message += f"; poate „{hint}”"
            out.append({"start": m.start(), "end": m.end(), "kind": "typo", "message": message})
        return out
