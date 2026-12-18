"""Ortografia română: cuvintele care nu sunt în dicționarul Rospell.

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

from .config import PROJECT_DIR, log

# în exe dicționarul stă lângă cod (DocxCleanMD.spec), ca fonturile din ui/theme.py
DICT_PATH = os.path.join(getattr(sys, "_MEIPASS", PROJECT_DIR), "assets", "dict", "ro_RO")
MIN_LEN = 3             # „și”, „o”, „e”: prea scurte ca să merite căutate
MAX_SUGGESTED = 10      # sugestiile durează (~0,5 s fiecare): doar primele cuvinte primesc
_WORD_RE = re.compile(r"[^\W\d_]+(?:[-'’][^\W\d_]+)*")
_SKIP_RE = re.compile(r"(?:https?://|www\.)\S+|\S+@\S+\.\w+", re.IGNORECASE)
_CEDILLA = str.maketrans("şţŞŢ", "șțȘȚ")      # sedila are regula ei în mistake_finder

_dictionary = None
_loaded = False
_lock = threading.Lock()


def dictionary():
    """Dicționarul, încărcat o singură dată (~1 s); None dacă lipsește spylls sau fișierul."""
    global _dictionary, _loaded
    with _lock:
        if not _loaded:
            _loaded = True
            try:
                from spylls.hunspell import Dictionary
                _dictionary = Dictionary.from_files(DICT_PATH)
            except (ImportError, OSError):
                log.warning("Dicționarul românesc nu s-a încărcat: %s", DICT_PATH, exc_info=True)
    return _dictionary


def _sentence_start(text: str, start: int) -> bool:
    before = text[:start].rstrip(" \t\"„«(–-")
    return not before or before[-1] in ".!?:…\n"


class Checker:
    """Verifică mai multe paragrafe la rând; ține minte ce cuvinte a căutat deja."""

    def __init__(self, max_suggested: int = MAX_SUGGESTED):
        self.dict = dictionary()
        self.known = {}
        self.suggestions = {}
        self.max_suggested = max_suggested

    def _ok(self, word: str) -> bool:
        if word not in self.known:
            self.known[word] = bool(self.dict.lookup(word))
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
