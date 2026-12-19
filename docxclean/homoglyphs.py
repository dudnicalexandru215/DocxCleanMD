"""Litere-dublură: „а” chirilic în loc de „a” latin și invers.

E un truc cunoscut contra verificării: cuvântul arată la fel, dar pentru
calculator e alt cuvânt, deci textul copiat nu se mai potrivește. Turnitin și
StrikePlagiarism îl marchează. Aici: mistake_finder marchează cuvintele cu
litere din două alfabete, iar compare.py le aduce la alfabetul majoritar
înainte de comparare, ca trucul să nu ascundă textul comun.
"""

import re
import unicodedata

# perechi care arată identic (sau aproape) în fonturile obișnuite
_CYR_TO_LAT = {
    "а": "a", "е": "e", "о": "o", "р": "p", "с": "c", "у": "y", "х": "x", "і": "i",
    "ј": "j", "ѕ": "s", "ԁ": "d", "һ": "h", "ӏ": "l", "ԛ": "q", "ԝ": "w",
    "А": "A", "В": "B", "Е": "E", "К": "K", "М": "M", "Н": "H", "О": "O", "Р": "P",
    "С": "C", "Т": "T", "У": "Y", "Х": "X", "І": "I", "Ј": "J", "Ѕ": "S",
}
_GREEK_TO_LAT = {
    "α": "a", "ο": "o", "ρ": "p", "ε": "e", "ι": "i", "κ": "k", "ν": "v", "τ": "t", "υ": "u",
    "Α": "A", "Β": "B", "Ε": "E", "Ζ": "Z", "Η": "H", "Ι": "I", "Κ": "K", "Μ": "M",
    "Ν": "N", "Ο": "O", "Ρ": "P", "Τ": "T", "Υ": "Y", "Χ": "X",
}
_TO_LAT = {**_CYR_TO_LAT, **_GREEK_TO_LAT}
_LAT_TO_CYR = {lat: cyr for cyr, lat in _CYR_TO_LAT.items()}
_WORD_RE = re.compile(r"[^\W\d_]{2,}")
SCRIPTS = {"LATIN": "latin", "CYRILLIC": "chirilic", "GREEK": "grec"}


def _script(ch: str) -> str:
    name = unicodedata.name(ch, "")
    return next((s for s in SCRIPTS if name.startswith(s)), "")


def _scripts(word: str) -> dict:
    counts = {}
    for ch in word:
        script = _script(ch)
        if script:
            counts[script] = counts.get(script, 0) + 1
    return counts


def main_script(text: str) -> str:
    """„LATIN” sau „CYRILLIC”: alfabetul cu mai multe litere în text."""
    counts = _scripts(text)
    return "CYRILLIC" if counts.get("CYRILLIC", 0) > counts.get("LATIN", 0) else "LATIN"


def fold(word: str, main: str = "") -> str:
    """Cuvântul cu litere din două alfabete, adus la alfabetul majoritar al lui.
    Cu main (alfabetul documentului): și un cuvânt scris numai cu dubluri din
    alt alfabet („а” chirilic singur într-un text românesc) trece în main."""
    counts = _scripts(word)
    if len(counts) < 2:
        if main == "LATIN" and counts.get("CYRILLIC") and all(c in _CYR_TO_LAT for c in word):
            return "".join(_CYR_TO_LAT[c] for c in word)
        if main == "CYRILLIC" and counts.get("LATIN") and all(c in _LAT_TO_CYR for c in word):
            return "".join(_LAT_TO_CYR[c] for c in word)
        return word
    if counts.get("CYRILLIC", 0) > counts.get("LATIN", 0):
        return "".join(_LAT_TO_CYR.get(c, c) for c in word)
    return "".join(_TO_LAT.get(c, c) for c in word)


def mixed_words(text: str) -> list:
    """[(start, end, mesaj)] pentru cuvintele scrise cu litere din două alfabete."""
    out = []
    for m in _WORD_RE.finditer(text):
        counts = _scripts(m.group())
        if len(counts) < 2:
            continue
        main = max(counts, key=counts.get)
        odd = [c for c in m.group() if _script(c) and _script(c) != main]
        letters = ", ".join(f"„{c}” {SCRIPTS[_script(c)]}" for c in dict.fromkeys(odd))
        out.append((m.start(), m.end(),
                    f"cuvânt cu litere din alt alfabet ({letters} într-un cuvânt "
                    f"{SCRIPTS[main]}): ascunde textul de verificarea copierii"))
    return out
