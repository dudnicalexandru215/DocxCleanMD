"""Verificarea conformității cu standardul RM după curățare.

Aici ajung problemele pe care programul nu le poate repara singur, pentru că
ține de conținut: o figură fără legendă, o sursă necitată, o secțiune goală.
Lista se arată utilizatorului ca „de verificat manual”; documentul nu se schimbă.
"""

import re

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..core.config import CAPTION_FIG_RE, CAPTION_TAB_RE
from ..core.paragraphs import _is_bibliography_heading, _para_full_text, heading_level
from ..core.xml_utils import _para_has_image

# trimiteri bibliografice în text: [3], [1, 4], [2-5], [2–5]
_CITATION_RE = re.compile(r"\[(\d+(?:\s*[,;\-–]\s*\d+)*)\]")
_MAX_LISTED = 8        # câte numere de surse se enumeră într-un mesaj
# părțile obligatorii ale unui raport; se cer doar la documente cu capitole
# (cheile din titlu în română și rusă, numele părții pe limba grupei)
_REQUIRED_PARTS = ((("introducere", "введени"), {"ro": "Introducere", "ru": "Введение"}),
                   (("concluz", "заключени", "вывод"), {"ro": "Concluzii", "ru": "Заключение"}),
                   (("bibliograf", "литератур", "источник"),
                    {"ro": "Bibliografie", "ru": "Список литературы"}))
# numărul din legendă: „Figura 2.3”, „Tabelul 4”, „Fig. 1-2”
_CAPTION_NUM_RE = re.compile(r"^\s*(?:fig\.?|figura|tabelul|tabel|рис\.|рисунок|таблица)\s*"
                             r"(\d+(?:[.\-]\d+)?)", re.IGNORECASE)
_CAPTION_MAX = 160          # o legendă e scurtă; un paragraf lung care începe cu „Figura 1” e text
# trimiterile din text: „figura 2.1”, „fig. 3”, „tabelul 1.2”, „(tab. 4)”
_FIG_REF_RE = re.compile(r"\b(?:fig\.|figur(?:a|ii|ile|ilor)|рис\.|рисун(?:ок|ка|ке|ком|ки|ков|кам|ках))"
                         r"\s*(\d+(?:[.\-]\d+)?)", re.IGNORECASE)
_TAB_REF_RE = re.compile(r"\b(?:tab\.|tabel(?:ul|ului|ele|elor)?|табл\.|таблиц(?:а|ы|е|у|ей|ах|ам))"
                         r"\s*(\d+(?:[.\-]\d+)?)", re.IGNORECASE)
_KIND_NAMES = {"fig": ("Figura", "figurilor"), "tab": ("Tabelul", "tabelelor")}
_REF_EXAMPLE = {"ro": {"fig": "vezi figura", "tab": "vezi tabelul"},
                "ru": {"fig": "см. рис.", "tab": "см. табл."}}


def _short(text: str, limit: int = 40) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[:limit - 1] + "…"


def _cited_numbers(text: str) -> set:
    found = set()
    for group in _CITATION_RE.findall(text):
        for part in re.split(r"\s*[,;]\s*", group):
            bounds = [int(x) for x in re.split(r"\s*[\-–]\s*", part) if x]
            if len(bounds) == 2 and 0 < bounds[1] - bounds[0] < 100:
                found.update(range(bounds[0], bounds[1] + 1))
            else:
                found.update(bounds)
    return found


def _numbers_list(numbers) -> str:
    items = sorted(numbers)
    shown = ", ".join(f"[{n}]" for n in items[:_MAX_LISTED])
    return shown + (f" și încă {len(items) - _MAX_LISTED}" if len(items) > _MAX_LISTED else "")


def _norm_number(number: str) -> str:
    return number.replace("-", ".")


def _numbering_gaps(numbers) -> list:
    """„1.1, 1.3” -> [("1.1", "1.3")]: perechile între care lipsește un număr sau se repetă.
    La numerotarea pe capitole (1.1, 2.1) fiecare capitol începe de la 1."""
    gaps = []
    prev = None
    for number in numbers:
        parts = [int(x) for x in number.split(".")]
        if prev is None:
            expected_ok = parts[-1] == 1
        elif len(parts) == 2 and len(prev) == 2 and parts[0] != prev[0]:
            expected_ok = parts[1] == 1 and parts[0] > prev[0]
        else:
            expected_ok = len(parts) == len(prev) and parts[:-1] == prev[:-1] \
                and parts[-1] == prev[-1] + 1
        if not expected_ok:
            gaps.append((".".join(map(str, prev)) if prev else "", number))
        prev = parts
    return gaps


def _caption_issues(add, captions, body_text, lang="ro"):
    """Legendele: numerotate la rând și pomenite în text (cerința din metodicile RM:
    fiecare figură și tabel are trimitere înaintea lui)."""
    text = "\n".join(body_text)
    refs = {"fig": {_norm_number(n) for n in _FIG_REF_RE.findall(text)},
            "tab": {_norm_number(n) for n in _TAB_REF_RE.findall(text)}}
    for kind, (title, plural) in _KIND_NAMES.items():
        numbers = [n for k, n in captions if k == kind]
        if not numbers:
            continue
        gaps = _numbering_gaps(numbers)
        if gaps:
            before, after = gaps[0]
            where = f"după {title} {before} vine {title} {after}" if before \
                else f"prima este {title} {after}"
            add(f"{kind}_numbering", f"Numerotarea {plural} nu merge la rând: {where}.")
        missing = [n for n in dict.fromkeys(numbers) if n not in refs[kind]]
        if missing:
            shown = ", ".join(missing[:_MAX_LISTED])
            more = f" și încă {len(missing) - _MAX_LISTED}" if len(missing) > _MAX_LISTED else ""
            add(f"{kind}_not_referenced", f"{title} {shown}{more} nu are trimitere în text "
                                          f"(de exemplu „{_REF_EXAMPLE.get(lang, _REF_EXAMPLE['ro'])[kind]} {missing[0]}”).")


def check_compliance(doc, lang: str = "ro") -> list:
    """Lista problemelor: dicționare {"code": ..., "message": ...}, în ordinea din document.
    lang ("ro" sau "ru") alege doar numele părților cerute; titlurile se recunosc în ambele."""
    issues = []

    def add(code, message):
        issues.append({"code": code, "message": message})

    # corpul în ordine: paragrafe și tabele (cu textul ne-gol al vecinilor)
    items = []
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            para = Paragraph(el, doc)
            items.append(("p", para, _para_full_text(para).strip()))
        elif el.tag == qn("w:tbl"):
            items.append(("tbl", el, ""))

    def next_text(i):
        for kind, _obj, text in items[i + 1:]:
            if kind == "tbl" or text:
                return text
        return ""

    def prev_text(i):
        for kind, _obj, text in reversed(items[:i]):
            if kind == "tbl" or text:
                return text
        return ""

    headings = []          # (index, nivel, text)
    in_bibliography = False
    bib_entries = 0
    body_text = []
    captions = []          # ("fig" | "tab", număr), în ordinea din document
    for i, (kind, obj, text) in enumerate(items):
        if kind == "p" and text and len(text) <= _CAPTION_MAX:
            number = _CAPTION_NUM_RE.match(text)
            if number:
                captions.append(("fig" if CAPTION_FIG_RE.match(text) else "tab",
                                 _norm_number(number.group(1))))
                continue
        if kind == "tbl":
            if not CAPTION_TAB_RE.match(prev_text(i)):
                add("table_no_title", "Tabel fără titlu „Tabelul N …” deasupra "
                                      f"(după „{_short(prev_text(i))}”).")
            continue
        level = heading_level(obj)
        if level:
            headings.append((i, level, text))
            if level == 1:
                in_bibliography = _is_bibliography_heading(text)
            continue
        if _para_has_image(obj) and not CAPTION_FIG_RE.match(next_text(i)):
            add("figure_no_caption", "Figură fără legendă „Figura N …” dedesubt "
                                     f"(după „{_short(prev_text(i))}”).")
        if in_bibliography:
            if text:
                bib_entries += 1
        elif text:
            body_text.append(text)

    # titluri: salt de nivel și secțiuni fără conținut
    prev_level = 0
    for pos, (i, level, text) in enumerate(headings):
        if prev_level and level > prev_level + 1:
            add("heading_skip", f"Titlul „{_short(text)}” e de nivel {level} direct "
                                f"după nivelul {prev_level} (lipsește nivelul {prev_level + 1}).")
        prev_level = level
        following = headings[pos + 1] if pos + 1 < len(headings) else None
        content = [t for k, _o, t in items[i + 1:following[0] if following else len(items)]
                   if k == "tbl" or t]
        if not content and (following is None or following[1] <= level):
            add("empty_section", f"Secțiunea „{_short(text)}” nu are conținut.")

    # bibliografie: surse necitate și trimiteri fără sursă
    cited = _cited_numbers("\n".join(body_text))
    if bib_entries:
        if not cited:
            add("no_citations", f"Bibliografia are {bib_entries} surse, dar textul nu are "
                                "nicio trimitere de forma [1].")
        else:
            missing = set(range(1, bib_entries + 1)) - cited
            if missing:
                add("uncited_sources", f"Surse din bibliografie necitate în text: "
                                       f"{_numbers_list(missing)}.")
            extra = {n for n in cited if n > bib_entries}
            if extra:
                add("citation_without_source", f"Trimiteri fără sursă în bibliografie: "
                                               f"{_numbers_list(extra)}.")

    _caption_issues(add, captions, body_text, lang)

    # părți obligatorii, doar la lucrări cu cel puțin două capitole
    h1_texts = [t.lower() for _i, lvl, t in headings if lvl == 1]
    if len(h1_texts) >= 2:
        for keys, names in _REQUIRED_PARTS:
            if not any(key in t for t in h1_texts for key in keys):
                add("missing_part", f"Lipsește partea „{names.get(lang, names['ro'])}”.")
    return issues
