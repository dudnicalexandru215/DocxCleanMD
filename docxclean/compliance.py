"""Verificarea conformității cu standardul RM după curățare.

Aici ajung problemele pe care programul nu le poate repara singur, pentru că
ține de conținut: o figură fără legendă, o sursă necitată, o secțiune goală.
Lista se arată utilizatorului ca „de verificat manual”; documentul nu se schimbă.
"""

import re

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .config import CAPTION_FIG_RE, CAPTION_TAB_RE
from .rm_standard import _is_bibliography_heading, _para_full_text, heading_level
from .xml_utils import _para_has_image

# trimiteri bibliografice în text: [3], [1, 4], [2-5], [2–5]
_CITATION_RE = re.compile(r"\[(\d+(?:\s*[,;\-–]\s*\d+)*)\]")
_MAX_LISTED = 8        # câte numere de surse se enumeră într-un mesaj
# părțile obligatorii ale unui raport; se cer doar la documente cu capitole
_REQUIRED_PARTS = (("introducere", "Introducere"), ("concluz", "Concluzii"),
                   ("bibliograf", "Bibliografie"))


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


def check_compliance(doc) -> list:
    """Lista problemelor: dicționare {"code": ..., "message": ...}, în ordinea din document."""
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
    for i, (kind, obj, text) in enumerate(items):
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

    # părți obligatorii, doar la lucrări cu cel puțin două capitole
    h1_texts = [t.lower() for _i, lvl, t in headings if lvl == 1]
    if len(h1_texts) >= 2:
        for key, name in _REQUIRED_PARTS:
            if not any(key in t for t in h1_texts):
                add("missing_part", f"Lipsește partea „{name}”.")
    return issues
