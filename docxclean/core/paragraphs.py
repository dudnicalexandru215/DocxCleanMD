"""Citirea paragrafelor, comună curățării, verificării și comparării.

Nivelul titlului (stil, outline sau numerotarea „2.1.”), codul (font monospace),
bibliografia, cuprinsul și foaia de titlu. Doar citesc documentul; schimbările
de formatare sunt în clean/rm_standard.py.
"""

import re
import unicodedata

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .config import CODE_FONT_RE, TITLE_PAGE_WORDS
from .xml_utils import _run_has_image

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


def _para_full_text(p) -> str:
    return "".join((t.text or "") for t in p._p.iter(qn("w:t")))


def _is_title_page_text(text: str) -> bool:
    low = text.strip().lower()
    return any(low.startswith(w) for w in TITLE_PAGE_WORDS)


def _norm_heading_key(text: str) -> str:
    """Cheie normalizată pentru compararea titlurilor structurale:
    fără diacritice, minuscule, fără numerotarea inițială și punctuație."""
    dec = unicodedata.normalize("NFKD", text or "")
    folded = "".join(c for c in dec if not unicodedata.combining(c))
    folded = re.sub(r"^\s*\d+(?:\.\d+)*\.?\s+", "", folded.lower())
    return re.sub(r"\s+", " ", folded).strip(" .:—-–")


def _is_bibliography_heading(text: str) -> bool:
    key = _norm_heading_key(text)
    return key.startswith(("bibliografie", "bibliography", "referinte",
                            "lista izvoarelor", "lista literaturii",
                            "список использованных источников", "список литературы"))


def _doc_has_toc(doc) -> bool:
    body = doc.element.body
    for fld in body.iter(qn("w:fldSimple")):
        if "TOC" in (fld.get(qn("w:instr")) or ""):
            return True
    for instr in body.iter(qn("w:instrText")):
        if "TOC" in (instr.text or ""):
            return True
    return False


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
