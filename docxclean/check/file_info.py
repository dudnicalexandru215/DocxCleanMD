"""Proprietățile fișierului .docx: cine l-a creat, cât s-a lucrat la el, câte salvări.

Word le scrie singur în docProps/core.xml și docProps/app.xml. O lucrare scrisă
de student are de obicei autorul lui, zeci de minute de editare și mai multe
revizii; o lucrare primită gata sau copiată dintr-un fișier străin are alt autor,
0 minute și o singură revizie. Sunt semne de verificat, nu dovezi: autorul poate
fi numele calculatorului din laborator, iar o lucrare copiată în fișier nou are
și ea puține minute.
"""

import re
import unicodedata

from lxml import etree

from ..core.config import log, parse_part

MIN_EDIT_MINUTES = 10       # sub atât, o lucrare de câteva pagini n-a fost scrisă în fișierul acesta
_APP_PART = "/docProps/app.xml"
_WORD_RE = re.compile(r"[^\W\d_]+")


def _plain(text: str) -> str:
    text = unicodedata.normalize("NFD", str(text or "").lower())
    return "".join(c for c in text if unicodedata.category(c) != "Mn")


def _app_values(doc) -> dict:
    """TotalTime, Application și altele din docProps/app.xml."""
    out = {}
    try:
        part = next(p for p in doc.part.package.iter_parts() if str(p.partname) == _APP_PART)
        root = parse_part(part.blob)
    except (StopIteration, etree.XMLSyntaxError, ValueError):
        return out
    for node in root:
        if isinstance(node.tag, str) and (node.text or "").strip():
            out[node.tag.split("}")[-1]] = node.text.strip()
    return out


def file_info(doc) -> dict:
    """{"author", "last_modified_by", "created", "modified", "revision", "minutes", "application"};
    câmpurile lipsă sunt „” sau None."""
    cp = doc.core_properties
    app = _app_values(doc)
    try:
        minutes = int(app.get("TotalTime", ""))
    except ValueError:
        minutes = None
    try:
        revision = int(cp.revision or 0) or None
    except (TypeError, ValueError):
        revision = None
    return {"author": (cp.author or "").strip(),
            "last_modified_by": (cp.last_modified_by or "").strip(),
            "created": cp.created.strftime("%d.%m.%Y %H:%M") if cp.created else "",
            "modified": cp.modified.strftime("%d.%m.%Y %H:%M") if cp.modified else "",
            "revision": revision, "minutes": minutes,
            "application": app.get("Application", "")}


def same_person(author: str, student: str) -> bool:
    """„Hanganu S.”, „sergiu hanganu” și „Sergiu Hanganu” sunt aceeași persoană:
    ajunge un cuvânt comun de cel puțin 3 litere, fără majuscule și diacritice."""
    a = {w for w in _WORD_RE.findall(_plain(author)) if len(w) >= 3}
    b = {w for w in _WORD_RE.findall(_plain(student)) if len(w) >= 3}
    return bool(a & b)


def warnings(info: dict, student: str = "") -> list:
    """Semnele de verificat, ca propoziții pentru raport."""
    if not info:
        return []
    out = []
    authors = [a for a in (info["author"], info["last_modified_by"]) if a]
    if student and authors and not any(same_person(a, student) for a in authors):
        out.append(f"Autorul din proprietățile fișierului („{', '.join(dict.fromkeys(authors))}”) "
                   f"nu seamănă cu numele studentului ({student}).")
    if info["minutes"] is not None and info["minutes"] < MIN_EDIT_MINUTES:
        out.append(f"Fișierul a fost editat doar {info['minutes']} minute: textul a fost "
                   "probabil lipit dintr-un alt fișier sau document.")
    if info["revision"] == 1:
        out.append("Fișierul are o singură salvare (revizia 1).")
    if info["application"] and "word" not in info["application"].lower():
        out.append(f"Fișierul a fost făcut în „{info['application']}”, nu în Word.")
    return out


def summary_lines(info: dict, student: str = "") -> list:
    """Rândurile pentru raport: proprietățile, apoi semnele de verificat."""
    if not info:
        return []
    parts = []
    if info["author"]:
        parts.append(f"autor: {info['author']}")
    if info["last_modified_by"] and info["last_modified_by"] != info["author"]:
        parts.append(f"ultima modificare: {info['last_modified_by']}")
    if info["created"]:
        parts.append(f"creat: {info['created']}")
    if info["minutes"] is not None:
        parts.append(f"editat: {info['minutes']} min")
    if info["revision"]:
        parts.append(f"revizii: {info['revision']}")
    lines = ["; ".join(parts) + "."] if parts else []
    return lines + warnings(info, student)


def read(doc, is_docx: bool) -> dict:
    """Doar pentru .docx: celelalte formate sunt convertite de noi, proprietățile ar fi ale noastre."""
    if not is_docx:
        return {}
    try:
        return file_info(doc)
    except (AttributeError, ValueError):
        log.warning("Proprietățile fișierului nu s-au citit", exc_info=True)
        return {}
