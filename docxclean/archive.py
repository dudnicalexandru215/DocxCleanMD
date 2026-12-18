"""Arhiva lucrărilor: o lucrare nouă se compară cu toate lucrările de până acum.

Arhiva sunt lucrările din dosarele studenților (Grupe) plus folderul „Arhiva”
de lângă Grupe, unde profesorul pune lucrările din anii trecuți. Comparația e
aceeași ca la „Compară lucrările” (secvențe de câte 6 cuvinte), doar că una
față de toate: așa se vede o lucrare predată și anul trecut, de alt student.
Nu caută pe internet.
"""

import os

from .compare import _doc_words, _shingles
from .config import log
from .groups import documents, list_groups, list_students, student_dir

ARCHIVE_DIR = "Arhiva"
MAX_MATCHES = 10         # câte lucrări asemănătoare se arată
MIN_SHARE = 5            # % sub care asemănarea nu se arată (ca MIN_SHOWN din compare.py)
HIGH_SHARE = 30          # % de la care lucrarea se marchează (ca HIGH_SHARE din compare.py)
COMMON_MIN_DOCS = 4      # de la atâtea lucrări în arhivă se scot secvențele comune tuturor
_cache = {}              # (cale, mtime) -> secvențele lucrării


def archive_dir(groups_root: str) -> str:
    """Folderul „Arhiva” stă lângă „Grupe”, în Documente\\DocxClean MD."""
    return os.path.join(os.path.dirname(groups_root), ARCHIVE_DIR)


def archive_paths(groups_root: str, skip_folder: str = "") -> list:
    """Toate lucrările arhivei; skip_folder (dosarul studentului verificat) nu intră:
    versiunile lui anterioare nu sunt copiere."""
    skip = os.path.normcase(os.path.realpath(skip_folder)) if skip_folder else ""
    paths = documents(archive_dir(groups_root))
    for group in list_groups(groups_root):
        for student in list_students(groups_root, group):
            folder = student_dir(groups_root, group, student)
            if skip and os.path.normcase(os.path.realpath(folder)) == skip:
                continue
            paths += documents(folder)
    return paths


def _keys(path: str) -> set:
    """Secvențele unei lucrări, ținute minte cât fișierul nu se schimbă."""
    stamp = (os.path.normcase(os.path.abspath(path)), os.path.getmtime(path))
    if stamp not in _cache:
        _paragraphs, words = _doc_words(path)
        _cache[stamp] = set(_shingles(words))
    return _cache[stamp]


def compare_with_archive(path: str, others) -> dict:
    """{"matches": [{"path", "share"}], "total": %, "checked": n, "errors": [(cale, mesaj)]}.
    share: ce parte din lucrare se regăsește în lucrarea din arhivă;
    total: ce parte din lucrare apare în cel puțin o lucrare din arhivă."""
    own = os.path.normcase(os.path.abspath(path))
    work = _keys(path)
    archive, errors = [], []
    for other in others:
        if os.path.normcase(os.path.abspath(other)) == own:
            continue
        try:
            archive.append((other, _keys(other)))
        except (ValueError, OSError) as exc:
            log.warning("Lucrarea din arhivă nu s-a citit: %s", other, exc_info=True)
            errors.append((other, str(exc)))
    # foaia de titlu, enunțul temei: ce apare în jumătate din arhivă nu e copiere
    common = set()
    if len(archive) >= COMMON_MIN_DOCS:
        seen = {}
        for _path, keys in archive:
            for key in keys & work:
                seen[key] = seen.get(key, 0) + 1
        limit = max(3, len(archive) / 2)
        common = {key for key, n in seen.items() if n >= limit}
    mine = work - common
    found = set()
    matches = []
    for other, keys in archive:
        shared = mine & keys
        found |= shared
        share = round(100 * len(shared) / len(mine)) if mine else 0
        if share >= MIN_SHARE:
            matches.append({"path": other, "share": share})
    matches.sort(key=lambda m: -m["share"])
    return {"matches": matches[:MAX_MATCHES],
            "total": round(100 * len(found) / len(mine)) if mine else 0,
            "checked": len(archive), "errors": errors}


def archive_summary(path: str, groups_root: str, skip_folder: str = ""):
    """Rezultatul pentru raport și pentru folderul studentului, cu numele relative
    („AA-0123/Ion Popescu/referat.docx”); None dacă arhiva e goală."""
    others = archive_paths(groups_root, skip_folder)
    if not others:
        return None
    result = compare_with_archive(path, others)
    base = os.path.dirname(groups_root)

    def name(p):
        rel = os.path.relpath(p, base)
        top, _sep, rest = rel.partition(os.sep)
        return (rest if top != ARCHIVE_DIR else rel).replace(os.sep, "/")

    return {"total": result["total"], "checked": result["checked"],
            "matches": [{"name": name(m["path"]), "share": m["share"]} for m in result["matches"]]}


def summary_lines(summary) -> list:
    """Rândurile pentru panoul de detalii: totalul și cele mai asemănătoare lucrări."""
    if not summary:
        return []
    if not summary["matches"]:
        return [f"Nicio asemănare peste {MIN_SHARE}% cu cele {summary['checked']} lucrări din arhivă."]
    lines = [f"{summary['total']}% din lucrare apare în arhivă ({summary['checked']} lucrări)."]
    lines += [f"{m['share']}%: {m['name']}" for m in summary["matches"][:5]]
    return lines
