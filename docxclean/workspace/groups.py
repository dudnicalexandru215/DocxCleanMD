"""Grupe, teme și studenți: fiecare student are folderul lui cu toate lucrările.

Structura e un folder obișnuit, ca să se poată deschide și din Explorer:
    <Grupe>/<grupa>/<student>/<lucrări fără temă>
    <Grupe>/<grupa>/<student>/<tema>/<lucrări la tema aceasta>
Temele se aleg la nivel de grupă (lista din .docxclean-group.json), iar fiecare
student are pentru ele subfoldere. Rezultatele verificării stau în .docxclean.json
din folderul lucrării (al studentului sau al temei), pe nume de fișier,
împreună cu data modificării: dacă fișierul se schimbă, rezultatul nu mai contează.
"""

import json
import os
import re
import shutil
import statistics

from ..core.config import log
from ..core.readers import CHECK_EXTS

CACHE = ".docxclean.json"
GROUP_INFO = ".docxclean-group.json"   # în folderul grupei: limba și dacă e arhivată
GROUP_LANGS = {"ro": "Română", "ru": "Русский"}
STYLE_DIFF = 0.35          # cu cât se poate abate o lucrare de media studentului
_SENT_RE = re.compile(r"[.!?…]+\s+")
_WORD_RE = re.compile(r"\w+", re.UNICODE)
_BAD_NAME = re.compile(r'[<>:"/\\|?*]')
# fișierele scrise de program lângă lucrări (rapoarte, copii curățate), cu _2, _3 la coadă
_OWN_OUTPUT = re.compile(r"(_Verificare|_Curat|_Comparare|^Comparare_grup|^Verificare_rezumat)"
                         r"(_\d+)?$")


def default_root() -> str:
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    return os.path.join(docs if os.path.isdir(docs) else os.path.expanduser("~"),
                        "DocxClean MD", "Grupe")


def safe_name(name: str) -> str:
    name = " ".join(_BAD_NAME.sub(" ", name or "").split()).strip(". ")
    if not name:
        raise ValueError("Scrie un nume.")
    return name[:80]


def _dirs(path):
    try:
        return sorted(d for d in os.listdir(path)
                      if os.path.isdir(os.path.join(path, d)) and not d.startswith("."))
    except FileNotFoundError:
        return []


def list_groups(root: str, archived=False) -> list:
    """Grupele active (archived=False), cele arhivate (True) sau toate (None).
    Grupele arhivate nu stau în lucru, dar lucrările lor rămân în arhiva cu care
    se compară lucrările noi (archive.py): așa se vede o lucrare de anul trecut
    predată din nou."""
    names = _dirs(root)
    if archived is None:
        return names
    return [g for g in names if group_info(root, g).get("archived", False) == archived]


def create_group(root: str, name: str, lang: str = "ro") -> str:
    path = os.path.join(root, safe_name(name))
    os.makedirs(path, exist_ok=True)
    if lang != "ro":
        set_group_lang(root, os.path.basename(path), lang)
    return path


def group_info(root: str, group: str) -> dict:
    """{"lang": "ro" | "ru", "archived": bool, "themes": [nume]}; valorile implicite
    dacă fișierul lipsește."""
    try:
        with open(os.path.join(root, group, GROUP_INFO), encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        data = {}
    if not isinstance(data, dict):
        data = {}
    themes = data.get("themes") if isinstance(data.get("themes"), list) else []
    return {"lang": data.get("lang") if data.get("lang") in GROUP_LANGS else "ro",
            "archived": data.get("archived") is True,
            "themes": [t for t in themes if isinstance(t, str) and t and not _BAD_NAME.search(t)]}


def _set_group_info(root: str, group: str, **changes):
    info = group_info(root, group)
    info.update(changes)
    with open(os.path.join(root, group, GROUP_INFO), "w", encoding="utf-8") as f:
        json.dump(info, f)


def group_lang(root: str, group: str) -> str:
    """Limba grupei: „ro” sau „ru”; „ro” dacă nu s-a ales."""
    return group_info(root, group)["lang"]


def set_group_lang(root: str, group: str, lang: str):
    if lang not in GROUP_LANGS:
        raise ValueError(f"Limbă necunoscută: {lang}")
    _set_group_info(root, group, lang=lang)


def set_archived(root: str, group: str, archived: bool):
    _set_group_info(root, group, archived=bool(archived))


def list_themes(root: str, group: str) -> list:
    """Temele grupei, în ordinea în care s-au adăugat."""
    return group_info(root, group)["themes"]


def add_theme(root: str, group: str, name: str) -> str:
    name = safe_name(name)
    themes = list_themes(root, group)
    if name.lower() in (t.lower() for t in themes):
        raise ValueError(f"Tema „{name}” există deja.")
    _set_group_info(root, group, themes=themes + [name])
    for student in list_students(root, group):   # folderul se vede și în Explorer
        os.makedirs(theme_dir(root, group, student, name), exist_ok=True)
    return name


def remove_theme(root: str, group: str, name: str):
    """Scoate tema din listă doar dacă niciun student nu are lucrări la ea:
    altfel lucrările ar rămâne într-un folder pe care programul nu-l mai arată."""
    if any(documents(theme_dir(root, group, s, name)) for s in list_students(root, group)):
        raise ValueError(f"Tema „{name}” are lucrări: mută-le sau șterge-le întâi.")
    _set_group_info(root, group, themes=[t for t in list_themes(root, group) if t != name])


def theme_dir(root: str, group: str, student: str, theme: str = "") -> str:
    """Folderul lucrărilor studentului la o temă; tema „” = lucrările fără temă."""
    folder = student_dir(root, group, student)
    return os.path.join(folder, theme) if theme else folder


def student_documents(root: str, group: str, student: str) -> dict:
    """{tema: [lucrări, cele mai noi primele]}; „” = fără temă. Temele fără lucrări
    apar și ele, ca profesorul să vadă ce n-a predat studentul."""
    out = {"": documents(student_dir(root, group, student))}
    for theme in list_themes(root, group):
        out[theme] = documents(theme_dir(root, group, student, theme))
    return out


def export_group(root: str, group: str, dest_folder: str) -> str:
    """Copie .zip a grupei (toți studenții și lucrările), de exemplu pentru catedră."""
    base = os.path.join(dest_folder, safe_name(group))
    return shutil.make_archive(base, "zip", root_dir=root, base_dir=group)


def list_students(root: str, group: str) -> list:
    return _dirs(os.path.join(root, group))


def create_student(root: str, group: str, name: str) -> str:
    path = os.path.join(root, group, safe_name(name))
    os.makedirs(path, exist_ok=True)
    for theme in list_themes(root, group):
        os.makedirs(os.path.join(path, theme), exist_ok=True)
    return path


def student_dir(root, group, student) -> str:
    return os.path.join(root, group, student)


def documents(folder: str) -> list:
    """Lucrările studentului, cele mai noi primele. Fișierele noastre
    (_Curat, _Verificare, rapoartele de comparare) nu sunt lucrări separate."""
    out = []
    try:
        names = os.listdir(folder)
    except FileNotFoundError:
        return []
    for name in names:
        path = os.path.join(folder, name)
        stem, ext = os.path.splitext(name)
        if (os.path.isfile(path) and ext.lower() in CHECK_EXTS and not name.startswith("~$")
                and not _OWN_OUTPUT.search(stem)):
            out.append(path)
    return sorted(out, key=os.path.getmtime, reverse=True)


def add_documents(folder: str, paths) -> list:
    """Copiază lucrările în folderul studentului; un nume existent primește _2, _3."""
    os.makedirs(folder, exist_ok=True)
    copied = []
    for src in paths:
        base, ext = os.path.splitext(os.path.basename(src))
        dest = os.path.join(folder, base + ext)
        n = 2
        while os.path.exists(dest):
            if os.path.samefile(src, dest):
                break
            dest = os.path.join(folder, f"{base}_{n}{ext}")
            n += 1
        if not os.path.exists(dest):
            shutil.copy2(src, dest)
        copied.append(dest)
    return copied


# --- rezultate salvate -------------------------------------------------------

def load_results(folder: str) -> dict:
    try:
        with open(os.path.join(folder, CACHE), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_result(folder: str, path: str, report: dict):
    data = load_results(folder)
    data[os.path.basename(path)] = {
        "mtime": os.path.getmtime(path), "verdict_code": report.get("verdict_code", "none"),
        "total": report.get("total", 0), "counts": report.get("counts", {}),
        "html_path": report.get("html_path", ""), "style": report.get("style"),
        "archive": report.get("archive"), "file_warnings": report.get("file_warnings") or [],
        "short": bool(report.get("short"))}
    try:
        with open(os.path.join(folder, CACHE), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
    except OSError:
        log.warning("Nu pot salva rezultatele în %s", folder, exc_info=True)


def result_for(folder: str, path: str):
    """Rezultatul salvat, doar dacă fișierul nu s-a schimbat de atunci."""
    item = load_results(folder).get(os.path.basename(path))
    if not item or abs(item.get("mtime", 0) - os.path.getmtime(path)) >= 1:
        return None
    # fișierul de rezultate stă în folderul studentului și îl poate scrie oricine:
    # raportul se deschide doar dacă e un .html din același folder
    report = str(item.get("html_path") or "")
    inside = os.path.normcase(os.path.dirname(os.path.realpath(report))) == \
        os.path.normcase(os.path.realpath(folder))
    if not (report.lower().endswith(".html") and inside):
        item["html_path"] = ""
    return item


# --- stilul scrisului ------------------------------------------------------------

def style_metrics(text: str) -> dict:
    """Trei măsuri simple ale stilului: lungimea propozițiilor, a cuvintelor și
    câte cuvinte diferite folosește autorul (la primele 1500 de cuvinte)."""
    words = _WORD_RE.findall(text)
    if len(words) < 150:
        return {}
    sentences = [s for s in _SENT_RE.split(text) if _WORD_RE.search(s)]
    sample = [w.lower() for w in words[:1500]]
    return {"sentence": len(words) / max(1, len(sentences)),
            "word": sum(len(w) for w in words) / len(words),
            "variety": len(set(sample)) / len(sample)}


def style_outliers(metrics_by_path: dict) -> set:
    """Lucrările care diferă mult de celelalte ale aceluiași student
    (cel puțin două măsuri cu peste 35% față de mediana celorlalte)."""
    usable = {p: m for p, m in metrics_by_path.items() if m}
    if len(usable) < 3:
        return set()
    out = set()
    for path, m in usable.items():
        others = [o for p, o in usable.items() if p != path]
        far = 0
        for key in ("sentence", "word", "variety"):
            mid = statistics.median(o[key] for o in others)
            if mid and abs(m[key] - mid) / mid > STYLE_DIFF:
                far += 1
        if far >= 2:
            out.add(path)
    return out


def latest_per_student(root: str, group: str, theme=None) -> dict:
    """Cea mai nouă lucrare a fiecărui student (pentru matricea grupei).
    theme=None: dintre toate lucrările; „”: dintre cele fără temă; un nume: la tema aceea
    (la aceeași temă compararea are cel mai mult sens: toți scriu despre același lucru)."""
    out = {}
    for student in list_students(root, group):
        if theme is None:
            docs = sorted((p for paths in student_documents(root, group, student).values()
                           for p in paths), key=os.path.getmtime, reverse=True)
        else:
            docs = documents(theme_dir(root, group, student, theme))
        if docs:
            out[student] = docs[0]
    return out


def matrix(pairs, students: dict) -> dict:
    """Din rezultatul compare_group: {(student_a, student_b): procent comun}."""
    by_path = {os.path.normcase(path): name for name, path in students.items()}
    out = {}
    for pair in pairs:
        a = by_path.get(os.path.normcase(pair["a"]["path"]))
        b = by_path.get(os.path.normcase(pair["b"]["path"]))
        if a and b:
            out[(a, b)] = out[(b, a)] = pair["share"]
    return out
