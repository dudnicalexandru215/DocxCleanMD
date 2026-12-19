"""Verificarea pe internet: bucăți din lucrare căutate exact, între ghilimele.

Căutarea automată merge în Wikipedia (română sau rusă, după limba lucrării):
API-ul ei e gratuit, fără cheie, iar din Wikipedia studenții copiază cel mai
des. Google nu are un API gratuit pentru programe noi (Custom Search e închis
din ianuarie 2026), așa că pentru fiecare bucată raportul are și un link
„Caută în Google”, pe care profesorul îl deschide singur în browser.

Pleacă pe internet doar bucățile alese (câteva propoziții scurte), nu toată
lucrarea, și doar dacă verificarea pe internet e pornită în Reguli.
"""

import json
import re
import urllib.error
import urllib.parse
import urllib.request

from ..clean.rm_standard import _is_bibliography_heading
from ..core.config import __version__, log

MAX_QUERIES = 12          # câte bucăți se caută într-o lucrare
PHRASE_WORDS = 8          # cuvinte într-o bucată căutată
MIN_SENTENCE_WORDS = 12   # propozițiile mai scurte sunt prea des la fel în multe texte
TIMEOUT = 10
API = "https://{lang}.wikipedia.org/w/api.php"
PAGE = "https://{lang}.wikipedia.org/wiki/{title}"
GOOGLE = "https://www.google.com/search?q={query}"
# Wikimedia cere un User-Agent cu numele programului și o adresă de contact
USER_AGENT = f"DocxCleanMD/{__version__} (https://github.com/dudnicalexandru215/DocxCleanMD)"
_SENTENCE_RE = re.compile(r"[^.!?…]+[.!?…]?")
_WORD_RE = re.compile(r"\S+")


def samples(paragraphs) -> list:
    """Bucățile de căutat: din propozițiile lungi ale textului (fără titluri, cod și
    bibliografie), răspândite prin toată lucrarea.
    paragraphs: [{"text", "level", "code"}] în ordinea din raport.
    Întoarce [{"para", "start", "end", "phrase"}]."""
    found = []
    in_bibliography = False
    for idx, p in enumerate(paragraphs):
        if p.get("level") == 1:
            in_bibliography = _is_bibliography_heading(p["text"])
        if p.get("level") or p.get("code") or in_bibliography:
            continue
        for s in _SENTENCE_RE.finditer(p["text"]):
            words = list(_WORD_RE.finditer(s.group()))
            if len(words) < MIN_SENTENCE_WORDS:
                continue
            middle = (len(words) - PHRASE_WORDS) // 2      # mijlocul: începutul e des o formulă comună
            first, last = words[middle], words[middle + PHRASE_WORDS - 1]
            start, end = s.start() + first.start(), s.start() + last.end()
            phrase = p["text"][start:end].strip(" ,;:()\"„”«»")
            found.append({"para": idx, "start": start, "end": end, "phrase": phrase})
    if len(found) <= MAX_QUERIES:
        return found
    step = len(found) / MAX_QUERIES
    return [found[int(i * step)] for i in range(MAX_QUERIES)]


def google_link(phrase: str) -> str:
    return GOOGLE.format(query=urllib.parse.quote(f'"{phrase}"'))


def page_link(lang: str, title: str) -> str:
    return PAGE.format(lang=lang, title=urllib.parse.quote(title.replace(" ", "_")))


def search_wikipedia(phrase: str, lang: str = "ro") -> str:
    """Titlul articolului care conține exact bucata, sau „” dacă nu e niciunul."""
    query = urllib.parse.urlencode({"action": "query", "list": "search", "format": "json",
                                    "srsearch": f'"{phrase}"', "srlimit": 1, "srprop": ""})
    request = urllib.request.Request(API.format(lang=lang) + "?" + query,
                                     headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(request, timeout=TIMEOUT) as r:
        hits = json.load(r).get("query", {}).get("search", [])
    return hits[0]["title"] if hits else ""


def check_online(paragraphs, lang: str = "ro") -> dict:
    """{"checked": n, "found": [...], "samples": [...], "error": ""}; fiecare bucată are
    și "title" și "url" dacă s-a găsit în Wikipedia. Fără internet: error, fără excepție."""
    items = samples(paragraphs)
    error = ""
    for item in items:
        item["google"] = google_link(item["phrase"])
        if error:
            continue
        try:
            title = search_wikipedia(item["phrase"], lang)
        except (urllib.error.URLError, OSError, ValueError) as exc:
            log.warning("Căutarea în Wikipedia a eșuat", exc_info=True)
            error = f"Wikipedia nu răspunde ({exc}); bucățile se pot căuta manual în Google."
            continue
        if title:
            item["title"], item["url"] = title, page_link(lang, title)
    return result_from(items, lang, error)


def result_from(items, lang: str, error: str = "") -> dict:
    """Rezultatul în forma din raport; pe telefon căutarea o face pagina (fetch),
    iar aici se aduce doar la aceeași formă."""
    clean = []
    for item in items:
        entry = {"para": int(item["para"]), "start": int(item["start"]), "end": int(item["end"]),
                 "phrase": str(item["phrase"]), "google": google_link(str(item["phrase"]))}
        if item.get("title"):
            entry["title"] = str(item["title"])
            entry["url"] = page_link(lang, entry["title"])
        clean.append(entry)
    return {"checked": len(clean), "found": [i for i in clean if i.get("title")],
            "samples": clean, "error": str(error or "")}


def marks_for(report: dict, web: dict) -> int:
    """Pune în raport semnele pentru bucățile găsite în Wikipedia; întoarce câte."""
    added = 0
    for item in web.get("found", []):
        if 0 <= item["para"] < len(report["paragraphs"]):
            report["paragraphs"][item["para"]]["marks"].append({
                "start": item["start"], "end": item["end"], "kind": "copy",
                "message": f"bucată găsită exact în Wikipedia: „{item['title']}”"})
            report["paragraphs"][item["para"]]["marks"].sort(key=lambda m: (m["start"], m["end"]))
            added += 1
    return added


def summary_lines(web) -> list:
    if not web:
        return []
    lines = [f"Am căutat {web['checked']} bucăți din lucrare în Wikipedia; "
             f"găsite: {len(web['found'])}."]
    if web.get("error"):
        lines.append(web["error"])
    lines += [f"„{i['phrase']}” → {i['title']} ({i['url']})" for i in web["found"]]
    return lines
