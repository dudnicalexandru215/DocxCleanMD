"""Mistake-Finder: arată unde sunt greșelile și urmele AI, fără să schimbe textul.

Gândit pentru profesor sau pentru verificarea înainte de predare. Rezultatul are
două forme:
  - un raport HTML care arată ca pagina documentului, cu locurile marcate pe culori
    și o listă numerotată a problemelor;
  - o copie .docx cu aceleași locuri evidențiate și comentarii Word pe margine.

Nu e un antiplagiat: nu compară textul cu internetul sau cu alte lucrări. Arată
doar semnele lăsate de copiere în document (font, culoare sau fundal diferit de
restul textului, linkuri cu urme de chat).
"""

import copy
import html
import os
import re
from collections import Counter
from datetime import datetime

from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from ..clean.compliance import check_compliance
from ..clean.rm_standard import _para_is_code, heading_level
from ..core.config import CAPTION_FIG_RE, CAPTION_TAB_RE, __version__
from ..core.homoglyphs import mixed_words
from ..core.text_clean import _AI_TOKENS_RE, AI_CITATION_RES, RE_MD_HASHES
from .ai_traces import (
    _AI_CAT_LABELS_RO,
    AI_PHRASE_PATTERNS,
    CHAT_RESIDUE_PATTERNS,
    _ai_char_category,
    _hidden_run_reason,
    scan_ai_traces_doc,
)
from .spelling import Checker

# tip -> (denumire, culoarea în HTML, culoarea de evidențiere în Word)
KINDS = {
    "ai": ("Urmă AI", "#c0392b", WD_COLOR_INDEX.PINK),
    "ai_style": ("Stil tipic AI", "#a35a00", WD_COLOR_INDEX.YELLOW),
    "copy": ("Semn de copiere", "#0f7c7a", WD_COLOR_INDEX.TURQUOISE),
    "typo": ("Greșeală de scriere", "#2a5fbf", WD_COLOR_INDEX.BRIGHT_GREEN),
}
# fiecare tip are și altă linie, ca semnele să se deosebească și fără culori
# (daltonism, raport tipărit alb-negru)
UNDERLINES = {"ai": "solid", "ai_style": "dashed", "copy": "double", "typo": "dotted"}
COMMENT_AUTHOR = "DocxClean MD"
NOT_PLAGIARISM_NOTE = ("Verificarea nu compară toată lucrarea cu internetul (doar câteva "
                       "bucăți cu Wikipedia, dacă e pornit în Reguli) și nici cu alte lucrări "
                       "(lucrările unei grupe se compară cu butonul „Compară lucrările”). "
                       "„Semn de copiere” înseamnă doar că o bucată de text arată altfel "
                       "decât restul (font, culoare, fundal), cum rămâne după copy-paste.")

# cuvinte fără diacritice care nu există altfel în română: se pot semnala fără risc
_NO_DIACRITICS = {
    "si": "și", "insa": "însă", "intre": "între", "dupa": "după", "pana": "până",
    "cand": "când", "catre": "către", "fara": "fără", "inca": "încă", "totusi": "totuși",
    "desi": "deși", "intrucat": "întrucât", "astazi": "astăzi", "niciodata": "niciodată",
    "intotdeauna": "întotdeauna",
}
_NO_DIACRITICS_RE = re.compile(r"\b(" + "|".join(_NO_DIACRITICS) + r")\b", re.IGNORECASE)

_TYPO_RULES = [
    (re.compile(r"[şţŞŢ]"), "literă cu sedilă (ş ţ); corect: ș ț cu virgulă"),
    (re.compile(r"(?<=\S) {2,}(?=\S)"), "spații duble"),
    (re.compile(r"(?<=\w) +[,.;:!?](?![.\d])"), "spațiu înainte de semnul de punctuație"),
    (re.compile(r"\b(\w{2,})\s+\1\b", re.IGNORECASE), "cuvânt repetat"),
]
_STRAIGHT_QUOTES_RE = re.compile(r'"[^"\n]{1,200}"')
_STRAIGHT_QUOTES_MSG = {"ro": "ghilimele drepte; în română se scrie „…”",
                        "ru": "ghilimele drepte; în rusă se scrie «…»"}
_EM_DASH_RE = re.compile("\u2014")
LANGS = ("ro", "ru")          # limba lucrării: din grupă sau, fără grupă, după alfabet
_CYRILLIC_RE = re.compile(r"[а-яёА-ЯЁ]")
_LATIN_RE = re.compile(r"[a-zăâîșțA-ZĂÂÎȘȚ]")
# virgula lipită de cuvântul următor, cu literele limbii
_COMMA_NO_SPACE = {
    "ro": re.compile(r"(?<=[a-zăâîșț])[,;](?=[A-Za-zĂÂÎȘȚăâîșț])"),
    "ru": re.compile(r"(?<=[а-яё])[,;](?=[а-яёА-ЯЁ])"),
}
# citatele: text între ghilimele („…”, "…", «…») de cel puțin QUOTE_MIN_WORDS cuvinte
_QUOTE_RE = re.compile(r'„([^”\n]{20,})”|"([^"\n]{20,})"|«([^»\n]{20,})»')
QUOTE_MIN_WORDS = 8
QUOTE_SOURCE_GAP = 80       # caractere după ghilimele în care trebuie să apară trimiterea
# [3], [3, p. 12] sau (Popescu, 2020)
_SOURCE_RE = re.compile(r"\[\d+[^\]]{0,20}\]|\([^()]{0,60}\b(?:1[5-9]|20)\d{2}\b[^()]{0,20}\)")
# marcaje Markdown copiate din chat: „## Titlu”, „**bold**”
_MARKDOWN_RES = [
    RE_MD_HASHES,
    re.compile(r"\*\*[^*\n]+\*\*"),                 # **bold**
    re.compile(r"(?<![*\w])\*[^*\s][^*\n]*\*(?![*\w])"),  # *italic*
    re.compile(r"^\s*\*(?= )"),                       # „* punct de listă”
    re.compile(r"^\s*-{3,}\s*$"),                     # linia „---”
]
_AI_URL_RE = re.compile(_AI_TOKENS_RE, re.IGNORECASE)
_MIN_COPY_CHARS = 15        # bucăți mai scurte cu alt font sunt de obicei termeni sau cod
_VISIBLE_NBSP = " "    # NBSP e folosit și corect (înainte de unități), nu se semnalează


# ---------------------------------------------------------------------------
# textul paragrafelor, cu poziția fiecărui run
# ---------------------------------------------------------------------------

def _run_text(r_el) -> str:
    parts = []
    for el in r_el:
        if el.tag == qn("w:t"):
            parts.append(el.text or "")
        elif el.tag == qn("w:tab"):
            parts.append("\t")
        elif el.tag in (qn("w:br"), qn("w:cr")):
            parts.append("\n")
    return "".join(parts)


def _runs_with_offsets(p_el):
    """[(run, început, sfârșit)] pentru run-urile vizibile (fără textul șters în revizii)."""
    out, pos = [], 0
    for r in p_el.iter(qn("w:r")):
        if any(a.tag == qn("w:del") for a in r.iterancestors()):
            continue
        text = _run_text(r)
        out.append((r, pos, pos + len(text)))
        pos += len(text)
    return out


def _body_paragraphs(doc):
    """Paragrafele corpului în ordinea din document, inclusiv cele din tabele."""
    for el in doc.element.body.iter(qn("w:p")):
        in_table = any(a.tag == qn("w:tbl") for a in el.iterancestors())
        yield Paragraph(el, doc._body), in_table


# ---------------------------------------------------------------------------
# căutarea problemelor
# ---------------------------------------------------------------------------

def detect_lang(texts) -> str:
    """„ru” dacă textul are mai multe litere chirilice decât latine, altfel „ro”."""
    text = "\n".join(texts)
    return "ru" if len(_CYRILLIC_RE.findall(text)) > len(_LATIN_RE.findall(text)) else "ro"


def _text_marks(text: str, is_code: bool = False, lang: str = "ro") -> list:
    marks = []

    def add(m, kind, message):
        marks.append({"start": m.start(), "end": m.end(), "kind": kind, "message": message})

    for idx, ch in enumerate(text):
        if ch == _VISIBLE_NBSP:
            continue
        cat = _ai_char_category(ch)
        if cat:
            label = _AI_CAT_LABELS_RO.get(cat, cat)
            marks.append({"start": idx, "end": idx + 1, "kind": "ai",
                          "message": f"caracter invizibil U+{ord(ch):04X}: {label}"})
    for _name, rx in AI_CITATION_RES:
        for m in rx.finditer(text):
            add(m, "ai", "marcaj de citare lăsat de ChatGPT")
    if is_code:   # în cod, spațiile, ghilimelele și caracterele sunt intenționate
        return marks
    for rx in _MARKDOWN_RES:
        for m in rx.finditer(text):
            add(m, "ai", "marcaj Markdown rămas din chat (## sau **)")
    for label, rx in CHAT_RESIDUE_PATTERNS:
        for m in rx.finditer(text):
            add(m, "ai", f"rest din conversația cu AI: {label}")
    for label, rx in AI_PHRASE_PATTERNS:
        for m in rx.finditer(text):
            add(m, "ai_style", f"formulă tipică textului generat: {label}")
    if lang == "ro":   # în rusă linia lungă (—) e semnul corect
        for m in _EM_DASH_RE.finditer(text):
            add(m, "ai_style", "linie lungă (—), frecventă în textul generat; în română se folosește „–”")
    for rx, message in _TYPO_RULES:
        for m in rx.finditer(text):
            add(m, "typo", message)
    for m in _COMMA_NO_SPACE[lang].finditer(text):
        add(m, "typo", "lipsește spațiul după virgulă")
    for m in _STRAIGHT_QUOTES_RE.finditer(text):
        add(m, "typo", _STRAIGHT_QUOTES_MSG[lang])
    if lang != "ro":
        return marks
    for m in _NO_DIACRITICS_RE.finditer(text):
        word = m.group(1)
        right = _NO_DIACRITICS[word.lower()]
        if word[0].isupper():
            right = right[0].upper() + right[1:]
        add(m, "typo", f"fără diacritice: „{right}”")
    return marks


_HIDDEN_MESSAGES = {
    "vanish": "text ascuns (opțiunea „Ascuns” din Word): nu se vede, dar contează la cuvinte și la comparare",
    "white_text": "text alb pe fundal alb: nu se vede la citire",
    "tiny_font": "text cu font de cel mult 2 pt: nu se vede la citire",
}


def _hidden_marks(runs) -> list:
    """Run-urile care nu se văd: alt truc contra verificării (umflă textul sau ascunde cuvinte)."""
    out = []
    for r, start, end in runs:
        reason = _hidden_run_reason(r) if end > start else None
        if reason:
            out.append({"start": start, "end": end, "kind": "copy", "message": _HIDDEN_MESSAGES[reason]})
    return out


def _homoglyph_marks(text: str) -> list:
    return [{"start": s, "end": e, "kind": "copy", "message": msg} for s, e, msg in mixed_words(text)]


def _has_source(text: str, m) -> bool:
    quoted = next(g for g in m.groups() if g)
    return bool(_SOURCE_RE.search(text[m.end():m.end() + QUOTE_SOURCE_GAP]) or _SOURCE_RE.search(quoted))


def cited_quote_spans(text: str) -> list:
    """[(început, sfârșit)] citatelor cu trimitere la sursă: la comparare nu sunt copiere,
    ca la „Exclude quotes” din Turnitin."""
    return [(m.start(), m.end()) for m in _QUOTE_RE.finditer(text) if _has_source(text, m)]


def _quote_marks(text: str) -> list:
    """Citatele lungi fără trimitere la sursă imediat după ele."""
    marks = []
    for m in _QUOTE_RE.finditer(text):
        quoted = next(g for g in m.groups() if g)
        if len(quoted.split()) < QUOTE_MIN_WORDS or _has_source(text, m):
            continue
        marks.append({"start": m.start(), "end": m.end(), "kind": "copy",
                      "message": "citat fără trimitere la sursă: adaugă [N] sau (Autor, an) după ghilimele"})
    return marks


def _without_overlap(new: list, marks: list) -> list:
    """Ortografia nu marchează a doua oară un cuvânt deja marcat („fara” fără diacritice)."""
    return [n for n in new if not any(m["start"] < n["end"] and n["start"] < m["end"]
                                      for m in marks)]


def _phrase_marks(text: str, phrases) -> list:
    """Expresiile din lista proprie (pagina „Reguli”), fără să conteze literele mari."""
    marks = []
    low = text.lower()
    for item in phrases or ():
        needle = item["text"].lower()
        start = low.find(needle)
        while start != -1:
            marks.append({"start": start, "end": start + len(needle), "kind": item["kind"],
                          "message": f"expresie din lista ta: „{item['text']}”"})
            start = low.find(needle, start + len(needle))
    return marks


def _dominant(values: Counter):
    return values.most_common(1)[0][0] if values else None


def _run_look(r_el) -> dict:
    rPr = r_el.find(qn("w:rPr"))
    look = {"font": "", "color": "", "shade": ""}
    if rPr is None:
        return look
    fonts = rPr.find(qn("w:rFonts"))
    if fonts is not None:
        look["font"] = fonts.get(qn("w:ascii")) or fonts.get(qn("w:hAnsi")) or ""
    color = rPr.find(qn("w:color"))
    if color is not None:
        value = (color.get(qn("w:val")) or "").upper()
        look["color"] = "" if value in ("", "AUTO", "000000") else value
    shd = rPr.find(qn("w:shd"))
    fill = (shd.get(qn("w:fill")) or "").upper() if shd is not None else ""
    highlight = rPr.find(qn("w:highlight"))
    if fill not in ("", "AUTO", "FFFFFF"):
        look["shade"] = fill
    elif highlight is not None and highlight.get(qn("w:val")) not in (None, "none"):
        look["shade"] = highlight.get(qn("w:val"))
    return look


def _copy_marks(paragraphs) -> dict:
    """Run-uri care arată altfel decât restul textului: {indice paragraf: [semne]}."""
    def ordinary(item):
        # titlurile, codul, tabelele și legendele au de obicei alt aspect intenționat
        return not (item["level"] or item["code"] or item["table"]
                    or CAPTION_FIG_RE.match(item["text"]) or CAPTION_TAB_RE.match(item["text"]))

    fonts, colors = Counter(), Counter()
    for item in paragraphs:
        if not ordinary(item):
            continue
        for r, start, end in item["runs"]:
            look = _run_look(r)
            fonts[look["font"]] += end - start
            colors[look["color"]] += end - start
    main_font, main_color = _dominant(fonts), _dominant(colors)

    found = {}
    for item in paragraphs:
        if not ordinary(item):
            continue
        for r, start, end in item["runs"]:
            if end - start < _MIN_COPY_CHARS or not item["text"][start:end].strip():
                continue
            look = _run_look(r)
            reasons = []
            if look["shade"]:
                reasons.append("fundal colorat sub text")
            if look["font"] and main_font is not None and look["font"] != main_font:
                reasons.append(f"alt font ({look['font']}) decât restul textului")
            if look["color"] and look["color"] != main_color:
                reasons.append(f"altă culoare a textului (#{look['color']})")
            if reasons:
                found.setdefault(item["index"], []).append({
                    "start": start, "end": end, "kind": "copy",
                    "message": "posibil text lipit: " + ", ".join(reasons)})
    return found


def _link_marks(doc, p_el, runs) -> list:
    marks = []
    for link in p_el.iter(qn("w:hyperlink")):
        rid = link.get(qn("r:id"))
        rel = doc.part.rels.get(rid) if rid else None
        url = rel.target_ref if rel is not None and rel.is_external else ""
        if not _AI_URL_RE.search(url):
            continue
        inside = [(s, e) for r, s, e in runs if link in r.iterancestors()]
        if inside:
            marks.append({"start": inside[0][0], "end": inside[-1][1], "kind": "ai",
                          "message": "link copiat dintr-un chat AI (are urmă de tip utm_source)"})
    return marks


def _merge(marks: list) -> list:
    """Semnele identice și lipite (de ex. trei caractere invizibile la rând) devin unul."""
    marks.sort(key=lambda m: (m["start"], m["end"]))
    merged = []
    for m in marks:
        last = merged[-1] if merged else None
        if last and last["kind"] == m["kind"] and last["message"] == m["message"] \
                and m["start"] <= last["end"]:
            last["end"] = max(last["end"], m["end"])
        else:
            merged.append(dict(m))
    return merged


def _layout(doc) -> list:
    """Blocurile corpului pentru desen: ("p", i) sau ("table", [[[i, ...], ...], ...]).
    Numerele i sunt pozițiile paragrafelor în ordinea lui _body_paragraphs."""
    keep = list(doc.element.body.iter(qn("w:p")))   # id() rămâne valid cât trăiesc proxy-urile
    order = {id(el): i for i, el in enumerate(keep)}
    blocks = []
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            blocks.append(("p", order[id(el)]))
        elif el.tag == qn("w:tbl"):
            rows = [[[order[id(p)] for p in tc.iter(qn("w:p"))] for tc in tr.findall(qn("w:tc"))]
                    for tr in el.findall(qn("w:tr"))]
            blocks.append(("table", rows))
    del keep
    return blocks


def find_mistakes(doc, kinds=None, fingerprint=True, phrases=None, spelling=True,
                  lang=None, words=(), min_words=0) -> dict:
    """Raportul Mistake-Finder pentru un document deschis. Documentul nu se schimbă.
    kinds: tipurile de semne căutate (din Setări, fila „Verificare”); implicit toate.
    fingerprint=False pentru documente făcute de noi din .pdf, .txt etc.: amprenta
    .docx-ului ar descrie conversia, nu lucrarea.
    phrases: expresiile proprii [{"text", "kind"}] din pagina „Reguli”.
    lang: „ro” sau „ru” (limba grupei); None = după alfabetul textului."""
    wanted = set(KINDS) if kinds is None else set(kinds) & set(KINDS)
    paragraphs = []
    for index, (para, in_table) in enumerate(_body_paragraphs(doc)):
        runs = _runs_with_offsets(para._p)
        text = "".join(_run_text(r) for r, _s, _e in runs)
        paragraphs.append({"index": index, "para": para, "runs": runs, "text": text,
                           "level": heading_level(para) if text.strip() else 0,
                           "table": in_table, "code": _para_is_code(para)})
    if lang not in LANGS:
        lang = detect_lang(p["text"] for p in paragraphs)
    copies = _copy_marks(paragraphs)
    # ortografia face parte din „Greșeală de scriere”, dar se poate opri separat
    # (de exemplu pentru lucrări în engleză)
    speller = Checker(lang, words=words or ()) if spelling and "typo" in wanted else None

    number = 0
    counts = Counter()
    out = []
    for item in paragraphs:
        marks = _text_marks(item["text"], item["code"], lang) + copies.get(item["index"], []) \
            + _link_marks(doc, item["para"]._p, item["runs"]) + _hidden_marks(item["runs"])
        if not item["code"]:
            marks += _phrase_marks(item["text"], phrases) + _homoglyph_marks(item["text"])
            if not item["level"]:
                marks += _quote_marks(item["text"])
            if speller is not None:
                marks += _without_overlap(speller.marks(item["text"]), marks)
        marks = _merge([m for m in marks if m["kind"] in wanted])
        for m in marks:
            number += 1
            m["n"] = number
            counts[m["kind"]] += 1
        out.append({"text": item["text"], "level": item["level"], "table": item["table"],
                    "marks": marks})

    scan = scan_ai_traces_doc(doc)
    fp = scan.get("generator_fingerprint") or {}
    if not fingerprint:
        fp = {"verdict_code": "na", "verdict_ro": "se verifică doar la fișierele .docx"}
    notes = [i["message"] for i in check_compliance(doc, lang)]
    count = scan.get("words", 0)
    if min_words and count < min_words:
        # amprenta din metadate rămâne valabilă; semnele de stil și comparația, mai puțin
        notes.insert(0, f"Text scurt: {count} cuvinte (sub {min_words}). Semnele de stil, "
                        "ortografia și comparațiile sunt mai puțin sigure pe atât de puțin text.")
    return {
        "kinds": [k for k in KINDS if k in wanted],
        "lang": lang,
        # ca rezultatul să se poată repeta: când, cu ce versiune și cu ce setări
        "checked_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "options": {"spelling": bool(speller), "phrases": len(phrases or []),
                    "words": len(words or ())},
        "paragraphs": out,
        "layout": _layout(doc),
        "counts": dict(counts),
        "total": number,
        "verdict_code": fp.get("verdict_code", "none"),
        "verdict_ro": fp.get("verdict_ro", ""),
        "points": fp.get("effective_points", fp.get("overall_points", 0)),
        "words": count,
        "short": bool(min_words and count < min_words),
        "notes": notes,
        "teacher_notes": [],
    }


def renumber(report: dict) -> dict:
    """După ce profesorul ignoră locuri în vizualizator: numerele și totalurile din nou."""
    counts = Counter()
    number = 0
    for p in report["paragraphs"]:
        for m in p["marks"]:
            number += 1
            m["n"] = number
            counts[m["kind"]] += 1
    report["counts"], report["total"] = dict(counts), number
    return report


# ---------------------------------------------------------------------------
# raportul HTML (arată ca pagina documentului)
# ---------------------------------------------------------------------------

_VERDICT_TITLES = {
    "confirmed_programmatic": "Risc ridicat de text generat",
    "likely_programmatic": "Risc ridicat de text generat",
    "suspect_programmatic": "Risc mediu de text generat",
    "weak_fingerprint": "Risc scăzut de text generat",
    "none": "Nicio amprentă de generator",
    "na": "Amprenta generatorului nu s-a verificat",
}

_LANG_NAMES = {"ro": "română", "ru": "rusă"}


def settings_line(report: dict) -> str:
    """„Verificat pe 19.12.2026 14:30 cu DocxClean MD 2.0.0: limba română, ...”."""
    opts = report.get("options") or {}
    kinds = ", ".join(KINDS[k][0].lower() for k in report.get("kinds", KINDS))
    parts = [f"limba {_LANG_NAMES.get(report.get('lang'), 'română')}", f"tipuri: {kinds}",
             "ortografia " + ("pornită" if opts.get("spelling") else "oprită")]
    if opts.get("phrases"):
        parts.append(f"{opts['phrases']} expresii proprii")
    if opts.get("words") and opts.get("spelling"):
        parts.append(f"{opts['words']} cuvinte proprii în ortografie")
    when = report.get("checked_at", "")
    return f"Verificat {('pe ' + when + ' ') if when else ''}cu DocxClean MD {__version__}: " \
        + "; ".join(parts) + "."


def verdict_line(report: dict) -> str:
    """Verdictul într-o propoziție, fără scoruri: „Risc ridicat de text generat,
    12 locuri marcate”. Punctele amprentei rămân doar în detalii."""
    title = _VERDICT_TITLES.get(report.get("verdict_code"), _VERDICT_TITLES["none"])
    total = report.get("total", 0)
    marks = "niciun loc marcat" if not total else (
        "1 loc marcat" if total == 1 else f"{total} {'de ' if total % 100 >= 20 else ''}locuri marcate")
    return f"{title}, {marks}"


_CSS = """
:root { --ink:#1b1f1c; --muted:#535b55; --line:#c9cec9; --bg:#e9ece8; --paper:#fcfcfb; }
* { box-sizing: border-box; }
body { margin:0; background:var(--bg); color:var(--ink); font:15px/1.5 "Segoe UI", system-ui, sans-serif; }
header, .list { max-width: 820px; margin: 0 auto; padding: 24px 16px; }
h1 { font-size: 22px; margin: 0 0 4px; }
.muted { color: var(--muted); }
.verdict { font-size: 18px; font-weight: 700; margin: 12px 0 0; }
.legend { display:flex; flex-wrap:wrap; gap:8px 16px; padding:0; list-style:none; margin:12px 0; }
.legend li { display:flex; align-items:center; gap:6px; }
.legend i { width:14px; height:14px; border-radius:3px; display:inline-block; }
.page { max-width: 820px; margin: 0 auto 24px; background: var(--paper); padding: 72px 64px 72px 96px;
        border: 1px solid var(--line); font: 12pt/1.5 "Times New Roman", Times, serif; }
.page p { margin: 0; text-align: justify; text-indent: 1.25cm; min-height: 1.5em; white-space: pre-wrap; }
.page p.h1 { font-weight: 700; font-size: 14pt; text-indent: 0; margin-top: 12pt; text-align: center; }
.page p.h2, .page p.h3 { font-weight: 700; text-indent: 0; margin-top: 8pt; }
.page table { border-collapse: collapse; margin: 6pt auto; }
.page td { border: 1px solid #555; padding: 2pt 6pt; vertical-align: top; }
.page td p { text-indent: 0; text-align: left; }
mark { background: none; color: inherit; border-bottom: 3px solid; padding: 0; }
.legend i { border-bottom: 3px solid; }
.page sup { font: 700 9px "Segoe UI", sans-serif; margin: 0 1px; }
.inv { font: 700 9px "Segoe UI", sans-serif; padding: 0 2px; border-radius: 2px; color: #fff; }
.list ol { padding-left: 28px; }
.list li { margin: 4px 0; }
.tag { font-size: 12px; font-weight: 600; }
@media (max-width: 600px) { .page { padding: 24px 16px; } .page p { text-align: left; } }
@media print { body { background: #fff; } .page { border: 0; padding: 0; } }
"""


def _kind_style(kind: str) -> str:
    color = KINDS[kind][1]
    return f"border-color:{color};background:{color}1f"


# ordinea în care o culoare acoperă alta când două semne se suprapun
_PRIORITY = {"ai": 0, "typo": 1, "ai_style": 2, "copy": 3}


def _render_text(text: str, marks: list) -> str:
    """Textul paragrafului cu semnele desenate. Semnele se pot suprapune (o greșeală
    într-o bucată lipită): textul se taie la fiecare început și sfârșit de semn, iar
    fiecare bucată ia fundalul „copiere” și sublinierea semnului cel mai important."""
    cuts = sorted({0, len(text)} | {m["start"] for m in marks} | {m["end"] for m in marks})
    ends = {}
    for m in marks:
        ends.setdefault(m["end"], []).append(m)
    out = []
    for a, b in zip(cuts, cuts[1:], strict=False):
        piece = text[a:b]
        active = [m for m in marks if m["start"] <= a and m["end"] >= b]
        if not active:
            out.append(html.escape(piece))
        else:
            top = min(active, key=lambda m: _PRIORITY[m["kind"]])
            style = f"border-color:{KINDS[top['kind']][1]};border-bottom-style:{UNDERLINES[top['kind']]}"
            if any(m["kind"] == "copy" for m in active):
                style += f";background:{KINDS['copy'][1]}26"
            elif top["kind"] != "copy":
                style += f";background:{KINDS[top['kind']][1]}1f"
            if top["message"].startswith("caracter invizibil"):
                body = "".join(f'<span class="inv" style="background:{KINDS["ai"][1]}">'
                               f'U+{ord(c):04X}</span>' for c in piece)
            else:
                body = html.escape(piece)
            title = html.escape("; ".join(m["message"] for m in active))
            out.append(f'<mark style="{style}" title="{title}">{body}</mark>')
        for m in ends.get(b, []):
            out.append(f'<sup style="color:{KINDS[m["kind"]][1]}">{m["n"]}</sup>')
    return "".join(out)


def _render_paragraph(p: dict) -> str:
    cls = f' class="h{min(p["level"], 3)}"' if p["level"] else ""
    return f"<p{cls}>{_render_text(p['text'], p['marks'])}</p>"


def _render_page(report: dict) -> str:
    paras = report["paragraphs"]
    out = []
    for kind, value in report["layout"]:
        if kind == "p":
            out.append(_render_paragraph(paras[value]))
            continue
        rows = []
        for row in value:
            cells = "".join("<td>" + "".join(_render_paragraph(paras[i]) for i in cell) + "</td>"
                            for cell in row)
            rows.append(f"<tr>{cells}</tr>")
        out.append(f"<table>{''.join(rows)}</table>")
    return "\n".join(out)


def _archive_lines(report: dict) -> list:
    """Rândurile despre arhivă (archive.py); importul e aici, pentru că archive
    folosește compare, iar compare folosește modulul acesta."""
    if not report.get("archive"):
        return []
    from ..compare.archive import summary_lines
    return summary_lines(report["archive"])


def add_file_info(report: dict, doc, is_docx: bool, student: str = ""):
    """Proprietățile .docx (autor, minute de editare, revizii) și semnele lor în raport."""
    from .file_info import read, warnings
    report["file_info"] = read(doc, is_docx)
    report["student"] = student
    report["file_warnings"] = warnings(report["file_info"], student)


def add_web_check(report: dict, web: dict):
    """Pune rezultatul căutării pe internet (web_check) în raport, cu semne la bucățile găsite."""
    from .web_check import marks_for
    report["web"] = web
    if web and "copy" in report["kinds"]:
        marks_for(report, web)
        renumber(report)


def _file_lines(report) -> list:
    from .file_info import summary_lines
    return summary_lines(report.get("file_info"), report.get("student", ""))


def _web_lines(report) -> list:
    from .web_check import summary_lines
    return summary_lines(report.get("web"))


def _web_html(report) -> str:
    web = report.get("web")
    if not web:
        return ""
    rows = []
    for item in web["samples"]:
        where = (f'găsit în <a href="{html.escape(item["url"])}">Wikipedia: '
                 f'{html.escape(item["title"])}</a>' if item.get("title") else "nu e în Wikipedia")
        rows.append(f'<li>„{html.escape(item["phrase"])}”: {where}. '
                    f'<a href="{html.escape(item["google"])}">Caută în Google</a></li>')
    error = f'<p class="muted">{html.escape(web["error"])}</p>' if web.get("error") else ""
    return (f"<h2>Internet</h2><p>{html.escape(_web_lines(report)[0])} Bucățile de mai jos se "
            f"pot căuta și în Google, exact, între ghilimele.</p>{error}<ul>{''.join(rows)}</ul>")


def _append_notes(doc, report: dict):
    """La finalul copiei .docx: setările verificării, arhiva și observațiile profesorului."""
    doc.add_paragraph(settings_line(report)).runs[0].italic = True
    for title, lines in (("Proprietățile fișierului", _file_lines(report)),
                         ("Arhiva lucrărilor", _archive_lines(report)),
                         ("Internet", _web_lines(report)),
                         ("Observațiile profesorului", report.get("teacher_notes") or [])):
        if lines:
            doc.add_paragraph(title).runs[0].bold = True
            for line in lines:
                doc.add_paragraph(line)


def render_html(report: dict, title: str) -> str:
    counts = report["counts"]
    legend = "".join(
        f'<li><i style="background:{color}33;border-color:{color};'
        f'border-bottom-style:{UNDERLINES[kind]}"></i>{label}: {counts.get(kind, 0)}</li>'
        for kind, (label, color, _w) in KINDS.items() if kind in report.get("kinds", KINDS))
    items = []
    for p in report["paragraphs"]:
        for m in p["marks"]:
            label, color, _w = KINDS[m["kind"]]
            fragment = p["text"][m["start"]:m["end"]].strip() or "(invizibil)"
            if len(fragment) > 60:
                fragment = fragment[:59] + "…"
            items.append(f'<li><span class="tag" style="color:{color}">{label}</span>: '
                         f'{html.escape(m["message"])} <span class="muted">„{html.escape(fragment)}”'
                         f'</span></li>')
    notes = "".join(f"<li>{html.escape(n)}</li>" for n in report["notes"])
    teacher = "".join(f"<li>{html.escape(n)}</li>" for n in report.get("teacher_notes", []))
    teacher = f"<h2>Observațiile profesorului</h2><ul>{teacher}</ul>" if teacher else ""
    found = "".join(f"<li>{html.escape(line)}</li>" for line in _archive_lines(report))
    found = f"<h2>Arhiva lucrărilor</h2><ul>{found}</ul>" if found else ""
    props = "".join(f"<li>{html.escape(line)}</li>" for line in _file_lines(report))
    found = (f"<h2>Proprietățile fișierului</h2><ul>{props}</ul>" if props else "") + found
    found += _web_html(report)
    return f"""<!DOCTYPE html>
<html lang="ro">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Verificare: {html.escape(title)}</title>
<style>{_CSS}</style>
</head>
<body>
<header>
  <h1>Verificare: {html.escape(title)}</h1>
  <p class="verdict">{html.escape(verdict_line(report))}</p>
  <p class="muted">{report["words"]} cuvinte. Amprenta generatorului: {html.escape(report["verdict_ro"] or "nu s-a găsit")}.</p>
  <p class="muted">{html.escape(settings_line(report))}</p>
  <ul class="legend">{legend}</ul>
  <p class="muted">{html.escape(NOT_PLAGIARISM_NOTE)}</p>
</header>
<main class="page">
{_render_page(report)}
</main>
<section class="list">
  <h2>Lista problemelor ({report["total"]})</h2>
  <ol>{"".join(items) or "<li>Nicio problemă găsită în text.</li>"}</ol>
  <h2>Structura lucrării</h2>
  <ul>{notes or "<li>Nicio problemă de structură.</li>"}</ul>
  {found}
  {teacher}
</section>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# copia .docx cu evidențieri și comentarii
# ---------------------------------------------------------------------------

def _is_simple_run(r_el) -> bool:
    return all(el.tag in (qn("w:rPr"), qn("w:t")) for el in r_el) \
        and len(r_el.findall(qn("w:t"))) == 1


def _split_run(r_el, offset: int):
    """Taie un run simplu în două la poziția dată; ambele păstrează formatarea."""
    t = r_el.find(qn("w:t"))
    text = t.text or ""
    right = copy.deepcopy(r_el)
    t.text = text[:offset]
    rt = right.find(qn("w:t"))
    rt.text = text[offset:]
    for el in (t, rt):
        el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r_el.addnext(right)


def _runs_for_span(p_el, start: int, end: int) -> list:
    for cut in (start, end):
        for r, s, e in _runs_with_offsets(p_el):
            if s < cut < e and _is_simple_run(r):
                _split_run(r, cut - s)
                break
    return [r for r, s, e in _runs_with_offsets(p_el) if s < end and e > start]


def annotate_docx(doc, report: dict) -> int:
    """Evidențiază locurile din raport și pune comentarii Word. Întoarce câte comentarii."""
    added = 0
    paras = [para for para, _t in _body_paragraphs(doc)]
    for para, p in zip(paras, report["paragraphs"], strict=True):
        for m in p["marks"]:
            runs = _runs_for_span(para._p, m["start"], m["end"])
            if not runs:
                continue
            label, _color, highlight = KINDS[m["kind"]]
            run_objs = [Run(r, para) for r in runs]
            for run in run_objs:
                run.font.highlight_color = highlight
            doc.add_comment(run_objs, text=f"{m['n']}. {label}: {m['message']}",
                            author=COMMENT_AUTHOR, initials="DC")
            added += 1
    return added


# ---------------------------------------------------------------------------
# un fișier de pe disc -> raport HTML + copie .docx
# ---------------------------------------------------------------------------

def _free_path(path: str) -> str:
    base, ext = os.path.splitext(path)
    for i in range(1, 100):
        cand = path if i == 1 else f"{base}_{i}{ext}"
        if not os.path.exists(cand):
            return cand
        try:   # un fișier vechi al nostru se poate rescrie, dacă nu e deschis
            with open(cand, "ab"):
                return cand
        except PermissionError:
            continue
    raise PermissionError(f"Nu pot salva {path}: fișierul este deschis în alt program.")


def check_file(src_path: str, kinds=None, out_dir: str = "", phrases=None, archive=None,
               spelling=True, lang=None, web=False, words=(), min_words=0,
               student="") -> dict:
    """Verifică un document și salvează <nume>_Verificare.html și .docx lângă
    el sau în out_dir (folderul pentru rezultate din Setări). archive(cale) dă
    comparația cu arhiva lucrărilor (archive.archive_summary), care intră în raport.
    web=True caută câteva bucăți în Wikipedia (web_check.py). student: numele, pentru
    a-l compara cu autorul din proprietățile fișierului (file_info.py)."""
    from ..core.readers import open_document

    doc = open_document(src_path, text_only=True)
    is_docx = os.path.splitext(src_path)[1].lower() == ".docx"
    report = find_mistakes(doc, kinds, fingerprint=is_docx, phrases=phrases, spelling=spelling,
                           lang=lang, words=words, min_words=min_words)
    add_file_info(report, doc, is_docx, student)
    report["archive"] = archive(src_path) if archive else None
    if web:
        from .web_check import check_online
        add_web_check(report, check_online(report["paragraphs"], report["lang"]))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        base = os.path.join(out_dir, os.path.splitext(os.path.basename(src_path))[0])
    else:
        base = os.path.splitext(src_path)[0]
    title = os.path.basename(src_path)
    html_path = _free_path(base + "_Verificare.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(render_html(report, title))
    annotate_docx(doc, report)
    _append_notes(doc, report)
    docx_path = _free_path(base + "_Verificare.docx")
    doc.save(docx_path)
    report["html_path"], report["docx_path"] = html_path, docx_path
    report["src_path"] = src_path
    return report


def rewrite_outputs(report: dict) -> dict:
    """Rescrie raportul HTML și copia .docx după schimbările din vizualizator
    (locuri ignorate, observații). Fișierele rămân pe aceleași căi."""
    from ..core.readers import open_document

    renumber(report)
    src = report["src_path"]
    with open(report["html_path"], "w", encoding="utf-8") as f:
        f.write(render_html(report, os.path.basename(src)))
    doc = open_document(src, text_only=True)
    annotate_docx(doc, report)
    _append_notes(doc, report)
    doc.save(report["docx_path"])
    return report


def write_batch_summary(results, folder: str) -> str:
    """Pagina comună pentru mai multe documente verificate: câte semne are
    fiecare, cu legături spre raportul lui. results: [(cale, raport sau mesaj de eroare)]."""
    head = "".join(f"<th>{html.escape(KINDS[k][0])}</th>" for k in KINDS)
    rows = []
    order = {"confirmed_programmatic": 0, "likely_programmatic": 0, "suspect_programmatic": 1,
             "weak_fingerprint": 2, "none": 3}
    # cele cu risc mai mare și mai multe semne sus: profesorul le deschide primele
    ranked = sorted(results, key=lambda r: (1, 0, 0) if not isinstance(r[1], dict) else
                    (0, order.get(r[1]["verdict_code"], 3), -r[1]["total"]))
    for path, report in ranked:
        name = html.escape(os.path.basename(path))
        if isinstance(report, dict):
            link = html.escape(os.path.basename(report["html_path"]))
            title = _VERDICT_TITLES.get(report["verdict_code"], _VERDICT_TITLES["none"])
            cells = "".join(f'<td class="num">{report["counts"].get(k, 0)}</td>' for k in KINDS)
            rows.append(f'<tr><td><a href="{link}">{name}</a></td><td>{html.escape(title)}</td>'
                        f'{cells}<td class="num">{report["total"]}</td></tr>')
        else:
            rows.append(f'<tr><td>{name}</td><td class="err" colspan="{len(KINDS) + 2}">'
                        f'{html.escape(str(report))}</td></tr>')
    table = (f'<table class="sum"><thead><tr><th>Document</th><th>Verdict</th>{head}'
             f'<th>Total</th></tr></thead><tbody>{"".join(rows)}</tbody></table>')
    page = f"""<!DOCTYPE html>
<html lang="ro">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Verificare: {len(results)} documente</title>
<style>{_CSS} .err {{ color: {KINDS["ai"][1]}; }}
.sum {{ border-collapse: collapse; width: 100%; background: var(--paper); }}
.sum th, .sum td {{ border-bottom: 1px solid var(--line); padding: 6px 8px; text-align: left; }}
.sum th {{ font-size: 13px; }} .sum .num {{ text-align: right; }}</style>
</head>
<body>
<header>
  <h1>Verificare: {len(results)} documente</h1>
  <p class="muted">DocxClean MD {__version__}. {html.escape(NOT_PLAGIARISM_NOTE)}</p>
</header>
<section class="list">{table}</section>
</body>
</html>
"""
    path = _free_path(os.path.join(folder, "Verificare_rezumat.html"))
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)
    return path
