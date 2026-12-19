"""Mistake-Finder, partea de căutare: unde sunt greșelile și urmele AI.

find_mistakes(doc) întoarce raportul ca dicționar (paragrafele cu locurile marcate,
numărate pe tipuri); report.py face din el pagina HTML și copia .docx comentată.
Textul documentului nu se schimbă.
"""

import re
from collections import Counter
from datetime import datetime

from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..clean.compliance import check_compliance
from ..clean.rm_standard import _para_is_code, heading_level
from ..core.config import CAPTION_FIG_RE, CAPTION_TAB_RE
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
