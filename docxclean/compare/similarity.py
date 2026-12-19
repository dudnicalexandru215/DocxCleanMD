"""Comparări pentru Mistake-Finder, fără internet:

- compare_group: lucrările unei grupe între ele. Pentru fiecare pereche se
  calculează cât din lucrarea mai scurtă se regăsește în cealaltă (secvențe
  de 6 cuvinte identice) și se evidențiază bucățile comune.
- compare_versions: două versiuni ale aceleiași lucrări. Rezultatul e noua
  versiune cu modificările marcate ca revizii Word (inserat / șters), ca la
  „Revizuire > Comparare”.
"""

import difflib
import html
import itertools
import os
import re
import unicodedata
from collections import defaultdict
from copy import deepcopy
from datetime import datetime, timezone

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ..check.finder import _body_paragraphs, _run_text, cited_quote_spans
from ..check.report import _CSS, _free_path
from ..clean.rm_standard import _is_bibliography_heading, heading_level
from ..core.config import __version__
from ..core.homoglyphs import fold, main_script
from ..core.readers import open_document

SHINGLE = 6            # cuvinte într-o secvență comparată
HIGH_SHARE = 30        # % de la care perechea e „multe părți comune”
MIN_SHOWN = 5          # % sub care perechea nu se arată în detaliu
MAX_DETAILED = 20      # perechi cu text evidențiat în raport
AUTHOR = "DocxClean MD"
BIB_TITLE_MAX = 60     # un paragraf mai lung care începe cu „Bibliografie” e text, nu titlu

_WORD_RE = re.compile(r"\w+", re.UNICODE)


# ---------------------------------------------------------------------------
# lucrările grupei între ele
# ---------------------------------------------------------------------------

def _norm(word: str, main: str = "") -> str:
    """„Știința” și „stiinta” sunt același cuvânt: fără majuscule și diacritice.
    Literele-dublură din alt alfabet („cаsa” cu „а” chirilic) devin cele din main."""
    word = unicodedata.normalize("NFD", fold(word, main).lower())
    return "".join(c for c in word if unicodedata.category(c) != "Mn")


def _doc_words(path: str) -> list:
    """[(paragraf, cuvânt normalizat, început, sfârșit)] pentru tot textul.
    Bibliografia și citatele cu trimitere la sursă nu intră: sunt aceleași în
    multe lucrări fără să fie copiere (ca „Exclude bibliography/quotes” din Turnitin)."""
    doc = open_document(path, text_only=True)
    items = [(para, "".join(_run_text(r) for r in para._p.iter(qn("w:r"))))
             for para, _in_table in _body_paragraphs(doc)]
    main = main_script(" ".join(text for _p, text in items))
    paragraphs, words = [], []
    in_bibliography = False
    for para, text in items:
        if not text.strip():
            continue
        # titlul „Bibliografie” e des scris ca paragraf îngroșat, nu cu stil de titlu
        if heading_level(para) == 1 or (len(text) < BIB_TITLE_MAX and _is_bibliography_heading(text)):
            in_bibliography = _is_bibliography_heading(text)
        idx = len(paragraphs)
        paragraphs.append(text)
        if in_bibliography:
            continue
        cited = cited_quote_spans(text)
        words += [(idx, _norm(m.group(), main), m.start(), m.end()) for m in _WORD_RE.finditer(text)
                  if not any(a <= m.start() < b for a, b in cited)]
    return paragraphs, words


def _shingles(words) -> dict:
    """secvența de SHINGLE cuvinte -> pozițiile (indicele primului cuvânt).
    O secvență nu trece peste granița de paragraf: altfel finalul foii de
    titlu lipit de un paragraf copiat ar apărea ca text comun."""
    out = defaultdict(list)
    for i in range(len(words) - SHINGLE + 1):
        if words[i][0] != words[i + SHINGLE - 1][0]:
            continue
        out[tuple(w[1] for w in words[i:i + SHINGLE])].append(i)
    return out


# --- textul reformulat: aceleași cuvinte de conținut, cu alte terminații sau în altă ordine
FUZZY = 4              # cuvinte de conținut într-o secvență reformulată
STEM = 5               # „lucrarea”, „lucrării”, „lucrare” -> „lucra”
_STOP = set("""si sau dar iar ca ce cu de din din la in pe pentru prin spre sub este sunt fi
a al ai ale o un unei unui unor lui le lor se nu mai cel cea cei cele care acest aceasta
aceste acesti acel acea fost fiind dupa intre asupra decat doar foarte poate pot sa ne
и в во не что на с со как а но по из за от до для при это его ее их они она он мы вы
был была были быть также который которая которые или же ли уже так только""".split())


def _stem(word: str) -> str:
    return word[:STEM]


def _fuzzy_shingles(words) -> dict:
    """mulțimea de FUZZY rădăcini de cuvinte de conținut -> indicii cuvintelor.
    Ordinea și terminațiile nu contează, cuvintele de legătură se sar: așa se
    găsește textul copiat și „reformulat” prin schimbarea ordinii sau a formei."""
    content = [i for i, w in enumerate(words) if len(w[1]) > 2 and w[1] not in _STOP]
    out = defaultdict(list)
    for k in range(len(content) - FUZZY + 1):
        idx = content[k:k + FUZZY]
        if words[idx[0]][0] != words[idx[-1]][0]:
            continue
        out[frozenset(_stem(words[i][1]) for i in idx)].append(idx)
    return out


def fuzzy_share(keys_a: set, keys_b: set) -> int:
    smaller = min(len(keys_a), len(keys_b))
    return round(100 * len(keys_a & keys_b) / smaller) if smaller else 0


def compare_group(paths) -> dict:
    """Compară fiecare lucrare cu fiecare. Secvențele care apar în cel puțin
    jumătate din lucrări (minim 3), de exemplu foaia de titlu sau enunțul
    temei, nu se numără: ar face toate lucrările să pară copiate."""
    docs = []
    errors = []
    for path in paths:
        try:
            paragraphs, words = _doc_words(path)
        except ValueError as e:
            errors.append((path, str(e)))
            continue
        docs.append({"path": path, "paragraphs": paragraphs, "words": words,
                     "shingles": _shingles(words), "fuzzy": _fuzzy_shingles(words)})
    common, common_fuzzy = set(), set()
    if len(docs) >= 4:
        seen = defaultdict(int)
        for d in docs:
            for key in itertools.chain(d["shingles"], d["fuzzy"]):
                seen[key] += 1
        limit = max(3, len(docs) / 2)
        common = {key for key, n in seen.items() if n >= limit and isinstance(key, tuple)}
        common_fuzzy = {key for key, n in seen.items() if n >= limit and isinstance(key, frozenset)}
    pairs = []
    for a, b in itertools.combinations(docs, 2):
        keys_a = set(a["shingles"]) - common
        keys_b = set(b["shingles"]) - common
        shared = keys_a & keys_b
        smaller = min(len(keys_a), len(keys_b))
        share = round(100 * len(shared) / smaller) if smaller else 0
        fuzzy_a = set(a["fuzzy"]) - common_fuzzy
        fuzzy_b = set(b["fuzzy"]) - common_fuzzy
        pairs.append({"a": a, "b": b, "share": share, "shared": shared,
                      "fuzzy": fuzzy_share(fuzzy_a, fuzzy_b), "shared_fuzzy": fuzzy_a & fuzzy_b})
    pairs.sort(key=lambda p: -p["share"])
    return {"docs": docs, "pairs": pairs, "errors": errors, "ignored": len(common)}


def _covered(doc, shared, shared_fuzzy=()) -> dict:
    """paragraf -> [(început, sfârșit)] acoperite de secvențe comune, identice sau reformulate."""
    hit = set()
    for key in shared:
        for start in doc["shingles"].get(key, ()):
            hit.update(range(start, start + SHINGLE))
    for key in shared_fuzzy:
        for idx in doc.get("fuzzy", {}).get(key, ()):
            hit.update(idx)
    spans = defaultdict(list)
    for i in sorted(hit):
        para, _w, s, e = doc["words"][i]
        if spans[para] and spans[para][-1][1] >= s - 1:
            spans[para][-1] = (spans[para][-1][0], e)   # cuvinte vecine: o singură bucată
        else:
            spans[para].append((s, e))
    return spans


def _render_doc(doc, shared, shared_fuzzy=()) -> str:
    spans = _covered(doc, shared, shared_fuzzy)
    out = []
    for idx, text in enumerate(doc["paragraphs"]):
        if idx not in spans:
            continue   # doar paragrafele cu bucăți comune, nu toată lucrarea
        pieces, pos = [], 0
        for s, e in spans[idx]:
            pieces.append(html.escape(text[pos:s]))
            pieces.append(f"<mark>{html.escape(text[s:e])}</mark>")
            pos = e
        pieces.append(html.escape(text[pos:]))
        out.append(f"<p>{''.join(pieces)}</p>")
    return "\n".join(out) or "<p class='muted'>Nimic comun.</p>"


def render_group_html(result: dict) -> str:
    docs, pairs = result["docs"], result["pairs"]
    rows = []
    for i, p in enumerate(pairs):
        top = max(p["share"], p.get("fuzzy", 0))
        level = "ridicat" if top >= HIGH_SHARE else ("" if top >= MIN_SHOWN else "slab")
        name_a, name_b = (html.escape(os.path.basename(p[k]["path"])) for k in ("a", "b"))
        link = (f'<a href="#p{i}">{p["share"]}%</a>'
                if top >= MIN_SHOWN and i < MAX_DETAILED else f"{p['share']}%")
        rows.append(f'<tr class="{level}"><td>{name_a}</td><td>{name_b}</td>'
                    f'<td class="num">{link}</td><td class="num">{p.get("fuzzy", 0)}%</td></tr>')
    details = []
    for i, p in enumerate(pairs[:MAX_DETAILED]):
        if max(p["share"], p.get("fuzzy", 0)) < MIN_SHOWN:
            continue
        name_a, name_b = (html.escape(os.path.basename(p[k]["path"])) for k in ("a", "b"))
        details.append(f"""<section class="pair" id="p{i}">
  <h2>{name_a} și {name_b}: {p["share"]}% comun, {p.get("fuzzy", 0)}% și reformulat</h2>
  <div class="cols"><div><h3>{name_a}</h3>{_render_doc(p["a"], p["shared"], p.get("shared_fuzzy", ()))}</div>
  <div><h3>{name_b}</h3>{_render_doc(p["b"], p["shared"], p.get("shared_fuzzy", ()))}</div></div>
</section>""")
    errors = "".join(f"<li>{html.escape(os.path.basename(path))}: {html.escape(msg)}</li>"
                     for path, msg in result["errors"])
    ignored = (f" {result['ignored']} secvențe care apar în jumătate din lucrări (foaia de "
               "titlu, enunțul temei) nu s-au numărat." if result["ignored"] else "")
    return f"""<!DOCTYPE html>
<html lang="ro">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Comparare: {len(docs)} lucrări</title>
<style>{_CSS}
.sum {{ border-collapse: collapse; width: 100%; background: var(--paper); }}
.sum th, .sum td {{ border-bottom: 1px solid var(--line); padding: 6px 8px; text-align: left; }}
.sum .num {{ text-align: right; }} .sum tr.ridicat td {{ font-weight: 600; }}
.sum tr.slab td {{ color: var(--muted); }}
.sum a {{ color: #1d7148; }}
.pair {{ max-width: 1100px; margin: 0 auto; padding: 8px 16px 24px; }}
.pair h2 {{ font-size: 18px; }}
.cols {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }}
.cols > div {{ background: var(--paper); padding: 12px 16px; font: 12pt/1.5 "Times New Roman", serif; }}
.cols mark {{ background: #0f7c7a33; border-bottom: 2px solid #0f7c7a; }}
h3 {{ font: 600 14px "Segoe UI", sans-serif; margin: 0 0 8px; }}
@media (max-width: 700px) {{ .cols {{ grid-template-columns: 1fr; }} }}</style>
</head>
<body>
<header>
  <h1>Comparare: {len(docs)} lucrări</h1>
  <p class="muted">Procentul arată cât din lucrarea mai scurtă se regăsește în cealaltă, în
  secvențe de {SHINGLE} cuvinte identice (fără majuscule și diacritice). „Și reformulat”
  numără și bucățile cu aceleași {FUZZY} cuvinte de conținut în altă ordine sau cu alte
  terminații.{ignored}
  Lucrările se compară doar între ele, nu cu internetul. DocxClean MD {__version__}.</p>
</header>
<section class="list">
<table class="sum"><thead><tr><th>Lucrarea</th><th>Lucrarea</th><th>Comun</th><th>Și reformulat</th></tr></thead>
<tbody>{"".join(rows) or "<tr><td colspan='4'>Ai nevoie de cel puțin două lucrări.</td></tr>"}</tbody></table>
{f"<h2>Nu s-au putut citi</h2><ul>{errors}</ul>" if errors else ""}
</section>
{"".join(details)}
</body>
</html>
"""


def write_group_report(paths, folder: str) -> tuple:
    """Raportul HTML în folder. Întoarce (cale, rezultat)."""
    result = compare_group(paths)
    path = _free_path(os.path.join(folder, "Comparare_grup.html"))
    with open(path, "w", encoding="utf-8") as f:
        f.write(render_group_html(result))
    return path, result


# ---------------------------------------------------------------------------
# două versiuni ale aceleiași lucrări -> revizii Word
# ---------------------------------------------------------------------------

_TOKEN_RE = re.compile(r"\s+|\w+|[^\w\s]", re.UNICODE)
# ce poate conține un paragraf ca să-l putem rescrie cuvânt cu cuvânt fără pierderi
_SIMPLE_P = {qn("w:pPr"), qn("w:r"), qn("w:proofErr"), qn("w:bookmarkStart"),
             qn("w:bookmarkEnd")}
_SIMPLE_R = {qn("w:rPr"), qn("w:t"), qn("w:tab")}


class _Revisions:
    def __init__(self, body):
        ids = [int(v) for v in body.xpath(".//@w:id") if str(v).lstrip("-").isdigit()]
        self.next_id = max(ids, default=0) + 1
        self.date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.inserted = 0
        self.deleted = 0

    def mark(self, tag):
        el = OxmlElement(tag)
        el.set(qn("w:id"), str(self.next_id))
        el.set(qn("w:author"), AUTHOR)
        el.set(qn("w:date"), self.date)
        self.next_id += 1
        return el


def _para_text(p_el) -> str:
    return "".join(_run_text(r) for r in p_el.findall(qn("w:r")))


def _is_simple(p_el) -> bool:
    return all(child.tag in _SIMPLE_P for child in p_el) and all(
        child.tag in _SIMPLE_R for r in p_el.findall(qn("w:r")) for child in r)


def _run(text, rpr, deleted=False):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(deepcopy(rpr))
    t = OxmlElement("w:delText" if deleted else "w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    return r


def _first_rpr(p_el):
    r = p_el.find(qn("w:r"))
    return r.find(qn("w:rPr")) if r is not None else None


def _mark_paragraph_inserted(p_el, rev):
    """Paragraf nou: run-urile intră în w:ins, iar semnul de paragraf e marcat inserat."""
    for r in p_el.findall(qn("w:r")):
        ins = rev.mark("w:ins")
        r.addprevious(ins)
        ins.append(r)
        rev.inserted += len(_WORD_RE.findall(_run_text(r)))
    _mark_paragraph_mark(p_el, rev, "w:ins")


def _mark_paragraph_mark(p_el, rev, tag):
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.append(rpr)
    rpr.append(rev.mark(tag))


def _deleted_paragraph(text, template, rev):
    """Paragraf care exista doar în versiunea veche: apare tăiat."""
    p = OxmlElement("w:p")
    if template is not None and template.find(qn("w:pPr")) is not None:
        ppr = deepcopy(template.find(qn("w:pPr")))
        for old in ppr.findall(qn("w:rPr")):
            ppr.remove(old)
        p.append(ppr)
    d = rev.mark("w:del")
    d.append(_run(text, None, deleted=True))
    p.append(d)
    _mark_paragraph_mark(p, rev, "w:del")
    rev.deleted += len(_WORD_RE.findall(text))
    return p


def _rewrite_changed(p_el, old_text, rev):
    """Paragraf schimbat: cuvintele șterse tăiate, cele noi inserate, restul neatins."""
    new_text = _para_text(p_el)
    if not _is_simple(p_el):
        # imagini, câmpuri, linkuri: nu rescriem run-urile, marcăm tot paragraful
        for r in p_el.findall(qn("w:r")):
            ins = rev.mark("w:ins")
            r.addprevious(ins)
            ins.append(r)
        d = rev.mark("w:del")
        d.append(_run(old_text, _first_rpr(p_el), deleted=True))
        first = p_el.find(qn("w:ins"))
        (first.addprevious if first is not None else p_el.append)(d)
        rev.inserted += len(_WORD_RE.findall(new_text))
        rev.deleted += len(_WORD_RE.findall(old_text))
        return
    rpr = _first_rpr(p_el)
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)
    a, b = _TOKEN_RE.findall(old_text), _TOKEN_RE.findall(new_text)
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op in ("delete", "replace"):
            d = rev.mark("w:del")
            d.append(_run("".join(a[i1:i2]), rpr, deleted=True))
            p_el.append(d)
            rev.deleted += len(_WORD_RE.findall("".join(a[i1:i2])))
        if op in ("insert", "replace"):
            ins = rev.mark("w:ins")
            ins.append(_run("".join(b[j1:j2]), rpr))
            p_el.append(ins)
            rev.inserted += len(_WORD_RE.findall("".join(b[j1:j2])))
        if op == "equal":
            p_el.append(_run("".join(a[i1:i2]), rpr))


def compare_versions(old_path: str, new_path: str, out_dir: str = "") -> dict:
    """Noua versiune cu reviziile față de cea veche, salvată ca <nou>_Comparare.docx.
    Se compară paragrafele corpului (nu și tabelele, antetele, notele)."""
    old_doc = open_document(old_path, text_only=True)
    new_doc = open_document(new_path)
    body = new_doc.element.body
    old_paras = [_para_text(p) for p in old_doc.element.body.findall(qn("w:p"))]
    new_ps = body.findall(qn("w:p"))
    new_paras = [_para_text(p) for p in new_ps]
    rev = _Revisions(body)
    changed = 0
    matcher = difflib.SequenceMatcher(None, old_paras, new_paras, autojunk=False)
    for op, i1, i2, j1, j2 in matcher.get_opcodes():
        if op == "equal":
            continue
        changed += max(i2 - i1, j2 - j1)
        olds, news = old_paras[i1:i2], new_ps[j1:j2]
        paired = min(len(olds), len(news)) if op == "replace" else 0
        for k in range(paired):
            _rewrite_changed(news[k], olds[k], rev)
        anchor = news[paired] if paired < len(news) else (
            new_ps[j2] if j2 < len(new_ps) else body.find(qn("w:sectPr")))
        for text in olds[paired:]:
            if not text.strip():
                continue
            deleted = _deleted_paragraph(text, news[0] if news else None, rev)
            if anchor is not None:
                anchor.addprevious(deleted)
            else:
                body.append(deleted)
        for p_el in news[paired:]:
            _mark_paragraph_inserted(p_el, rev)
    base = os.path.splitext(new_path)[0]
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        base = os.path.join(out_dir, os.path.basename(base))
    out = _free_path(base + "_Comparare.docx")
    new_doc.save(out)
    return {"path": out, "paragraphs": changed, "inserted": rev.inserted,
            "deleted": rev.deleted}
