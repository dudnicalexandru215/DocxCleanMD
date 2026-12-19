"""Pasul 2: editarea după standardul academic RM (titluri, TOC, legende, bibliografie)."""

import re
import unicodedata

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from ..core.config import (
    CAPTION_FIG_RE,
    CAPTION_RE,
    CAPTION_TAB_RE,
    CODE_FONT,
    CODE_FONT_RE,
    HEADING_JUNK_RE,
    HEADING_NUM_RE,
    HEADING_SKIP_RE,
    LIST_STYLE_RE,
    NORMAL_SIZE,
    TITLE_PAGE_STYLE,
    TITLE_PAGE_WORDS,
    XML_SPACE,
    doc_font,
    log,
    using_font,
)
from ..core.profiles import builtin_profile
from ..core.xml_utils import (
    _clean_metadata,
    _clean_styles_with_effects,
    _clean_theme_and_fonts,
    _ensure_rpr,
    _get_or_make_rpr_child,
    _insert_rpr_child,
    _normalize_all_styles,
    _normalize_table_bw,
    _output_run_font,
    _para_has_image,
    _prune_unused_numbering,
    _prune_unused_styles,
    _remove_empty_paragraphs,
    _run_has_image,
    _run_plain_text,
    _set_image_alt_texts,
    _set_lang_in_rpr,
    _strip_watermarks,
    _xml_on,
    iter_all_paragraphs,
    iter_all_tables,
    iter_table_paragraphs,
)

# ---------------------------------------------------------------------------
# Pasul 2 — Standard academic Republica Moldova
# ---------------------------------------------------------------------------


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


def _set_outline_level(p: Paragraph, lvl: int):
    """w:outlineLvl = lvl-1 pe paragraf — Word îl folosește pentru
    indentarea CUPRINS-ului (TOC) și panoul de navigare. Fără el,
    subtitlurile deduse din numerotare ('3.1.') rămân la nivelul 1
    din stilul Heading 1 și apar ne-indentate în cuprins."""
    if lvl < 1:
        return
    pPr = p._p.get_or_add_pPr()
    ol = pPr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = OxmlElement("w:outlineLvl")
        rpr = pPr.find(qn("w:rPr"))
        if rpr is not None:
            rpr.addprevious(ol)
        else:
            pPr.append(ol)
    ol.set(qn("w:val"), str(lvl - 1))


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


def _is_list_paragraph(p: Paragraph) -> bool:
    pPr = p._p.pPr
    if pPr is not None and pPr.find(qn("w:numPr")) is not None:
        return True
    try:
        return bool(p.style is not None and LIST_STYLE_RE.search(p.style.name or ""))
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Utilitare standard RM: text, titluri, TOC, paginare, legendе, cod, limbă
# ---------------------------------------------------------------------------


def _para_full_text(p) -> str:
    return "".join((t.text or "") for t in p._p.iter(qn("w:t")))


def _set_para_text(p, new_text: str):
    ts = list(p._p.iter(qn("w:t")))
    if not ts:
        return
    ts[0].text = new_text
    if new_text.startswith(" ") or new_text.endswith(" "):
        ts[0].set(XML_SPACE, "preserve")
    for t in ts[1:]:
        t.text = ""




def _is_title_page_text(text: str) -> bool:
    low = text.strip().lower()
    return any(low.startswith(w) for w in TITLE_PAGE_WORDS)


# Marcaj literă după numerotarea arabă („10. C) DATE…”, „4.1. a) Scenariu”):
# standardul cere numerotare exclusiv arabă — litera se elimină, numărul rămâne.
_LETTER_ENUM_RE = re.compile(r"^(\d+(?:\.\d+)*)\.\s*[A-Za-zĂÂÎȘȚăâîșț]{1,2}\)\s+")


def _clean_heading_text(text: str) -> str:
    """Fără 'Capitol/Subcapitol/Paragraf/Secțiune', fără punct la final."""
    t = HEADING_JUNK_RE.sub("", text.strip())
    t = _LETTER_ENUM_RE.sub(r"\1. ", t)
    # și marcajul pur literă de la început („c) Date greșite…” — numerotarea
    # arabă automată îl va primi la pasul 2; fără aceasta recrea „10. c) …”)
    t = re.sub(r"^[A-Za-zĂÂÎȘȚăâîșț]{1,2}\)\s+", "", t)
    t = re.sub(r"\s{2,}", " ", t)
    return t.rstrip(" .,:;-–—")


def _norm_heading_key(text: str) -> str:
    """Cheie normalizată pentru compararea titlurilor structurale:
    fără diacritice, minuscule, fără numerotarea inițială și punctuație."""
    dec = unicodedata.normalize("NFKD", text or "")
    folded = "".join(c for c in dec if not unicodedata.combining(c))
    folded = re.sub(r"^\s*\d+(?:\.\d+)*\.?\s+", "", folded.lower())
    return re.sub(r"\s+", " ", folded).strip(" .:—-–")


_STRUCTURAL_FIRST_WORDS = {
    "cuprins", "continut", "contents", "содержание",
    "introducere", "introducție", "introduction", "введение",
    "concluzii", "concluzie", "conclusion", "conclusions", "заключение",
    "bibliografie", "bibliography", "referinte", "references",
    "список", "rezumat", "abstract", "аннотация",
    "anexe", "anexa", "appendices", "appendix", "приложения", "приложение",
}


def _is_structural_heading_text(text: str) -> bool:
    key = _norm_heading_key(text)
    if not key:
        return False
    first = re.split(r"[\s:.\-–—]+", key)[0]
    return first in _STRUCTURAL_FIRST_WORDS


def _is_bibliography_heading(text: str) -> bool:
    key = _norm_heading_key(text)
    return key.startswith(("bibliografie", "bibliography", "referinte",
                            "lista izvoarelor", "lista literaturii",
                            "список использованных источников", "список литературы"))


def _promote_structural_headings(doc) -> int:
    """Promovează la Heading 1 paragrafele-standalone cu nume structurale
    clasice (Introducere/Concluzii/Bibliografie/Anexe… RO/RU/EN), când au
    semne de titlu (bold majoritar, centrare, ≥14pt sau TOATE CAPS).
    CUPRINS-ul manual nu se promovează: rămâne titlu de secțiune simplu,
    iar insert_toc plasează câmpul TOC după el (ca să nu apară în TOC)."""
    changed = 0
    try:
        want = doc.styles["Heading 1"]
    except Exception:
        try:
            from docx.enum.style import WD_STYLE_TYPE
            want = doc.styles.add_style("Heading 1", WD_STYLE_TYPE.PARAGRAPH)
            want.base_style = doc.styles["Normal"]
        except Exception:
            return 0
    for p in list(doc.paragraphs):
        try:
            if heading_level(p):
                continue
        except Exception:
            continue
        text = _para_full_text(p).strip()
        if not text or len(text) > 70 or not _is_structural_heading_text(text):
            continue
        key = _norm_heading_key(text)
        if key.split()[0] in ("cuprins", "continut", "contents", "содержание"):
            continue
        total_chars = bold_chars = 0
        max_sz = 0
        for r in p._p.iter(qn("w:r")):
            if _run_has_image(r):
                continue
            t = _run_plain_text(r)
            if not t.strip():
                continue
            total_chars += len(t)
            rPr = r.find(qn("w:rPr"))
            if rPr is not None:
                if _xml_on(rPr.find(qn("w:b"))):
                    bold_chars += len(t)
                sz_el = rPr.find(qn("w:sz"))
                if sz_el is not None:
                    try:
                        max_sz = max(max_sz, int(sz_el.get(qn("w:val")) or 0))
                    except Exception:
                        log.debug("ignorat", exc_info=True)
        letters = [c for c in text if c.isalpha()]
        upper_ratio = (sum(1 for c in letters if c.isupper()) / len(letters)) if letters else 0
        evidence = ((total_chars and bold_chars >= 0.5 * total_chars)
                    or p.alignment == WD_ALIGN_PARAGRAPH.CENTER
                    or max_sz >= 28 or upper_ratio >= 0.8)
        if not evidence:
            continue
        try:
            if p.style is None or p.style.name != want.name:
                p.style = want
                changed += 1
        except Exception:
            log.debug("ignorat", exc_info=True)
    return changed


def _remove_manual_toc(doc) -> int:
    """Șterge rândurile de cuprins manual (cu puncte de trecere) de sub un
    titlu CUPRINS/CONTENTS/СОДЕРЖАНИЕ — insert_toc le înlocuiește cu câmp TOC
    real, care nu mai îmbătrânește când se schimbă paginile."""
    changed = 0
    paras = list(doc.paragraphs)
    for i, p in enumerate(paras):
        key = _norm_heading_key(_para_full_text(p))
        if key not in ("cuprins", "continut", "contents", "содержание"):
            continue
        to_remove = []
        for q in paras[i + 1:]:
            t = _para_full_text(q).strip()
            if not t:
                continue
            if re.search(r"\.{5,}\s*\d+\s*$", t):
                to_remove.append(q)
            else:
                break
        if len(to_remove) >= 2:
            for q in to_remove:
                parent = q._p.getparent()
                if parent is not None:
                    parent.remove(q._p)
                    changed += 1
        break
    return changed


def _strip_leading_manual_indent(para) -> int:
    """Elimină indentarea manuală de început (spații/taburi w:tab) din primul
    fragment — indentarea reală o pune formatarea (1,25 cm). Cod neatins."""
    if _para_is_code(para):
        return 0
    changed = 0
    for el in list(para._p.iter()):
        if not isinstance(el.tag, str):
            continue
        if el.tag == qn("w:tab"):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                changed += 1
            continue
        if el.tag in (qn("w:drawing"), qn("w:pict")):
            break
        if el.tag == qn("w:t") and el.text:
            if not el.text.strip():
                el.text = ""
                continue
            stripped = el.text.lstrip(" \t")
            if stripped != el.text:
                el.text = stripped
                changed += 1
            break
    return changed


def _prepare_headings(doc) -> int:
    """Curăță textul titlurilor și le numerotează 1. / 1.1. / 1.1.1.
    Numerotarea se aplică DOAR dacă niciun titlu nu are deja număr."""
    changed = _promote_structural_headings(doc)
    changed += _remove_manual_toc(doc)
    heads = [p for p in doc.paragraphs if heading_level(p)]

    # 1) curățare text
    for p in heads:
        raw = _para_full_text(p)
        if _is_title_page_text(raw):
            continue
        new = _clean_heading_text(raw)
        if new and new != raw.strip():
            _set_para_text(p, new)
            changed += 1

    if not heads:
        return changed

    # 2) numerotare automată (doar dacă titlurile nu sunt deja numerotate)
    if not any(HEADING_NUM_RE.match(_para_full_text(p).strip()) for p in heads):
        counters = [0, 0, 0]
        for p in heads:
            raw = _para_full_text(p).strip()
            lvl = heading_level(p)
            if lvl > 3 or _is_title_page_text(raw) or HEADING_SKIP_RE.match(raw):
                continue
            if lvl == 1:
                counters[0] += 1; counters[1] = 0; counters[2] = 0
                num = f"{counters[0]}."
            elif lvl == 2:
                counters[1] += 1; counters[2] = 0
                num = f"{counters[0]}.{counters[1]}."
            else:
                counters[2] += 1
                num = f"{counters[0]}.{counters[1]}.{counters[2]}."
            _set_para_text(p, f"{num} {raw}")
            changed += 1
    else:
        # completarea numerotării: titlurile deja numerotate sincronizează
        # contoarele; cele fără număr primesc numărul următor din secvență
        # (skip pentru structurale/titlu, ca mai sus — referințele rămân valide)
        counters = [0, 0, 0]
        for p in heads:
            raw = _para_full_text(p).strip()
            lvl = heading_level(p)
            mnum = re.match(r"^(\d+(?:\.\d+)*)\.?\s+\S", raw)
            if mnum:
                parts = [int(x) for x in mnum.group(1).split(".")]
                counters = [0, 0, 0]
                for _j, _val in enumerate(parts[:3]):
                    counters[_j] = _val
                continue
            nosep = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", raw)
            if lvl > 3 or _is_title_page_text(raw) \
                    or HEADING_SKIP_RE.match(raw) or HEADING_SKIP_RE.match(nosep):
                continue
            if lvl == 1:
                counters[0] += 1; counters[1] = 0; counters[2] = 0
                num = f"{counters[0]}."
            elif lvl == 2:
                if counters[0] == 0:
                    counters[0] = 1
                counters[1] += 1; counters[2] = 0
                num = f"{counters[0]}.{counters[1]}."
            else:
                if counters[0] == 0:
                    counters[0] = 1
                if counters[1] == 0:
                    counters[1] = 1
                counters[2] += 1
                num = f"{counters[0]}.{counters[1]}.{counters[2]}."
            _set_para_text(p, f"{num} {raw}")
            changed += 1

    # 3) H1 rămas nenumerotat (ex. sărit la numerotare ca text de pagină de
    # titlu, „Raportul de defecte…”), urmat de H2-uri: e sub-titlu al
    # capitolului anterior, nu capitol separat — îl coborâm la Heading 2,
    # fără renumerotare (referințele din text rămân valide).
    for _i, _p in enumerate(heads):
        if heading_level(_p) != 1 or HEADING_NUM_RE.match(_para_full_text(_p).strip()):
            continue
        if _i + 1 >= len(heads) or heading_level(heads[_i + 1]) != 2:
            continue
        try:
            _want2 = doc.styles["Heading 2"]
        except Exception:
            continue
        if _p.style is None or _p.style.name != _want2.name:
            _p.style = _want2
            changed += 1
    return changed


def _make_field_para(instr: str, placeholder: str):
    """Paragraf cu câmp Word (fldSimple) — ex. TOC."""
    p = OxmlElement("w:p")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color"); c.set(qn("w:val"), "808080"); rPr.append(c)
    i = OxmlElement("w:i"); rPr.append(i)
    r.append(rPr)
    t = OxmlElement("w:t"); t.text = placeholder
    r.append(t)
    fld.append(r)
    p.append(fld)
    return p


def _make_cuprins_heading():
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); pPr.append(jc)
    spcA = OxmlElement("w:spacing"); spcA.set(qn("w:before"), "240"); spcA.set(qn("w:after"), "120")
    pPr.append(spcA)
    p.append(pPr)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(a), doc_font())
    rPr.append(rFonts)
    rPr.append(OxmlElement("w:b"))
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "28")  # 14 pt
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t"); t.text = "CUPRINS"
    r.append(t)
    p.append(r)
    return p


def _make_page_break_para():
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br"); br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    return p


def _enable_update_fields(doc):
    """Word actualizează TOC + PAGE la deschiderea documentului."""
    try:
        settings = doc.settings.element
        if settings.find(qn("w:updateFields")) is None:
            uf = OxmlElement("w:updateFields")
            uf.set(qn("w:val"), "true")
            settings.append(uf)
    except Exception:
        log.debug("ignorat", exc_info=True)


def _doc_has_toc(doc) -> bool:
    body = doc.element.body
    for fld in body.iter(qn("w:fldSimple")):
        if "TOC" in (fld.get(qn("w:instr")) or ""):
            return True
    for instr in body.iter(qn("w:instrText")):
        if "TOC" in (instr.text or ""):
            return True
    return False


def insert_toc(doc) -> int:
    """Inserează câmp TOC după pagina de titlu (sau după paragraful 'Cuprins')."""
    if _doc_has_toc(doc):
        return 0
    body = doc.element.body
    toc = _make_field_para(' TOC \\o "1-3" \\h \\z \\u ',
                           "Cuprinsul se generează automat "
                           "(click dreapta → Update Field / F9).")

    # 1) există deja paragraf 'Cuprins'?
    for p in doc.paragraphs:
        if re.match(r"(?i)^\s*(cuprins|con[țt]inut|continut)\s*\.?\s*$", _para_full_text(p)):
            p._p.addnext(toc)
            _enable_update_fields(doc)
            return 1

    # 2) înaintea primului titlu real de secțiune (după pagina de titlu /
    # tabelul de identificare) — NICIODATĂ la primul page-break din document,
    # care poate fi la mijloc (ex. înaintea unui capitol târziu)
    anchor = None
    _prev_el = None
    for ch in list(body):
        if ch.tag == qn("w:p"):
            try:
                _para = Paragraph(ch, doc)
                _st = (_para.style.name or "").lower() if _para.style is not None else ""
                if heading_level(_para) and not _st.startswith("title"):
                    anchor = _prev_el
                    break
            except Exception:
                log.debug("ignorat", exc_info=True)
        _prev_el = ch
    if anchor is not None and anchor.tag == qn("w:sectPr"):
        anchor = anchor.getprevious()
    if anchor is None:
        # fallback: după primul page-break (sfârșitul paginii de titlu)
        for br in body.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                par = br.getparent()
                while par is not None and par.tag != qn("w:p"):
                    par = par.getparent()
                if par is not None:
                    anchor = par
                    break

    new_els = [_make_cuprins_heading(), toc, _make_page_break_para()]
    if anchor is not None:
        pos = anchor
        for el in new_els:
            pos.addnext(el)
            pos = el
    else:
        for el in reversed(new_els):
            body.insert(0, el)
    _enable_update_fields(doc)
    return 1


def _format_para_single_no_snap(p_el):
    """Paragraf de antet/subsol sănătos: spacing single, 0/0, snapToGrid oprit.
    Fără snapToGrid=false, grila moștenită din stil/docDefaults (pas 12pt,
    tipic pentru documentele AI) taie jumătatea superioară a literelor mici
    din antet — simptomul raportat în Word. Alinierea (jc) se păstrează."""
    try:
        pPr = p_el.get_or_add_pPr()
    except Exception:
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
    try:
        spacing = pPr.get_or_add_spacing()
    except Exception:
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            rpr = pPr.find(qn("w:rPr"))
            if rpr is not None:
                rpr.addprevious(spacing)
            else:
                pPr.append(spacing)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")  # single
    try:
        snap = pPr.get_or_add_snapToGrid()
    except Exception:
        snap = pPr.find(qn("w:snapToGrid"))
        if snap is None:
            snap = OxmlElement("w:snapToGrid")
            anchor = pPr.find(qn("w:rPr"))
            if anchor is not None:
                anchor.addprevious(snap)
            else:
                pPr.append(snap)
    snap.set(qn("w:val"), "0")
    mark = pPr.find(qn("w:rPr"))
    if mark is not None:
        _set_lang_in_rpr(mark)


def _format_header_footer(doc, header_text=None):
    """Formatează TOATE antetele/subsolurile (inclusiv prima pagină):
    TNR negru păstrând dimensiunea existentă, single spacing, space 0,
    snapToGrid=false. Rulează ÎNAINTE de _add_page_numbers (care rescrie
    subsolul cu PAGE). Paragrafele imbricate (sdt/txbx) primesc pPr corect
    prin plimbarea XML; run-urile lor primesc limba prin sweep-ul final.
    Dacă header_text e dat ȘI antetul documentului e gol, antetul principal
    (nu prima pagină) primește exact acest text (ex. „Lucrarea individuală
    nr. 3 — … | Nume | Grupa”), cu dimensiunea primului run existent
    (implicit 10pt) și alinierea existentă (implicit dreapta). Un antet
    existent propriu documentului nu se suprascrie niciodată (anti-watermark
    străin între documente) — doar se formatează."""
    seen = set()
    for section in doc.sections:
        for part, is_main_header in ((section.header, True),
                                     (section.first_page_header, False),
                                     (section.footer, False),
                                     (section.first_page_footer, False)):
            try:
                if part is None or id(part._element) in seen:
                    continue
                seen.add(id(part._element))
                # Anti-contaminare între documente: un antet existent propriu
                # documentului NU se suprascrie niciodată cu textul configurat
                # global (acela e pentru documente fără antet). Altel textul
                # „Lucrarea individuală nr. 3…” ajunge ca un watermark străin
                # pe Laborator 7 etc. Textul configurat se aplică doar dacă
                # antetul documentului e gol.
                _existing_hdr = "".join(_p.text for _p in part.paragraphs).strip() if is_main_header else "x"
                if is_main_header and header_text and not _existing_hdr:
                    hp0 = part.paragraphs[0] if part.paragraphs else part.add_paragraph()
                    _old_sz = None
                    for _r in list(hp0._p.iter(qn("w:r"))):
                        if _run_has_image(_r):
                            continue  # sigla din antet rămâne
                        if _old_sz is None:
                            _rPr = _r.find(qn("w:rPr"))
                            _sz = _rPr.find(qn("w:sz")) if _rPr is not None else None
                            if _sz is not None:
                                try:
                                    _old_sz = Pt(int(_sz.get(qn("w:val"))) / 2)
                                except Exception:
                                    log.debug("ignorat", exc_info=True)
                        _r.getparent().remove(_r)
                    if hp0.alignment is None:
                        hp0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    _new_run = hp0.add_run(header_text)
                    _new_run.font.size = _old_sz or Pt(10)
                for hp in part.paragraphs:
                    _format_para_single_no_snap(hp._p)
                    for r in list(hp._p.iter(qn("w:r"))):
                        if _run_has_image(r):
                            continue  # imaginile din antet rămân neatinse
                        # size=None/bold=None: mărimea/îngroșarea existente
                        # (ex. antet 8pt gri) se păstrează, doar fontul/culoarea/
                        # limba se standardizează
                        _output_run_font(r, hp, size=None, bold=None, black=True)
                for p_el in part._element.iter(qn("w:p")):
                    _format_para_single_no_snap(p_el)
            except Exception:
                log.debug("ignorat", exc_info=True)


def _add_page_numbers(doc) -> int:
    """Numerotare jos, centrat, TNR 12. Pagina de titlu e numărată, dar fără număr afișat."""
    changed = 0
    for section in doc.sections:
        try:
            section.different_first_page_header_footer = True
            fpf = section.first_page_footer
            fpf.is_linked_to_previous = False  # titlul rămâne fără număr
        except Exception:
            log.debug("ignorat", exc_info=True)
        footer = section.footer
        footer.is_linked_to_previous = False
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        for r in list(fp._p.iter(qn("w:r"))):
            if _run_has_image(r):
                continue
            r.getparent().remove(r)
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _format_para_single_no_snap(fp._p)
        run = fp.add_run()
        fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText"); instr.set(XML_SPACE, "preserve"); instr.text = " PAGE "
        fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
        run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
        run.font.name = doc_font()
        run.font.size = Pt(NORMAL_SIZE)
        run.font.color.rgb = RGBColor(0, 0, 0)
        _set_lang_in_rpr(_ensure_rpr(run._r))
        changed += 1
    _enable_update_fields(doc)
    return changed


def _fix_captions(doc) -> int:
    """Mută legendеle în poziția corectă:
    figura -> legendа DUPĂ imagine; tabelul -> titlul ÎNAINTE de tabel."""
    moved = 0
    paras = doc.paragraphs
    fig_moves = []
    for i in range(len(paras) - 1):
        p = paras[i]
        if (CAPTION_FIG_RE.match(p.text.strip()) and not _para_has_image(p)
                and _para_has_image(paras[i + 1])):
            fig_moves.append((p._p, paras[i + 1]._p))
    for cap, img in fig_moves:
        img.addnext(cap)
        moved += 1
    for table in iter_all_tables(doc):
        tbl = table._tbl
        sib = tbl.getnext()
        if sib is not None and sib.tag == qn("w:p"):
            para = Paragraph(sib, table)
            if CAPTION_TAB_RE.match(para.text.strip()):
                tbl.addprevious(sib)
                moved += 1
    return moved


_CAPTION_FIG_FULL_RE = re.compile(
    r"^\s*(figura|fig\.?|рисунок|figure)\s*(\d+(?:\.\d+)?)?\s*[-–—\.:]?\s*(.*)$", re.IGNORECASE)
_CAPTION_TAB_FULL_RE = re.compile(
    r"^\s*(tabelul|tabel|tablou|таблица|table)\s*(\d+(?:\.\d+)?)?\s*[-–—\.:]?\s*(.*)$", re.IGNORECASE)


def _canonical_caption_label(kind, orig_label):
    low = (orig_label or "").lower().strip()
    if kind == "fig":
        if "рисунок" in low:
            return "Рисунок"
        if "figure" in low:
            return "Figure"
        return "Figura" if low.startswith("figura") else "Fig."
    if "таблиц" in low:
        return "Таблица"
    if "table" in low and not low.startswith("tab"):
        return "Table"
    if low.startswith("tablou"):
        return "Tablou"
    return "Tabelul"


def _parse_caption(text):
    """(kind, etichetă canonică, număr|None, restul titlului) sau None."""
    m = _CAPTION_FIG_FULL_RE.match(text or "")
    kind = "fig"
    if not m:
        m = _CAPTION_TAB_FULL_RE.match(text or "")
        kind = "tab"
    if not m:
        return None
    rest = (m.group(3) or "").strip().lstrip("-–—.: ").strip()
    return kind, _canonical_caption_label(kind, m.group(1)), m.group(2), rest


def _caption_candidates(doc):
    """Legende reale (stil Caption sau adiacente imaginii/tabelului), în ordine."""
    body_children = list(doc.element.body)
    index_by_id = {id(ch): i for i, ch in enumerate(body_children)}
    out = []
    for p in doc.paragraphs:
        parsed = _parse_caption(_para_full_text(p).strip())
        if not parsed:
            continue
        kind = parsed[0]
        idx = index_by_id.get(id(p._p))
        adjacent = False
        if idx is not None:
            for off in (-1, 1):
                j = idx + off
                if 0 <= j < len(body_children):
                    sib = body_children[j]
                    if kind == "tab" and sib.tag == qn("w:tbl"):
                        adjacent = True
                    elif kind == "fig" and sib.tag == qn("w:p") \
                            and _para_has_image(Paragraph(sib, doc)):
                        adjacent = True
        style_name = (p.style.name or "").lower() if p.style is not None else ""
        if adjacent or "caption" in style_name or "legend" in style_name:
            out.append((p, parsed))
    return out, body_children, index_by_id


def _renumber_captions(doc) -> int:
    """Renumerotează legendele figurilor/tabelelor secvențial (continuu sau
    pe capitole dacă numerotarea existentă e de forma 1.1)."""
    candidates, _body, _idx = _caption_candidates(doc)
    if not candidates:
        return 0
    cand_by_id = {id(p._p): parsed for p, parsed in candidates}
    per_chapter = sum(1 for _p, (_k, _l, num, _r) in candidates if num and "." in num) >= 2
    changed = 0
    counters = {"fig": 0, "tab": 0}
    chapter = 0
    chapter_counters = {"fig": 0, "tab": 0}
    for p in doc.paragraphs:
        try:
            if heading_level(p) == 1 and not (p.style.name or "").lower().startswith("title") \
                    and not _is_structural_heading_text(_para_full_text(p)):
                chapter += 1
                chapter_counters = {"fig": 0, "tab": 0}
        except Exception:
            log.debug("ignorat", exc_info=True)
        parsed = cand_by_id.get(id(p._p))
        if not parsed:
            continue
        kind, label, _num, rest = parsed
        if per_chapter:
            chapter_counters[kind] += 1
            desired = f"{max(1, chapter)}.{chapter_counters[kind]}"
        else:
            counters[kind] += 1
            desired = str(counters[kind])
        new_text = f"{label} {desired}. {rest}" if rest else f"{label} {desired}."
        if new_text != _para_full_text(p).strip():
            _set_para_text(p, new_text)
            changed += 1
    return changed


def _ensure_object_references(doc) -> int:
    """Adaugă referința în text înaintea obiectului („(Tabelul 1)” /
    „(Figura 1)”) dacă paragraful-sursă nu o menționează deja — cerință GOST.
    Nu atinge textul dacă în față e titlu, legendă, imagine sau tabel."""
    changed = 0
    _cands, body_children, index_by_id = _caption_candidates(doc)
    if not _cands:
        return 0

    def prev_text_para_before(idx):
        for j in range(idx - 1, max(-1, idx - 5), -1):
            el = body_children[j]
            if el.tag != qn("w:p"):
                return None
            para = Paragraph(el, doc)
            txt = _para_full_text(para).strip()
            if not txt:
                continue
            if heading_level(para) or _parse_caption(txt) or _para_has_image(para):
                return None
            return para
        return None

    def append_ref(para, label, num):
        full = _para_full_text(para)
        if re.search(rf"(?i)\b{re.escape(label)}\s*\.?\s*{re.escape(num)}\b", full):
            return 0
        ts = [t for t in para._p.iter(qn("w:t")) if t.text and t.text.strip()]
        if not ts:
            return 0
        last = ts[-1]
        last.text = (last.text or "").rstrip() + f" ({label} {num})"
        return 1

    for p in doc.paragraphs:
        parsed = _parse_caption(_para_full_text(p).strip())
        if not parsed or not parsed[2]:
            continue
        kind, label, num, _rest = parsed
        idx = index_by_id.get(id(p._p))
        if idx is None:
            continue
        prev = None
        if kind == "tab":
            nxt = body_children[idx + 1] if idx + 1 < len(body_children) else None
            if nxt is None or nxt.tag != qn("w:tbl"):
                continue
            prev = prev_text_para_before(idx)
        else:
            prv = body_children[idx - 1] if idx > 0 else None
            if prv is None or prv.tag != qn("w:p") or not _para_has_image(Paragraph(prv, doc)):
                continue
            prev = prev_text_para_before(idx - 1)
        if prev is not None:
            changed += append_ref(prev, label, num)
    return changed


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


def _force_code_run(r_elem, parent_para):
    """Cod: Courier New 10 pt, negru (fără a atinge imaginile)."""
    run = Run(r_elem, parent_para)
    run.font.name = CODE_FONT
    run.font.size = Pt(10.0)
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = _ensure_rpr(r_elem)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        _insert_rpr_child(rPr, rFonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(a), CODE_FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rFonts.attrib.pop(qn(a), None)
    sz = _get_or_make_rpr_child(rPr, "w:sz")
    sz.set(qn("w:val"), "20")  # 10 pt
    szCs = _get_or_make_rpr_child(rPr, "w:szCs")
    szCs.set(qn("w:val"), "20")
    _set_lang_in_rpr(rPr)


def _ancestor_para(r_elem, doc):
    el = r_elem.getparent()
    while el is not None and el.tag != qn("w:p"):
        el = el.getparent()
    return Paragraph(el, doc) if el is not None else None


# ş ţ cu sedilă (turcă) -> ș ț cu virgulă dedesubt (română corectă, U+0219/U+021B)
_CEDILLA_TO_COMMA = str.maketrans({"\u015f": "\u0219", "\u015e": "\u0218",
                                   "\u0163": "\u021b", "\u0162": "\u021a"})
# limbi în care sedila e corectă: textul lor rămâne neatins
_CEDILLA_LANGS = ("tr", "az", "ku", "tk", "gag")


def _text_roots(doc):
    """Corpul, antetele/subsolurile tuturor secțiunilor și notele de subsol."""
    roots, seen = [doc.element.body], set()
    for section in doc.sections:
        for part in (section.header, section.first_page_header, section.even_page_header,
                     section.footer, section.first_page_footer, section.even_page_footer):
            try:
                el = part._element
            except Exception:
                log.debug("antet/subsol inaccesibil", exc_info=True)
                continue
            if id(el) not in seen:
                seen.add(id(el))
                roots.append(el)
    for rel in doc.part.rels.values():
        if rel.reltype.endswith(("/footnotes", "/endnotes")):
            try:
                roots.append(rel.target_part.element)
            except AttributeError:
                log.debug("note fără XML parsat", exc_info=True)
    return roots


def _fix_ro_diacritics(doc) -> int:
    """Înlocuiește ş ţ (sedilă) cu ș ț (virgulă) în tot documentul.
    Textul marcat turcă/azeră etc. (w:lang) nu se schimbă."""
    changed = 0
    for root in _text_roots(doc):
        for r in root.iter(qn("w:r")):
            rpr = r.find(qn("w:rPr"))
            lang = rpr.find(qn("w:lang")) if rpr is not None else None
            val = (lang.get(qn("w:val")) or "").lower() if lang is not None else ""
            if val.split("-")[0] in _CEDILLA_LANGS:
                continue
            for t in r.iter(qn("w:t")):
                if t.text:
                    new = t.text.translate(_CEDILLA_TO_COMMA)
                    if new != t.text:
                        changed += sum(1 for a, b in zip(t.text, new, strict=True) if a != b)
                        t.text = new
    return changed


def _set_doc_language(doc):
    """Limba ro-RO peste tot (verificare ortografie): docDefaults, TOATE
    stilurile (Heading incluse — fără ea Word arată limba moștenită en-US
    și subliniază tot textul românesc), toate run-urile din corp/antete/
    subsoluri/prima pagină (inclusiv cele din sdt/txbxContent, invizibile
    pentru iter_all_paragraphs) și marcajele de paragraf (pPr/rPr).
    Run-urile cu imagini nu se ating; run-urile de cod își păstrează
    fontul monospace, primesc doar limba. Dimensiunile/boldul existente
    se păstrează (doar fontul TNR + culoarea neagră + limba)."""
    # --- docDefaults ---
    try:
        dd = doc.styles.element.find(qn("w:docDefaults"))
        if dd is not None:
            rd = dd.find(qn("w:rPrDefault"))
            if rd is not None:
                _set_lang_in_rpr(_ensure_rpr(rd))
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- toate stilurile ---
    try:
        for style in doc.styles:
            try:
                _set_lang_in_rpr(_ensure_rpr(style.element))
            except Exception:
                log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- sweep XML: corp + antete/subsoluri (toate secțiunile) ---
    roots = [doc.element.body]
    seen = set()
    for section in doc.sections:
        for part in (section.header, section.first_page_header,
                     section.footer, section.first_page_footer):
            try:
                if part is None or id(part._element) in seen:
                    continue
                seen.add(id(part._element))
                roots.append(part._element)
            except Exception:
                log.debug("ignorat", exc_info=True)
    for root_el in roots:
        if root_el is None:
            continue
        # marcaje de paragraf (pPr/rPr) — afectează textul tastat ulterior
        for p_el in root_el.iter(qn("w:p")):
            pPr = p_el.find(qn("w:pPr"))
            if pPr is not None:
                mark = pPr.find(qn("w:rPr"))
                if mark is not None:
                    _set_lang_in_rpr(mark)
        for r_el in root_el.iter(qn("w:r")):
            if _run_has_image(r_el):
                continue  # PROTECȚIE IMAGINI
            existing = _run_font_name(r_el)
            if existing and CODE_FONT_RE.search(existing):
                _set_lang_in_rpr(_ensure_rpr(r_el))  # codul rămâne monospace
            else:
                _output_run_font(r_el, _ancestor_para(r_el, doc),
                                 size=None, bold=None, black=True)


def _format_bibliography(doc, line_spacing=1.5) -> int:
    """După titlul 'Bibliografie': numerotare secvențială [1], [2], … (dacă
    intrările arată a referințe numerice), DOI normalizat la https://doi.org/…,
    fără alineat, indent suspendat 1 cm, justified. Reformatarea completă
    SM ISO 690:2022 a fiecărei intrări rămâne manuală."""
    changed = 0
    in_bib = False
    entries = []
    for p in doc.paragraphs:
        text = _para_full_text(p).strip()
        lvl = heading_level(p)
        if lvl or not text:
            if lvl:
                in_bib = _is_bibliography_heading(text)
            continue
        if in_bib:
            entries.append(p)
    # numerotare: doar dacă intrările arată a sistem numeric (majoritatea au
    # deja [n] sau conțin an/DOI/ISBN/URL); listele alfabetice autor-date rămân.
    if len(entries) >= 2:
        bracketed = sum(1 for p in entries
                        if re.match(r"^\s*\[\d+\]", _para_full_text(p).strip()))
        looks_ref = sum(1 for p in entries
                        if re.search(r"\b(19|20)\d{2}\b|doi|isbn|issn|https?://|www\.",
                                     _para_full_text(p), re.IGNORECASE))
        renumber_bracket = bracketed >= max(1, len(entries) // 2)
        add_numbers = (not renumber_bracket and bracketed == 0
                       and looks_ref >= 0.5 * len(entries))
        if renumber_bracket or add_numbers:
            for n, p in enumerate(entries, start=1):
                ts = [t for t in p._p.iter(qn("w:t")) if t.text and t.text.strip()]
                if not ts:
                    continue
                first = ts[0]
                old = first.text or ""
                if renumber_bracket:
                    new, _nsub = re.subn(r"^\s*\[\d+\]\s*", f"[{n}] ", old)
                    if not _nsub:  # n-avea prefix numeric în primul fragment
                        new = f"[{n}] " + old.lstrip()
                else:
                    new = f"[{n}] " + old.lstrip()
                if new != old:
                    first.text = new
                    changed += 1
    for p in entries:
        for t in p._p.iter(qn("w:t")):
            if not t.text:
                continue
            new = re.sub(r"(?i)\bdoi:\s*(10\.\d{4,9}/[^\s\]\)]+)", r"https://doi.org/\1", t.text)
            new = re.sub(r"https://doi\.org/https?://doi\.org/", "https://doi.org/", new)
            if new != t.text:
                t.text = new
                changed += 1
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.left_indent = Cm(1.0)
        pf.first_line_indent = Cm(-1.0)  # indent suspendat
        pf.line_spacing = line_spacing
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        changed += 1
    return changed


def apply_rm_standard(doc, strict=False, add_toc=True, preset=None, header_text=None,
                      stats=None, profile=None):
    """profile: FormatProfile (font, dimensiuni, interlinie, alineat, margini).
    Fără el se folosește profilul inclus cu id-ul `preset` (compatibil cu
    apelurile vechi). stats (opțional): dict completat cu numărul de
    modificări pe pași, afișat în interfață ca listă „Ce s-a schimbat”."""
    if stats is None:
        stats = {}
    if profile is None:
        if preset is None:
            preset = "usm" if strict else "universal"  # compatibilitate cu apelurile vechi
        profile = builtin_profile(preset)
    with using_font(profile.font):
        _apply_rm_standard(doc, add_toc, header_text, stats, profile)


def _apply_rm_standard(doc, add_toc, header_text, stats, profile):
    # primul pas: formatarea de mai jos pune ro-RO pe run-uri și ar ascunde
    # limba originală (textul turcesc își păstrează sedila)
    stats["diacritics"] = _fix_ro_diacritics(doc)
    _strip_watermarks(doc)  # watermark plutitor detectat automat, orice document
    _remove_empty_paragraphs(doc)
    _clean_metadata(doc)  # rsid + date template + customXml (înainte de formatare)
    _clean_theme_and_fonts(doc)  # tema -> TNR/negru (fontTable la final, după sweep)
    # --- Titluri: curățare text + numerotare; legendе în poziția corectă ---
    stats["headings"] = _prepare_headings(doc)
    stats["captions_moved"] = _fix_captions(doc)
    stats["captions_renumbered"] = _renumber_captions(doc)
    stats["object_references"] = _ensure_object_references(doc)

    # --- Pagină: A4; margini după preset (stânga/dreapta/sus/jos, în mm).
    # Sursa presetului „Colegiul Tehnic Feroviar”: «Model Raport proiect»,
    # IP Colegiul Tehnic Feroviar din Bălți (30/10/20/20 mm).
    lm_mm, rm_mm, tm_mm, bm_mm = profile.margins
    spacing = profile.line_spacing
    def _hf_distance(margin_mm):
        # 10 mm, dar obligatoriu < margine − 8 mm (distața originală de
        # 12.49 mm cu margine 20/25.4 mm înghesuia antetul de marginea paginii)
        limit = margin_mm - 8.0
        return 10.0 if 10.0 < limit else max(1.0, limit - 2.0)

    for section in doc.sections:
        # secțiunile landscape (anexe/tabele late) își păstrează orientarea
        _landscape = False
        try:
            _landscape = bool(section.page_width and section.page_height
                              and section.page_width > section.page_height)
        except Exception:
            log.debug("ignorat", exc_info=True)
        section.page_width = Mm(297) if _landscape else Mm(210)
        section.page_height = Mm(210) if _landscape else Mm(297)
        section.left_margin = Mm(lm_mm)
        section.right_margin = Mm(rm_mm)
        section.top_margin = Mm(tm_mm)
        section.bottom_margin = Mm(bm_mm)
        section.header_distance = Mm(_hf_distance(tm_mm))
        section.footer_distance = Mm(_hf_distance(bm_mm))

    # --- Stil implicit Normal ---
    try:
        normal = doc.styles["Normal"]
        normal.font.name = doc_font()
        normal.font.size = Pt(profile.size)
        normal.font.color.rgb = RGBColor(0, 0, 0)
    except Exception:
        log.debug("ignorat", exc_info=True)

    # --- Stiluri Heading: TNR negru (fără ele, titlurile rămân albastre
    # Calibri din tema documentului AI ori de câte ori lipsește formatarea
    # directă pe run; Heading 2/3 lipsă se creează în bucla de paragrafe) ---
    for _lvl, _sz in ((1, profile.h1_size), (2, profile.h2_size), (3, profile.h2_size)):
        try:
            _hs = doc.styles[f"Heading {_lvl}"]
            _hs.font.name = doc_font()
            _hs.font.size = Pt(_sz)
            _hs.font.bold = True
            _hs.font.italic = (_lvl >= 3)
            _hs.font.color.rgb = RGBColor(0, 0, 0)
        except Exception:
            log.debug("ignorat", exc_info=True)

    # --- Paragrafe ---
    in_table = {p._p for t in iter_all_tables(doc)
                for p in iter_table_paragraphs(t)}
    body_paras = list(doc.paragraphs)
    first_head = next((i for i, p in enumerate(body_paras) if heading_level(p)),
                      len(body_paras))
    # paragrafele imediat după un page-break explicit (foaia de titlu, TOC)
    _preceded_by_break = set()
    for _bi, _bp in enumerate(body_paras[:-1]):
        if any(br.get(qn("w:type")) == "page" for br in _bp._p.iter(qn("w:br"))):
            _preceded_by_break.add(body_paras[_bi + 1]._p)
    _seen_h1 = False

    for pi, p in enumerate(iter_all_paragraphs(doc)):
        if p._p in in_table:
            continue  # paragrafele din tabele se formează separat, mai jos
        pf = p.paragraph_format
        lvl = heading_level(p)
        text = p.text.strip()
        has_img = any(_run_has_image(r) for r in p._p.iter(qn("w:r")))

        if lvl:
            _strip_leading_manual_indent(p)
            # H1: 14pt bold, MAJUSCULE, centrat | H2: 12pt bold, stânga |
            # H3+: 12pt bold + italic, stânga. Interval: 12pt înainte / 6pt după.
            # Stilul se aliniază nivelului dedus din numerotare ('3.1.' ->
            # Heading 2): Word generează CUPRINS-ul după stilul titlului,
            # nu după w:outlineLvl direct pe paragraf.
            if lvl <= 6:
                try:
                    try:
                        want = doc.styles[f"Heading {lvl}"]
                    except KeyError:
                        # documentul AI nu definește Heading 2 (doar Heading 1)
                        from docx.enum.style import WD_STYLE_TYPE
                        want = doc.styles.add_style(f"Heading {lvl}",
                                                    WD_STYLE_TYPE.PARAGRAPH)
                        want.base_style = doc.styles["Normal"]
                        want.font.name = doc_font()
                        want.font.size = Pt(profile.h1_size if lvl == 1 else profile.h2_size)
                        want.font.bold = True
                        want.font.color.rgb = RGBColor(0, 0, 0)
                    if p.style is None or p.style.name != want.name:
                        p.style = want
                except Exception:
                    log.debug("ignorat", exc_info=True)
            if lvl == 1:
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                size = profile.h1_size
                raw = text
                if raw and raw != raw.upper() and not _is_title_page_text(raw):
                    _set_para_text(p, raw.upper())
            else:
                pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
                size = profile.h2_size
            pf.line_spacing = spacing
            pf.space_before = Pt(12)
            pf.space_after = Pt(6)
            pf.keep_with_next = True
            # ghiduri RM: capitolele (H1) fără alineat; H2/H3 cu alineat 1,25cm
            pf.first_line_indent = Cm(0) if lvl == 1 else Cm(profile.indent_cm)
            pf.left_indent = Cm(0)
            if lvl == 1:
                # fiecare capitol începe pe pagină nouă; elementele structurale
                # (Introducere/Concluzii/Bibliografie/Anexe) la fel, chiar dacă
                # sunt primul H1 — decât dacă urmează deja un page-break propriu
                if (_seen_h1 or _is_structural_heading_text(text)) \
                        and p._p not in _preceded_by_break:
                    pf.page_break_before = True
                _seen_h1 = True
            _set_outline_level(p, lvl)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=size, bold=True, black=True)
                # H1/H2 fără italic; H3+ cu italic
                run = Run(r, p)
                run.font.italic = (lvl >= 3)
        elif has_img:
            # Paragraf imagine: centrat, alineat 0, keep_with_next (rămâne lângă "Fig. X.")
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            pf.keep_with_next = True
        elif pi < first_head and not _para_is_code(p) and (
                first_head < len(body_paras) or _is_title_page_text(text)):
            # Pagina de titlu (până la primul titlu): TNR 14, bold, centrat, alineat 0.
            # Garda „first_head < len(...)”: într-un document FĂRĂ niciun titlu,
            # first_head == len(body_paras), iar ramura asta formata TOT corpul
            # ca pagină de titlu (centrat/bold/14pt) — textul normal trebuie să
            # ajungă în ramura „Text normal” de mai jos.
            # Foaia de titlu generată de aplicație rămâne cu interlat single (nu 1.5).
            pPr_el = p._p.pPr
            ps_el = pPr_el.find(qn("w:pStyle")) if pPr_el is not None else None
            gen_title = (ps_el is not None
                         and ps_el.get(qn("w:val")) == TITLE_PAGE_STYLE)
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.line_spacing = 1.0 if gen_title else spacing
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=profile.h1_size, bold=True, black=True)
        elif text and CAPTION_RE.match(text):
            # Legendă (Figura 1.2 / Tabelul 1.2): centrată, TNR 12, NU bold, alineat 0
            _strip_leading_manual_indent(p)
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            # figuri: legendа e DUPĂ imagine (nu se lipește de următorul paragraf);
            # tabele: titlul e ÎNAINTE de tabel (rămâne lipit de el)
            pf.keep_with_next = not CAPTION_FIG_RE.match(text)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=profile.size, bold=False, black=True)
        elif text and _para_is_code(p):
            # Cod: Courier New 10pt, stânga, interlat 1.0, fără alineat
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _force_code_run(r, p)
        else:
            # Text normal: TNR 12, negru, justified, 1.5, 0/0pt, alineat 1.25cm
            _strip_leading_manual_indent(p)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.line_spacing = spacing
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            if not _is_list_paragraph(p):
                pf.first_line_indent = Cm(profile.indent_cm)
                pf.left_indent = Cm(0)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                # bold/italic existente rămân păstrate în textul normal
                _output_run_font(r, p, size=profile.size, bold=None, black=True)

    # --- Tabele: TNR 10pt negru, single spacing, alineat 0 ---
    for table in iter_all_tables(doc):
        _normalize_table_bw(doc, table)  # fără culori: Table Grid + zero umbrire
        _set_table_borders(table)
        for p in iter_table_paragraphs(table):
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.first_line_indent = Cm(0)
            for r in list(p._p.iter(qn("w:r"))):
                if _run_has_image(r):
                    continue
                _output_run_font(r, p, size=profile.table_size, bold=None, black=True)

    # --- Antete/subsoluri: TNR negru păstrând alinierea și dimensiunea
    # existente (ex. 8pt), single spacing, space 0, snapToGrid=false —
    # ÎNAINTE de numerotarea paginilor. Subsolul e apoi refăcut cu PAGE.
    _format_header_footer(doc, header_text=header_text)

    # --- Cuprins (TOC) + numerotare pagini + limbă ro-RO + bibliografie ---
    stats["toc"] = insert_toc(doc) if add_toc else 0
    _add_page_numbers(doc)
    _set_doc_language(doc)
    stats["bibliography"] = _format_bibliography(doc, spacing)
    stats["preset"] = profile.id
    stats["profile"] = profile.label()
    # Curățare profundă styles.xml (după TOC — stilurile TOC sunt păstrate
    # explicit în _prune_unused_styles): normalizare + tăiere nefolosite,
    # apoi fontTable ajunge să vadă doar fonturile documentului real.
    _normalize_all_styles(doc)
    _prune_unused_styles(doc)
    _prune_unused_numbering(doc)
    _clean_styles_with_effects(doc)
    _clean_theme_and_fonts(doc, clean_font_table=True)  # fonturi nefolosite după sweep
    _set_image_alt_texts(doc)


def _set_table_header_repeat(table):
    """Primul rând se repetă pe paginile următoare (w:tblHeader), iar rândurile
    nu se rup între pagini (w:cantSplit) — cerințe uzuale pentru tabele lungi."""
    try:
        rows = list(table.rows)
    except Exception:
        return
    for idx, row in enumerate(rows):
        try:
            trPr = row._tr.get_or_add_trPr()
        except Exception:
            continue
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if idx == 0 and len(rows) > 1:
            th = trPr.find(qn("w:tblHeader"))
            if th is None:
                th = OxmlElement("w:tblHeader")
                trPr.append(th)
            th.set(qn("w:val"), "true")


def _set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")        # 4/8 pt = 0.5 pt
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)
    _set_table_header_repeat(table)
