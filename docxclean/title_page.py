"""Generatorul foii de titlu (Model Raport proiect, CTF Bălți)."""

import os
from datetime import datetime

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph

from .config import FONT_MAIN, LANG_RO, TITLE_DEFAULTS, TITLE_PAGE_STYLE, XML_SPACE, log
from .pipeline import save_document
from .rm_standard import _is_title_page_text, _make_page_break_para, _para_full_text, heading_level
from .xml_utils import _ensure_rpr, _run_has_image, _set_lang_in_rpr

# ---------------------------------------------------------------------------
# Foaia de titlu (generator) — Model Raport proiect,
# IP Colegiul Tehnic Feroviar din Bălți
# ---------------------------------------------------------------------------

_TITLE_SZ_HALF = "28"  # 14 pt (jumătăți de punct)


def _norm_ro(s: str) -> str:
    """Normalizare diacritice pentru potrivire (ț/ţ, ș/ş)."""
    return (s or "").lower().translate(str.maketrans({"ț": "ţ", "ș": "ş"}))


def _title_pPr(style_name=None):
    pPr = OxmlElement("w:pPr")
    if style_name:
        ps = OxmlElement("w:pStyle"); ps.set(qn("w:val"), style_name); pPr.append(ps)
    spc = OxmlElement("w:spacing")
    spc.set(qn("w:before"), "0"); spc.set(qn("w:after"), "0")
    spc.set(qn("w:line"), "240"); spc.set(qn("w:lineRule"), "auto")  # interlat single
    pPr.append(spc)
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); pPr.append(jc)
    return pPr


def _title_rPr():
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(a), FONT_MAIN)  # Times New Roman
    rPr.append(rFonts)
    rPr.append(OxmlElement("w:b"))
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), _TITLE_SZ_HALF); rPr.append(sz)
    szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), _TITLE_SZ_HALF); rPr.append(szCs)
    c = OxmlElement("w:color"); c.set(qn("w:val"), "000000"); rPr.append(c)
    lang = OxmlElement("w:lang"); lang.set(qn("w:val"), LANG_RO)  # ro-RO
    rPr.append(lang)
    return rPr


def _make_title_para(text: str = ""):
    """Paragraf de titlu: TNR 14 pt, bold, centrat, interlat single."""
    p = OxmlElement("w:p")
    pPr = _title_pPr(style_name=TITLE_PAGE_STYLE)
    p.append(pPr)
    if text:
        r = OxmlElement("w:r")
        r.append(_title_rPr())
        t = OxmlElement("w:t")
        t.text = text
        if text.startswith(" ") or text.endswith(" "):
            t.set(XML_SPACE, "preserve")
        r.append(t)
        p.append(r)
    else:
        pPr.append(_title_rPr())  # rPr din pPr — linia goală păstrează înălțimea 14 pt
    return p


def _ensure_title_style(doc):
    """Creează stilul paragrafelor foii de titlu (dacă nu există deja)."""
    try:
        from docx.enum.style import WD_STYLE_TYPE
        try:
            doc.styles.add_style(TITLE_PAGE_STYLE, WD_STYLE_TYPE.PARAGRAPH)
        except ValueError:
            pass  # există deja
        st = doc.styles[TITLE_PAGE_STYLE]
        try:
            st._element.set(qn("w:styleId"), TITLE_PAGE_STYLE)  # pStyle -> styleId
        except Exception:
            log.debug("ignorat", exc_info=True)
        st.base_style = doc.styles["Normal"]
        st.font.name = FONT_MAIN
        st.font.size = Pt(14)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        _set_lang_in_rpr(_ensure_rpr(st.element))
    except Exception:
        log.debug("ignorat", exc_info=True)


def title_page_lines(fields: dict) -> list:
    """Rândurile foii de titlu, în ordine (folosite și de previzualizarea din
    interfață). Câmpurile lipsă iau valorile implicite din TITLE_FIELDS, deci
    apelurile vechi (fără instituție/tip/oraș) dau același rezultat ca înainte."""
    f = {**TITLE_DEFAULTS, **{k: v for k, v in fields.items() if v}}
    return [
        # ș/ț cu virgulă (U+0219/U+021B), ortografia corectă română;
        # ş/ţ cu sedilă rămân recunoscute la detectare prin _norm_ro
        "Ministerul Educației și Cercetării al Republicii Moldova",
        f["institutia"],
        "", "",
        f["tip_lucrare"].upper(),
        f["subtitlu"],
        "",
        f"TEMA: {f['tema']}",
        "", "",
        f"Specialitatea: {f['specialitatea']}",
        f"Calificarea: {f['calificarea']}",
        "", "",
        f"Efectuat: {f['efectuat']}",
        f"Grupa: {f['grupa']}",
        "",
        f"Verificat: {f['verificat']}",
        "",
        f"Nota: {f['nota']}",
        "", "",
        # orașul și anul jos pe pagină, cerut de «Model Raport proiect»
        f"{f['orasul']}, {f['anul'] or datetime.now().year}",
    ]


def build_title_page_paragraphs(fields: dict):
    """Paragrafele foii de titlu; ultimul element = page break."""
    paras = [_make_title_para(t) for t in title_page_lines(fields)]
    paras.append(_make_page_break_para())  # după titlu — pagină nouă
    return paras


def doc_has_title_page(doc) -> bool:
    """Heuristică: primele paragrafe conțin 'Ministerul Educației' / 'IP Colegiul' /
    'Universitatea' (foaia de titlu a altei instituții trebuie și ea înlocuită,
    altfel documentul ajunge cu două foi de titlu)."""
    for p in doc.paragraphs[:15]:
        t = _norm_ro(_para_full_text(p)).strip()
        if ("ministerul educa" in t or t.startswith("ip colegiul")
                or t.startswith("universitatea")):
            return True
    return False


def _looks_like_title_line(text: str) -> bool:
    t = _norm_ro(text).strip()
    if not t:
        return True
    return (_is_title_page_text(text) or "raport" in t or "proiect" in t
            or "republicii moldova" in t or "colegiul" in t or "universitatea" in t)


# câte paragrafe poate avea cel mult o foaie de titlu (cu rânduri goale)
_TITLE_PAGE_MAX_PARAS = 45


def _title_page_end(doc):
    """Indexul paragrafului cu page break care încheie foaia de titlu, dacă
    până la el sunt doar paragrafe simple (fără titluri, tabele, imagini)."""
    for idx, child in enumerate(list(doc.element.body)[:_TITLE_PAGE_MAX_PARAS]):
        if child.tag != qn("w:p") or _run_has_image(child):
            return None
        if heading_level(Paragraph(child, doc)):
            return None
        if any(br.get(qn("w:type")) == "page" for br in child.iter(qn("w:br"))):
            return idx
    return None


def remove_title_page(doc) -> int:
    """Șterge paragrafele foii de titlu de la începutul documentului,
    până la (și inclusiv) primul page break.

    Dacă page break-ul e aproape și înaintea lui nu e conținut (titlu, tabel,
    imagine), se șterge tot blocul: așa dispar și rândurile pe care euristica
    pe cuvinte nu le recunoaște („Grupa”, o instituție sau un tip de lucrare
    scrise de utilizator). Altfel, ștergere rând cu rând, cu oprire la primul
    titlu sau la primul paragraf care nu arată ca pagină de titlu."""
    body = doc.element.body
    end = _title_page_end(doc)
    if end is not None:
        for child in list(body)[:end + 1]:
            body.remove(child)
        return end + 1
    removed = 0
    for child in list(body):
        if child.tag != qn("w:p"):
            break
        para = Paragraph(child, doc)
        if heading_level(para):
            break  # începe conținutul real (titlu) — nu se atinge
        text = _para_full_text(para)
        if text.strip() and not _looks_like_title_line(text):
            break
        has_break = any(br.get(qn("w:type")) == "page" for br in child.iter(qn("w:br")))
        if _run_has_image(child):
            break  # protecție imagini: nu ștergem paragrafe cu imagini
        child.getparent().remove(child)
        removed += 1
        if has_break:
            break  # sfârșitul paginii de titlu
    return removed


def insert_title_page(doc, fields: dict) -> int:
    """Inserează foaia de titlu la începutul documentului + page break."""
    _ensure_title_style(doc)
    els = build_title_page_paragraphs(fields)
    body = doc.element.body
    for el in reversed(els):
        body.insert(0, el)
    # pagina de titlu nu se numerotează (aceeași convenție ca la numerotare)
    try:
        for section in doc.sections:
            section.different_first_page_header_footer = True
            if section.first_page_footer is not None:
                section.first_page_footer.is_linked_to_previous = False
    except Exception:
        log.debug("ignorat", exc_info=True)
    return len(els)


def apply_title_page(src_path: str, fields: dict, replace_if_exists=True):
    """Deschide documentul, înlocuiește (opțional) titlul existent, inserează
    foaia de titlu și salvează ca *_Curat.docx.
    Returnează (out_path, actiune); actiune in {'inserted','replaced','exists'}."""
    if not os.path.isfile(src_path):
        raise ValueError(f"Fișierul nu există: {src_path}")
    if not os.path.splitext(src_path)[1].lower() == ".docx":
        raise ValueError("Doar fișierele .docx sunt suportate.")
    doc = Document(src_path)
    had_title = doc_has_title_page(doc)
    if had_title and not replace_if_exists:
        return None, "exists"
    if had_title:
        remove_title_page(doc)
    insert_title_page(doc, fields)
    return save_document(doc, src_path), ("replaced" if had_title else "inserted")
