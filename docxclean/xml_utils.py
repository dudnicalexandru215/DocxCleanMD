"""Utilitare OOXML: rPr/pPr, metadate, stiluri, teme, watermark-uri, iterare paragrafe."""

import re
from datetime import datetime, timezone

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.run import Run

from .config import (
    CAPTION_FIG_RE,
    doc_font,
    LANG_RO,
    PPR_JUNK_TAGS,
    RPR_JUNK_TAGS,
    TITLE_PAGE_STYLE,
    log,
)

# nsmap-ul python-docx nu contine prefixele VML/Office folosite de Word in
# documentele reale (w:pict cu v:shape/v:textpath/v:textbox/v:imagedata —
# casete-text, watermark-uri, sigle, semnaturi). Fara inregistrare, orice
# qn("v:...") arunca KeyError 'v' si _strip_watermarks crapa toata curatarea
# (verificat: document cu un pict VML simplu esua la procesare). Le adaugam
# noi, cu URI-urile standard, inainte de orice procesare.
try:
    from docx.oxml.ns import nsmap as _docx_nsmap
    _docx_nsmap.setdefault("v", "urn:schemas-microsoft-com:vml")
    _docx_nsmap.setdefault("o", "urn:schemas-microsoft-com:office:office")
    _docx_nsmap.setdefault(
        "wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape")
    _docx_nsmap.setdefault(
        "mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
except Exception:
    log.debug("ignorat", exc_info=True)
# ---------------------------------------------------------------------------
# Utilitare XML
# ---------------------------------------------------------------------------


def _run_has_image(r_elem) -> bool:
    """PROTECȚIE IMAGINI: un run cu w:drawing sau w:pict nu se atinge niciodată."""
    return (r_elem.find(qn("w:drawing")) is not None
            or r_elem.find(qn("w:pict")) is not None)


def _get_or_make(parent, tag_name: str):
    el = parent.find(qn(tag_name))
    if el is None:
        el = OxmlElement(tag_name)
        parent.append(el)
    return el


def _strip_junk(container):
    """Șterge dintr-un rPr/pPr toate elementele-decor din listele de junk."""
    if container is None:
        return
    tags_rpr = [qn(t) for t in RPR_JUNK_TAGS]
    tags_ppr = [qn(t) for t in PPR_JUNK_TAGS]
    for child in list(container):
        if child.tag in tags_rpr or child.tag in tags_ppr:
            container.remove(child)


# Ordinea elementelor în CT_RPr (schema OOXML) — inserarea unui element nou
# trebuie să respecte această secvență, altfel Word ignoră/repară proprietatea.
_RPR_ORDER = (
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps",
    "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow",
    "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish",
    "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position",
    "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
    "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
    "w:eastAsiaLayout", "w:specVanish", "w:oMath",
)
_RPR_ORDER_IDX = {t: i for i, t in enumerate(_RPR_ORDER)}


def _insert_rpr_child(rPr, el):
    """Inserează el în rPr la poziția cerută de schema CT_RPr."""
    idx = _RPR_ORDER_IDX.get(el.tag)
    if idx is None:
        rPr.append(el)
        return el
    for child in rPr:
        cidx = _RPR_ORDER_IDX.get(child.tag)
        if cidx is not None and cidx > idx:
            child.addprevious(el)
            return el
    rPr.append(el)
    return el


def _ensure_rpr(container):
    """w:rPr existent sau nou, inserat corect pentru w:r / w:pPr / w:style."""
    rPr = container.find(qn("w:rPr"))
    if rPr is not None:
        return rPr
    try:
        return container.get_or_add_rPr()
    except Exception:
        log.debug("ignorat", exc_info=True)
    rPr = OxmlElement("w:rPr")
    if container.tag == qn("w:r"):
        container.insert(0, rPr)  # rPr e primul copil al lui w:r
    elif container.tag == qn("w:pPr"):
        anchor = container.find(qn("w:sectPr"))
        if anchor is not None:
            anchor.addprevious(rPr)
        else:
            container.append(rPr)
    else:  # w:style: rPr urmează după pPr
        anchor = container.find(qn("w:pPr"))
        if anchor is not None:
            anchor.addnext(rPr)
        else:
            container.append(rPr)
    return rPr


def _set_lang_in_rpr(rPr, value=LANG_RO):
    """w:lang ro-RO, order-safe: înainte de eastAsiaLayout/specVanish/oMath
    (un simplu append la final încălca secvența CT_RPr și Word o ignora)."""
    if rPr is None:
        return
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        _insert_rpr_child(rPr, lang)
    lang.set(qn("w:val"), value)
    for attr in ("w:eastAsia", "w:bidi"):
        lang.attrib.pop(qn(attr), None)


def _get_or_make_rpr_child(rPr, tag_name: str):
    el = rPr.find(qn(tag_name))
    if el is None:
        el = OxmlElement(tag_name)
        _insert_rpr_child(rPr, el)
    return el


def _strip_watermarks(doc):
    """Șterge watermark-urile detectate automat, indiferent de document:
    - elementul w:background al documentului;
    - forme plutitoare (wp:anchor) cu text în antete/subsoluri/corp
      (behindDoc sau în header/footer) — ștampila clasică de tip „DRAFT”;
    - w:pict VML cu v:textpath/v:textbox (fără imagine) — tot watermark.
    Imaginile inline (sigle, capturi) NU se ating. Antetul-paragraf normal
    (run-uri obișnuite) nu e watermark și nu se șterge aici."""
    removed = 0
    bg = doc.element.find(qn("w:background"))
    if bg is not None:
        doc.element.remove(bg)
        removed += 1
    roots = [doc.element.body]
    for section in doc.sections:
        for part in (section.header, section.first_page_header,
                     section.footer, section.first_page_footer):
            try:
                if part is not None:
                    roots.append(part._element)
            except Exception:
                log.debug("ignorat", exc_info=True)
    for root_el in roots:
        if root_el is None:
            continue
        is_hf = root_el is not doc.element.body
        targets = []
        for dr in root_el.iter(qn("w:drawing")):
            anchor = None
            for el in dr.iter():
                if el.tag.endswith("}anchor"):
                    anchor = el
                    break
            if anchor is None:
                continue  # inline -> imagine legitimă
            has_text = any((t.text or "").strip() for t in dr.iter(qn("w:t")))
            if not has_text:
                continue
            behind = anchor.get("behindDoc") in ("1", "true", "on")
            if behind or is_hf:
                targets.append(dr)
        for pict in root_el.iter(qn("w:pict")):
            has_img = pict.find(".//" + qn("v:imagedata")) is not None
            has_textmark = (pict.find(".//" + qn("v:textpath")) is not None
                            or pict.find(".//" + qn("v:textbox")) is not None)
            if has_textmark and not has_img:
                targets.append(pict)
        for el in targets:
            tgt = el
            parent = el.getparent()
            if parent is not None and parent.tag.endswith("}AlternateContent"):
                tgt = parent
            if tgt is not None and tgt.getparent() is not None:
                tgt.getparent().remove(tgt)
                removed += 1
    return removed


def _normalize_table_bw(doc, table):
    """Tabel alb-negru indiferent de document: stil fără culori + fără
    umbrire directă. Tabelele AI folosesc des stiluri colorate
    (ex. „Light Shading Accent 1” cu fill albastru) — ștergerea w:shd
    direct nu ajunge, stilul însuși trebuie înlocuit cu „Table Grid”.
    Bordurile (negre, simple) se setează separat, în _set_table_borders."""
    tbl = table._tbl
    try:
        grid_id = doc.styles["Table Grid"].style_id
    except Exception:
        grid_id = None
    tblPr = tbl.tblPr
    st = tblPr.find(qn("w:tblStyle")) if tblPr is not None else None
    if grid_id:
        if st is None:
            st = OxmlElement("w:tblStyle")
            tblPr.insert(0, st)
        st.set(qn("w:val"), grid_id)
        # nici stilul Table Grid nu trebuie să aibă umbrire proprie remanentă
        try:
            gel = doc.styles["Table Grid"].element
            for shd in list(gel.iter(qn("w:shd"))):
                shd.getparent().remove(shd)
        except Exception:
            log.debug("ignorat", exc_info=True)
    elif st is not None:
        tblPr.remove(st)
    # umbrire directă: tblPr / trPr / tcPr (celule, rânduri, tabel întreg)
    for holder in list(tbl.iter()):
        if holder.tag in (qn("w:tblPr"), qn("w:trPr"), qn("w:tcPr")):
            for shd in list(holder.iter(qn("w:shd"))):
                shd.getparent().remove(shd)


def _sweep_session_ids(doc) -> int:
    """Măturare pe TOATE părțile XML ale pachetului (corp, stiluri, setări,
    antete/subsoluri, footnotes, endnotes, comments): șterge identificatorii
    de sesiune și artefactele de randare pe care Word/python-docx le lasă în
    fișier — atributele w14:paraId/w14:textId (textId identic „77777777" la
    toate paragrafele e el însuși amprentă de generator), wp14:anchorId/
    editId de pe desene, elementele w:rsid din definițiile de stiluri
    (distincte de atributele w:rsid*), w:lastRenderedPageBreak și
    w:proofErr (Word le regenerează la deschidere/editare). În settings:
    docId-urile persistente (w14/w15) șterse, themeFontLang -> ro-RO fără
    eastAsia, mathFont -> Times New Roman, compatibilityMode -> 15."""
    removed = 0
    _W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    _attr_junk = {"paraId", "textId", "anchorId", "editId"}
    _elem_junk = {"rsid", "rsids", "lastRenderedPageBreak", "proofErr"}
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        parts = []
    for part in parts:
        root_el = getattr(part, "_element", None)
        if root_el is None:
            continue
        pname = str(part.partname).lower()
        is_settings = pname.endswith("settings.xml")
        removals = []
        for el in root_el.iter():
            for attr in list(el.attrib):
                if attr.split("}")[-1] in _attr_junk or attr.startswith(_W + "rsid"):
                    del el.attrib[attr]
                    removed += 1
            if not isinstance(el.tag, str):
                continue
            local = el.tag.split("}")[-1]
            if local in _elem_junk or (is_settings and local == "docId"):
                removals.append(el)
            elif is_settings and local == "themeFontLang":
                el.set(qn("w:val"), LANG_RO)
                el.attrib.pop(qn("w:eastAsia"), None)
            elif is_settings and local == "mathFont":
                for k in list(el.attrib):
                    if k.split("}")[-1] == "val":
                        el.attrib[k] = doc_font()
            elif (is_settings and el.tag == qn("w:compatSetting")
                    and el.get(qn("w:name")) == "compatibilityMode"):
                el.set(qn("w:val"), "15")
        for el in removals:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                removed += 1
    return removed


def _fix_dangling_pstyles(doc) -> int:
    """pStyle-uri din antete/subsoluri care indică stiluri inexistente în
    styles.xml (ex. header2/footer2 din șablon cu val="Header"/"Footer"
    după tăierea stilurilor) -> stilul Normal. Word repară tăcut astfel
    de referințe, dar ele rămân urme vizibile în XML."""
    changed = 0
    try:
        styles_el = doc.styles.element
        valid = {el.get(qn("w:styleId")) for el in styles_el.findall(qn("w:style"))}
        normal_id = None
        for el in styles_el.findall(qn("w:style")):
            nm = el.find(qn("w:name"))
            if nm is not None and (nm.get(qn("w:val")) or "").strip().lower() == "normal":
                normal_id = el.get(qn("w:styleId"))
                break
        if normal_id is None:
            normal_id = "a1" if "a1" in valid else None
    except Exception:
        return 0
    if not normal_id:
        return 0
    roots = []
    try:
        for section in doc.sections:
            for part in (section.header, section.first_page_header,
                         section.footer, section.first_page_footer):
                try:
                    if part is not None and getattr(part, "_element", None) is not None:
                        roots.append(part._element)
                except Exception:
                    log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    for root_el in roots:
        for el in root_el.iter(qn("w:pStyle")):
            if el.get(qn("w:val")) not in valid:
                el.set(qn("w:val"), normal_id)
                changed += 1
    return changed


def _clean_metadata(doc):
    """Amprente de generator dincolo de text: core properties + rsid-uri.
    - created din era template-ului python-docx (2013) -> data modificării;
      modified = acum; last_modified_by aliniat la author (dacă există).
    - toți atributii w:rsid* eliminați din document/stiluri/antete/setări
      și elementul w:rsids din settings șters (Word le regenerează la editare).
    - părțile customXml (ex. surse bibliografice APA goale) orfane prin
      ștergerea relațiilor — nu mai sunt scrise la salvare."""
    try:
        cp = doc.core_properties
        now = datetime.now(timezone.utc)
        # author implicit al template-ului („python-docx”) e tot amprentă:
        # dacă last_modified_by e un nume real, îl promovăm autor
        if (not cp.author or cp.author == "python-docx") and cp.last_modified_by and cp.last_modified_by != "python-docx":
            cp.author = cp.last_modified_by
        if cp.author and cp.last_modified_by != cp.author:
            cp.last_modified_by = cp.author
        # fără nume real în spate (template gol), „python-docx” rămas ca autor
        # e el însuși amprenta generatorului -> golim ambele câmpuri
        if (cp.author or "").strip().lower() == "python-docx":
            cp.author = ""
        if (cp.last_modified_by or "").strip().lower() == "python-docx":
            cp.last_modified_by = ""
        if cp.created is not None and cp.created.year < 2020:
            cp.created = cp.modified or now
        cp.modified = now
        try:
            cp.revision = 1  # contorul moștenit din șablonul generatorului
        except Exception:
            log.debug("ignorat", exc_info=True)
        # „generated by python-docx” din șablonul implicit -> golit
        for _attr in ("comments", "keywords", "category"):
            try:
                _v = getattr(cp, _attr) or ""
                if "python-docx" in _v.lower():
                    setattr(cp, _attr, "")
            except Exception:
                log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # docProps/app.xml: TotalTime 0 și Application șablon sunt amprente la fel
    # de vizibile în fereastra Proprietăți. În plus, contoarele rămân cele din
    # documentul-sursă (Words/Paragraphs nu se potriveau cu conținutul real
    # după curățare) — le RECALCULĂM din textul corpului. TotalTime: intervalul
    # created->modified dacă e plauzibil (1..480 min), altfel estimare din
    # numărul de cuvinte (documentele generate au created cu săptămâni înainte
    # de modified — plafonul vechi de 900 min ieșea rotunjit și suspect).
    # Application -> Microsoft Office Word.
    try:
        from lxml import etree
        _texts = " ".join((t.text or "") for t in doc.element.body.iter(qn("w:t")))
        _words = len(_texts.split())
        _chars_ws = len(_texts)
        _chars = _chars_ws - _texts.count(" ")
        _n_paras = sum(1 for _ in doc.element.body.iter(qn("w:p")))
        _lines = max(_n_paras, -(-_chars_ws // 90)) if _chars_ws else _n_paras
        _h1 = 0
        for _p in doc.paragraphs:
            try:
                _nm = (_p.style.name or "").lower() if _p.style is not None else ""
                _ol = _p._p.pPr.find(qn("w:outlineLvl")) if _p._p.pPr is not None else None
                if _nm in ("heading 1", "title") or (_ol is not None and _ol.get(qn("w:val")) == "0"):
                    _h1 += 1
            except Exception:
                log.debug("ignorat", exc_info=True)
        _mins = max(1, min(480, _words // 15)) if _words else 1
        try:
            if cp.created and cp.modified and cp.modified > cp.created:
                _span = int((cp.modified - cp.created).total_seconds() // 60)
                if 1 <= _span <= 480:
                    _mins = _span
        except Exception:
            log.debug("ignorat", exc_info=True)
        for part in doc.part.package.iter_parts():
            if str(part.partname).lower().endswith("docprops/app.xml"):
                el = etree.fromstring(part.blob)
                _hp_seen = False
                for node in el.iter():
                    local = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
                    if local == "TotalTime":
                        node.text = str(_mins)
                    elif local == "Application":
                        # implicitul template-ului e „Microsoft Macintosh Word” —
                        # pe Windows Word scrie „Microsoft Office Word”
                        node.text = "Microsoft Office Word"
                    elif local == "Words":
                        node.text = str(_words)
                    elif local == "Characters":
                        node.text = str(_chars)
                    elif local == "CharactersWithSpaces":
                        node.text = str(_chars_ws)
                    elif local == "Paragraphs":
                        node.text = str(_n_paras)
                    elif local == "Lines":
                        node.text = str(_lines)
                    elif local == "i4" and not _hp_seen:
                        # primul i4 din HeadingPairs (numărul de titluri nivel 1)
                        _anc = node
                        while _anc is not None and not (isinstance(_anc.tag, str)
                                                        and _anc.tag.split("}")[-1] == "HeadingPairs"):
                            _anc = _anc.getparent()
                        if _anc is not None:
                            node.text = str(_h1)
                            _hp_seen = True
                part._blob = etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # Măturare pe tot pachetul (nu doar corp/stiluri/setări/antete):
    # atribute w:rsid* + elemente w:rsid, paraId/textId, anchorId/editId,
    # lastRenderedPageBreak, proofErr, docId din settings — inclusiv
    # footnotes/endnotes/comments, care altfel rămâneau neatinse.
    _sweep_session_ids(doc)
    _fix_dangling_pstyles(doc)
    # customXml: elimină relațiile către părțile customXml din toate părțile
    try:
        pkg = doc.part.package
        custom = {id(p): p for p in pkg.iter_parts() if "customxml" in str(p.partname).lower()}
        if custom:
            for owner in list(pkg.iter_parts()):
                for rId in list(owner.rels.keys()):
                    rel = owner.rels[rId]
                    if not rel.is_external and id(rel.target_part) in custom:
                        owner.drop_rel(rId)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # thumbnail.jpeg din șablonul python-docx (Word nu îl scrie implicit în docx)
    try:
        pkg = doc.part.package
        for owner in [pkg] + list(pkg.iter_parts()):
            try:
                rids = list(owner.rels.keys())
            except Exception:
                continue
            for rId in rids:
                try:
                    rel = owner.rels[rId]
                    if rel.is_external:
                        continue
                    _tp = str(rel.target_part.partname).lower()
                except Exception:
                    continue
                if "thumbnail" in _tp:
                    try:
                        owner.drop_rel(rId)  # Part-uri obișnuite
                    except Exception:
                        try:
                            del owner.rels[rId]  # Package: Relationships nu are drop_rel
                        except Exception:
                            log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)


def _clean_theme_and_fonts(doc, clean_font_table=False):
    """Tema + fontTable fără amprenta template-ului generator:
    fonturile temei (major/minor latin/ea/cs) -> Times New Roman,
    culorile accent1-6/hlink -> negru. FontTable: păstreazâ doar
    fonturile folosite efectiv în document/stiluri + Times New Roman
    (șterge Cambria/Calibri/MS Mincho etc. nefolosite)."""
    # theme/stylesWithEffects sunt părți blob în python-docx (fără _element
    # parsat) -> le procesăm prin lxml direct pe blob și rescriem _blob.
    try:
        from lxml import etree
        for part in doc.part.package.iter_parts():
            pname = str(part.partname).lower()
            if "theme" not in pname and "styleswitheffects" not in pname:
                continue
            el = etree.fromstring(part.blob)
            changed = False
            for node in el.iter():
                local = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
                if local in ("latin", "ea", "cs") and node.get("typeface") not in (None, doc_font()):
                    node.set("typeface", doc_font())
                    changed = True
                elif local == "font" and node.get("typeface") not in (None, doc_font()):
                    node.set("typeface", doc_font())
                    changed = True
                elif local in ("accent1", "accent2", "accent3", "accent4",
                                 "accent5", "accent6", "hlink"):
                    for clr in node.iter():
                        if isinstance(clr.tag, str) and clr.tag.split("}")[-1] == "srgbClr" and clr.get("val") != "000000":
                            clr.set("val", "000000")
                            changed = True
            if changed:
                part._blob = etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    if not clean_font_table:
        return
    try:
        used = {doc_font()}
        roots = [doc.element, doc.styles.element]
        for section in doc.sections:
            for part in (section.header, section.first_page_header,
                         section.footer, section.first_page_footer):
                try:
                    if part is not None:
                        roots.append(part._element)
                except Exception:
                    log.debug("ignorat", exc_info=True)
        for root_el in roots:
            if root_el is None:
                continue
            for rf in root_el.iter(qn("w:rFonts")):
                for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                    v = rf.get(qn(a))
                    if v:
                        used.add(v)
        from lxml import etree
        # fontTable e tot parte blob în python-docx -> procesare prin lxml
        for part in doc.part.package.iter_parts():
            if str(part.partname).lower().endswith("fonttable.xml"):
                f_el = etree.fromstring(part.blob)
                have_tnr = False
                for f in list(f_el.findall(qn("w:font"))):
                    nm = f.get(qn("w:name")) or ""
                    if nm == doc_font():
                        have_tnr = True
                    if nm not in used:
                        f_el.remove(f)
                if not have_tnr:
                    nf = OxmlElement("w:font")
                    nf.set(qn("w:name"), doc_font())
                    fam = OxmlElement("w:family"); fam.set(qn("w:val"), "roman"); nf.append(fam)
                    pitch = OxmlElement("w:pitch"); pitch.set(qn("w:val"), "variable"); nf.append(pitch)
                    f_el.append(nf)
                part._blob = etree.tostring(f_el, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)


def _normalize_styles_tree(root_el) -> int:
    """Neutralizează un arbore de stiluri (styles.xml sau stylesWithEffects.xml):
    fără w:shd/w:highlight, rFonts -> TNR fără atribute-theme, w:color -> negru
    fără themeColor/tint/shade, culori de bordură (atribut w:color pe
    w:top/w:bottom/...) -> 000000 fără themeColor (ex. 4F81BD accent1 din
    stilurile Title/Intense Quote ale șablonului)."""
    changed = 0
    removals = []
    for el in root_el.iter():
        if el.tag in (qn("w:shd"), qn("w:highlight")):
            removals.append(el)
        elif el.tag == qn("w:rFonts"):
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                el.set(qn(a), doc_font())
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                el.attrib.pop(qn(a), None)
            changed += 1
        elif el.tag == qn("w:color"):
            _force_black(el)
        elif el.get(qn("w:color")) is not None:
            # culoare de bordură ca atribut (pBdr/tcBorders/tblBorders...)
            if el.get(qn("w:color")) != "000000":
                el.set(qn("w:color"), "000000")
                changed += 1
            for a in ("w:themeColor", "w:themeTint", "w:themeShade"):
                if el.attrib.pop(qn(a), None) is not None:
                    changed += 1
    for el in removals:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
            changed += 1
    return changed


def _normalize_all_styles(doc) -> int:
    """Neutralizează TOATE definițiile din styles.xml, nu doar stilurile folosite:
    font TNR (fără atribute-theme), culoare neagră (fără themeColor/tint/shade),
    zero w:shd/w:highlight, limba ro-RO pe rPr-ul direct al fiecărui stil și
    pe docDefaults. Șablonul python-docx aduce ~168 de stiluri (cca. 158
    nefolosite — tabele „Light Shading Accent N” etc.) cu sute de w:shd și
    themeColor albastre în definiții: invizibile în Word, dar rămân ca urme
    în fișier dacă nu sunt atinse. Verificat pe documente generate local."""
    changed = 0
    try:
        styles_el = doc.styles.element
    except Exception:
        return 0
    # docDefaults: font/culoare/lang pe rPrDefault (iter loop-ul de mai jos
    # acoperă rFonts/color existente; aici creăm rFonts dacă lipsește)
    try:
        dd = styles_el.find(qn("w:docDefaults"))
        rd = dd.find(qn("w:rPrDefault")) if dd is not None else None
        if rd is not None:
            rPr = _ensure_rpr(rd)
            rf = _get_or_make_rpr_child(rPr, "w:rFonts")
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), doc_font())
            _set_lang_in_rpr(rPr)
    except Exception:
        log.debug("ignorat", exc_info=True)
    changed += _normalize_styles_tree(styles_el)
    for st in styles_el.findall(qn("w:style")):
        rPr = st.find(qn("w:rPr"))
        if rPr is not None:
            _set_lang_in_rpr(rPr)
    return changed


_STYLE_ALWAYS_KEEP = {
    "normal", "normal table", "table grid", "heading 1", "heading 2",
    "heading 3", "title", "subtitle", "caption", "hyperlink",
    "footnote text", "endnote text", "toc heading", "list paragraph",
    "quote", "intense quote", TITLE_PAGE_STYLE.lower(),
}


def _prune_unused_styles(doc) -> int:
    """Șterge definițiile de stiluri nefolosite din styles.xml + excepțiile
    w:lsdException (latentStyles rămâne, cu count=0).

    Folosit = închidere de dependențe (ca în literatura de specialitate
    python-docx-ng `Styles.usage()`): semințe = referințele directe
    (w:pStyle/w:rStyle/w:tblStyle/w:styleLink/w:numStyleLink) din TOATE
    părțile XML ale pachetului (corp, antete/subsoluri, footnotes etc.),
    stilurile w:default="1" și lista scurtă esențială (Normal nu se șterge
    niciodată — Word repară documentul fără el); închiderea urmează
    basedOn/next/link și orice referință de stil din definiția însăși."""
    try:
        styles_el = doc.styles.element
    except Exception:
        return 0
    style_els = list(styles_el.findall(qn("w:style")))
    by_id = {}
    for el in style_els:
        sid = el.get(qn("w:styleId"))
        if sid:
            by_id[sid] = el

    def _name(el):
        n = el.find(qn("w:name"))
        return ((n.get(qn("w:val")) or "").strip().lower()) if n is not None else ""

    seed = set()
    for el in style_els:
        sid = el.get(qn("w:styleId"))
        if not sid:
            continue
        nm = _name(el)
        if el.get(qn("w:default")) == "1" or nm in _STYLE_ALWAYS_KEEP or \
                re.match(r"toc [1-9]$", nm) or nm == TITLE_PAGE_STYLE.lower():
            seed.add(sid)
    ref_tags = {qn(t) for t in ("w:pStyle", "w:rStyle", "w:tblStyle",
                                "w:styleLink", "w:numStyleLink")}
    try:
        for part in doc.part.package.iter_parts():
            root_el = getattr(part, "_element", None)
            if root_el is None or root_el is styles_el:
                continue
            for el in root_el.iter():
                if el.tag in ref_tags:
                    v = el.get(qn("w:val"))
                    if v:
                        seed.add(v)
    except Exception:
        log.debug("ignorat", exc_info=True)
    # închidere de dependențe din definițiile stilurilor deja păstrate
    keep = set(seed)
    stack = list(seed)
    while stack:
        el = by_id.get(stack.pop())
        if el is None:
            continue
        for sub in el.iter():
            if sub.tag in ref_tags:
                v = sub.get(qn("w:val"))
                if v and v in by_id and v not in keep:
                    keep.add(v)
                    stack.append(v)
            elif sub.tag in (qn("w:basedOn"), qn("w:next"), qn("w:link")):
                v = sub.get(qn("w:val"))
                if v and v in by_id and v not in keep:
                    keep.add(v)
                    stack.append(v)
    removed = 0
    for el in style_els:
        sid = el.get(qn("w:styleId"))
        if sid and sid not in keep:
            styles_el.remove(el)
            removed += 1
    # latentStyles: fără excepții (galeria Word se regenerează din elementul
    # latentStyles însuși); numărul mare de lsdException e amprenta șablonului
    latent = styles_el.find(qn("w:latentStyles"))
    if latent is not None:
        for exc in list(latent.findall(qn("w:lsdException"))):
            latent.remove(exc)
            removed += 1
        latent.set(qn("w:count"), "0")
    return removed


def _prune_unused_numbering(doc) -> int:
    """Șterge definițiile w:num/w:abstractNum nefolosite + neutralizează
    culorile/fonturile-theme din numbering rămas (fonturile explicite de
    glifuri — Symbol/Wingdings — NU se ating, deservesc marcajele listei)."""
    removed = 0
    try:
        part = doc.part.numbering_part
    except Exception:
        part = None
    if part is None:
        return 0
    try:
        num_el = part.element
    except Exception:
        return 0
    used_num_ids = set()
    try:
        for other in doc.part.package.iter_parts():
            if other is part:
                continue
            root_el = getattr(other, "_element", None)
            if root_el is None:
                continue
            for el in root_el.iter(qn("w:numId")):
                v = el.get(qn("w:val"))
                if v:
                    used_num_ids.add(v)
    except Exception:
        log.debug("ignorat", exc_info=True)
    num_els = {}
    for el in num_el.findall(qn("w:num")):
        num_els[el.get(qn("w:numId"))] = el
    abs_els = {}
    for el in num_el.findall(qn("w:abstractNum")):
        abs_els[el.get(qn("w:abstractNumId"))] = el
    kept_abs = set()
    for nid in used_num_ids:
        nel = num_els.get(nid)
        if nel is not None:
            ref = nel.find(qn("w:abstractNumId"))
            if ref is not None and ref.get(qn("w:val")):
                kept_abs.add(ref.get(qn("w:val")))
    # lanțuri numStyleLink între abstractNum-uri păstrate
    growing = True
    while growing:
        growing = False
        for aid in list(kept_abs):
            ael = abs_els.get(aid)
            link = ael.find(qn("w:numStyleLink")) if ael is not None else None
            if link is not None:
                lv = link.get(qn("w:val"))
                if lv and lv not in kept_abs:
                    kept_abs.add(lv)
                    growing = True
    for nid, el in num_els.items():
        if nid not in used_num_ids:
            num_el.remove(el)
            removed += 1
    for aid, el in abs_els.items():
        if aid not in kept_abs:
            num_el.remove(el)
            removed += 1
    for el in num_el.iter():
        if el.tag == qn("w:color"):
            _force_black(el)
        elif el.tag == qn("w:rFonts"):
            had_theme = any(qn(a) in el.attrib for a in
                            ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"))
            if had_theme:
                for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                    el.set(qn(a), doc_font())
                for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                    el.attrib.pop(qn(a), None)
    return removed


def _clean_styles_with_effects(doc) -> int:
    """Curăță partea stylesWithEffects.xml (copia Word-2010 a stilurilor):
    python-docx o păstrează la salvare cu toată definițiile șablonului
    (~438 KB, >1000 themeColor). Păstrăm numai stilurile rămase în
    styles.xml după tăiere și le normalizăm ca acolo; umpluturile/efectele
    DrawingML (a:srgbClr/a:schemeClr) -> negru/dk1."""
    removed = 0
    try:
        kept_ids = {el.get(qn("w:styleId"))
                    for el in doc.styles.element.findall(qn("w:style"))}
    except Exception:
        return 0
    try:
        from lxml import etree
        for part in doc.part.package.iter_parts():
            if not str(part.partname).lower().endswith("styleswitheffects.xml"):
                continue
            el = etree.fromstring(part.blob)
            _normalize_styles_tree(el)
            for node in el.iter():
                local = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
                if local == "srgbClr" and node.get("val") not in (None, "000000"):
                    node.set("val", "000000")
                elif local == "schemeClr" and node.get("val") not in (None, "dk1", "phClr"):
                    node.set("val", "dk1")
            for st in list(el.findall(qn("w:style"))):
                sid = st.get(qn("w:styleId"))
                if sid and sid not in kept_ids:
                    el.remove(st)
                    removed += 1
            latent = el.find(qn("w:latentStyles"))
            if latent is not None:
                for exc in list(latent.findall(qn("w:lsdException"))):
                    latent.remove(exc)
                    removed += 1
                latent.set(qn("w:count"), "0")
            part._blob = etree.tostring(el, xml_declaration=True,
                                         encoding="UTF-8", standalone=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    return removed


def _remove_empty_paragraphs(doc):
    """Paragrafe goale din corp (nu din tabele) eliminate, indiferent de
    document: spațierea rămâne pe spațierea de paragraf, nu pe linii goale.
    Se păstrează: cele cu stilul foii de titlu (liniile ei intenționate),
    imagine, page break, sectPr, câmpuri/bookmark-uri."""
    removed = 0
    for p in list(doc.paragraphs):
        if p.text.strip():
            continue
        try:
            if p.style is not None and p.style.name == TITLE_PAGE_STYLE:
                continue
        except Exception:
            log.debug("ignorat", exc_info=True)
        if _para_has_image(p):
            continue
        if any(br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br"))):
            continue
        pPr = p._p.pPr
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            continue
        if (p._p.find(".//" + qn("w:bookmarkStart")) is not None
                or p._p.find(".//" + qn("w:fldSimple")) is not None
                or p._p.find(".//" + qn("w:instrText")) is not None):
            continue
        parent = p._p.getparent()
        if parent is not None:
            parent.remove(p._p)
            removed += 1
    return removed


def _set_image_alt_texts(doc):
    """Alt-text pentru imaginile inline fără descr: legenda următoare de tip
    „Figura …” dacă există, altfel „Imagine N”. Imaginile rămân neatinse."""
    count = 0
    paras = list(doc.paragraphs)
    for idx, p in enumerate(paras):
        for r in p._p.iter(qn("w:r")):
            if not _run_has_image(r):
                continue
            for node in r.iter():
                if not node.tag.endswith("}docPr"):
                    continue
                if (node.get("descr") or "").strip():
                    continue
                caption = None
                for q in list(paras[idx + 1: idx + 4]) + list(reversed(paras[max(0, idx - 3):idx])):
                    if CAPTION_FIG_RE.match(q.text.strip()):
                        caption = q.text.strip()
                        break
                    if q.text.strip():
                        break
                text = caption or f"Imagine {count + 1}"
                node.set("descr", text)
                if not (node.get("title") or "").strip():
                    node.set("title", text[:80])
                count += 1
    return count


def _strip_tag_everywhere(container, tag_name: str):
    """Șterge TOATE instanțele unui tag dintr-un container (recursiv)."""
    removed = 0
    t = qn(tag_name)
    for el in list(container.iter(t)):
        el.getparent().remove(el)
        removed += 1
    return removed


def _force_black(color_el):
    if color_el is None:
        return
    color_el.set(qn("w:val"), "000000")
    for attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
        color_el.attrib.pop(qn(attr), None)


def _output_run_font(r_elem, parent_para, size=None, bold=None, black=True):
    """Setează fontul/color/dimensiune pe un run (fără a-l suprascrie integral)."""
    run = Run(r_elem, parent_para)
    run.font.name = doc_font()
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if black:
        run.font.color.rgb = RGBColor(0, 0, 0)

    # rPr poate lipsi la run-urile create de AI: îl creăm (fără return timpuriu,
    # care pierdea w:lang pe run-urile fără rPr propriu)
    rPr = _ensure_rpr(r_elem)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        _insert_rpr_child(rPr, rFonts)
    rFonts.set(qn("w:ascii"), doc_font())
    rFonts.set(qn("w:hAnsi"), doc_font())
    rFonts.set(qn("w:cs"), doc_font())
    rFonts.set(qn("w:eastAsia"), doc_font())
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rFonts.attrib.pop(qn(attr), None)
    if size is not None:
        szCs = _get_or_make_rpr_child(rPr, "w:szCs")
        szCs.set(qn("w:val"), str(int(size * 2)))
    # limba documentului -> ro-RO (verificare ortografie), order-safe
    _set_lang_in_rpr(rPr)


# ---------------------------------------------------------------------------
# Paragrafe / tabele: colectare
# ---------------------------------------------------------------------------


def iter_all_paragraphs(doc):
    yield from doc.paragraphs
    for table in doc.tables:
        yield from iter_table_paragraphs(table)


def iter_table_paragraphs(table, _seen=None):
    if _seen is None:
        _seen = set()
    collected = []
    for row in table.rows:
        for cell in row.cells:
            if cell._tc in _seen:
                continue
            _seen.add(cell._tc)
            collected.extend(cell.paragraphs)
            for nested in cell.tables:
                collected.extend(iter_table_paragraphs(nested, _seen))
    return collected


def iter_all_tables(doc):
    def walk(tables):
        for t in tables:
            yield t
            for row in t.rows:
                for cell in row.cells:
                    yield from walk(cell.tables)
    yield from walk(doc.tables)


def _xml_on(el) -> bool:
    if el is None:
        return False
    val = (el.get(qn("w:val")) or "").lower()
    return val not in ("0", "false", "off", "none")


def _run_plain_text(r_elem) -> str:
    return "".join((t.text or "") for t in r_elem.iter(qn("w:t")))


def _para_has_image(p) -> bool:
    return any(_run_has_image(r) for r in p._p.iter(qn("w:r")))
