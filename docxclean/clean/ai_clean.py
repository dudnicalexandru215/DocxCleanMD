"""Pasul 1: curățarea AI slop și XML."""

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..check.ai_traces import (
    _accept_tracked_changes,
    _clean_ai_custom_properties,
    _clean_ai_hyperlinks,
    _clean_extra_story_parts,
    _clean_hidden_text,
    _clear_app_company_manager,
)
from ..core.config import RUN_KEEP_TAGS, log
from ..core.paragraphs import _para_is_code
from ..core.text_clean import clean_text
from ..core.xml_utils import (
    _clean_metadata,
    _clean_styles_with_effects,
    _clean_theme_and_fonts,
    _force_black,
    _normalize_all_styles,
    _normalize_table_bw,
    _prune_unused_numbering,
    _prune_unused_styles,
    _remove_empty_paragraphs,
    _run_has_image,
    _set_image_alt_texts,
    _strip_junk,
    _strip_tag_everywhere,
    _strip_watermarks,
    iter_all_paragraphs,
    iter_all_tables,
)
from .rm_standard import _strip_leading_manual_indent

# ---------------------------------------------------------------------------
# Pasul 1 — Curățare AI Slop & XML
# ---------------------------------------------------------------------------


def clean_ai_slop(doc, deep_ai: bool = True, stats=None) -> int:
    changed = 0
    body = doc.element.body
    deep_stats = {}

    # Curățare profundă AI — ÎNAINTE de strip_tag shd/highlight: detectarea
    # textului alb legitim (antete colorate) are nevoie de umbrirea originală.
    # 1) run-uri invizibile șterse (vanish/alb pe fond deschis/font ≤2pt);
    # 2) reviziile acceptate (inserările rămân ca text normal, ștergerile dispar).
    if deep_ai:
        hidden = _clean_hidden_text(doc)
        deep_stats["hidden_runs"] = hidden
        changed += hidden.get("runs", 0)
        tracked = _accept_tracked_changes(doc)
        deep_stats["tracked_accepted"] = tracked
        changed += sum(tracked.values())

    # Background de document (impozitat de AI: pagini colorate)
    bg = doc.element.find(qn("w:background"))
    if bg is not None:
        doc.element.remove(bg)
        changed += 1

    # Curățare globală: umbrire / evidențiere / borduri-decor paragraf
    for tag in ("w:shd", "w:highlight", "w:pBdr"):
        changed += _strip_tag_everywhere(body, tag)

    # Antete / subsoluri — curățare text (imaginile din antete sunt protejate)
    for section in doc.sections:
        for part in (section.header, section.footer):
            try:
                if part is None:
                    continue
                for p in part.paragraphs:
                    changed += _clean_paragraph_runs(p, force_black=True, deep=deep_ai)
            except Exception:
                log.warning("Antet/subsol necurățat", exc_info=True)

    # Corp + tabele
    for p in iter_all_paragraphs(doc):
        changed += _clean_paragraph_runs(p, force_black=True, deep=deep_ai)

    # Note de subsol/sfârșit/comentarii: același tratament de text + ascunse
    if deep_ai:
        extra = _clean_extra_story_parts(doc, deep=True)
        deep_stats["extra"] = extra
        changed += extra.get("extra_text_nodes", 0) + extra.get("extra_hidden_runs", 0)
        links = _clean_ai_hyperlinks(doc)
        deep_stats["hyperlinks"] = links
        changed += links.get("links_modified", 0)
        custom_removed = _clean_ai_custom_properties(doc)
        deep_stats["custom_properties_removed"] = custom_removed
        changed += custom_removed
        deep_stats["app_fields_cleared"] = _clear_app_company_manager(doc)

    # Watermark-uri plutitoare (detectate automat) + tabele alb-negru
    # (stil colorat -> Table Grid, umbrire eliminată), în orice document
    changed += _strip_watermarks(doc)
    for _t in iter_all_tables(doc):
        _normalize_table_bw(doc, _t)
    # Amprente de generator: paragrafe goale, alt-text imagini, metadate+rsid,
    # tema/fontTable (fără fonturi temă nefolosite), customXml eliminat
    changed += _remove_empty_paragraphs(doc)
    _set_image_alt_texts(doc)
    _clean_metadata(doc)
    # Curățare profundă styles.xml: definițiile nefolosite (sute de w:shd +
    # themeColor din șablon) dispar/normalizate ÎNAINTE de fontTable, altfel
    # fonturile lor ar fi păstrate ca „folosite” de _clean_theme_and_fonts.
    _normalize_all_styles(doc)
    _prune_unused_styles(doc)
    _prune_unused_numbering(doc)
    _clean_styles_with_effects(doc)
    _clean_theme_and_fonts(doc, clean_font_table=True)
    if stats is not None:
        stats["deep"] = deep_stats
    return changed


def _clean_paragraph_runs(para: Paragraph, force_black=True, deep: bool = True) -> int:
    changed = 0
    pPr = para._p.pPr
    if pPr is not None:
        p_rPr = pPr.find(qn("w:rPr"))
        _strip_junk(pPr)
        _strip_junk(p_rPr)
        if p_rPr is not None:
            c = p_rPr.find(qn("w:color"))
            if c is not None:
                _force_black(c)

    try:
        _is_code_para = _para_is_code(para)
    except Exception:
        _is_code_para = False
    for r in list(para._p.iter(qn("w:r"))):
        # PROTECȚIE IMAGINI — nu atingem runs cu drawing/pict
        if _run_has_image(r):
            continue

        # 1) text
        for t in r.findall(qn("w:t")):
            old = t.text or ""
            new = clean_text(old, deep=deep)
            if _is_code_para:
                # clean_text colapsează spațiile duble — restaurează indentarea codului
                _lead = len(old) - len(old.lstrip(" "))
                if _lead > 1:
                    new = " " * _lead + new.lstrip(" ")
            if new != old:
                t.text = new
                changed += 1
                if new.startswith(" ") or new.endswith(" "):
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

        # 2) rPr junk + culoare neagră
        rPr = r.find(qn("w:rPr"))
        before = list(rPr) if rPr is not None else []
        _strip_junk(rPr)
        if rPr is not None and len(rPr) != len(before):
            changed += 1
        if rPr is not None:
            c = rPr.find(qn("w:color"))
            if c is not None:
                _force_black(c)

        # 3) run gol -> eliminat (doar dacă nu are conținut real)
        has_content = any(ch.tag not in RUN_KEEP_TAGS and ch.tag != qn("w:t")
                          for ch in r)
        has_text = any((t.text or "") != "" for t in r.findall(qn("w:t")))
        if not has_content and not has_text:
            r.getparent().remove(r)
            changed += 1

    # Indentare manuală de început (spații/taburi în locul primei linii 1,25cm)
    if deep:
        changed += _strip_leading_manual_indent(para)

    # Cozi de spații/taburi la final de paragraf (codificare SNOW: spațiu/tab
    # ca biți) — tăiem doar FINALUL: elemente w:tab + spații din w:t de la
    # coadă înapoi până la primul conținut real; indentarea de început
    # (cod!) rămâne neatinsă.
    if deep:
        for el in reversed(list(para._p.iter())):
            if not isinstance(el.tag, str):
                continue
            anc, in_rpr = el.getparent(), False
            while anc is not None and anc.tag != qn("w:p"):
                if anc.tag == qn("w:rPr"):
                    in_rpr = True
                    break
                anc = anc.getparent()
            if in_rpr:
                continue
            if el.tag == qn("w:tab"):
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
                    changed += 1
                continue
            if el.tag == qn("w:t"):
                if not el.text:
                    continue
                trimmed = el.text.rstrip(" \t")
                if trimmed != el.text:
                    el.text = trimmed
                    changed += 1
                if trimmed.strip():
                    break
                parent = el.getparent()  # fragment doar spații la coadă -> eliminate
                if parent is not None:
                    parent.remove(el)
                continue
            if el.tag in (qn("w:r"), qn("w:p"), qn("w:hyperlink"), qn("w:ins"),
                          qn("w:smartTag"), qn("w:sdt"), qn("w:sdtContent")):
                continue
            break
    return changed
