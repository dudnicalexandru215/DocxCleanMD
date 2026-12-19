"""Detectarea urmelor AI (scanare fără modificări) și pașii curățării profunde."""

import collections
import os
import re
import unicodedata
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .config import AI_BLUE_COLORS, HEADING_NUM_RE, log
from .rm_standard import _doc_has_toc, _run_font_name, heading_level
from .text_clean import (
    _AI_TRACKING_TOKENS,
    _MATH_ALNUM_MAP,
    _UNICODE_SPACE_CPS,
    AI_CITATION_RES,
    clean_text,
)
from .xml_utils import _run_has_image, _run_plain_text, _xml_on

# ---------------------------------------------------------------------------
# Scanare AI (fără modificări) + curățare profundă a urmelor invizibile/ascunse
# ---------------------------------------------------------------------------

_RE_ANY_AI_CHAR = re.compile(
    "[\u00a0\u00ad\u034f\u061c\u1680\u180e\u2000-\u200d\u200f\u2028-\u202f"
    "\u205f\u2060-\u206f\u3000\ufe00-\ufe0f\ufeff\uff01-\uff5e"
    "\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f"
    "\U000e0001\U000e0020-\U000e007f\U000e0100-\U000e01ef\U0001d400-\U0001d7ff]")

AI_PHRASE_PATTERNS = [
    ("formulă „model de limbaj”", re.compile(r"\bca model de limbaj\b|\bmodel de limbaj AI\b", re.IGNORECASE)),
    ("formulă de concluzie", re.compile(r"(?:în|in) concluzie,?\s+este (important|esențial|esential|crucial)", re.IGNORECASE)),
    ("„este important să…”", re.compile(r"\beste (important|esențial|esential|crucial|necesar) (să\s+menționăm|sa mentionam|de menționat|de mentionat)\b", re.IGNORECASE)),
    ("„merită/trebuie menționat”", re.compile(r"\b(merită|merita|trebuie) menționat\b|\b(merita|trebuie) mentionat\b", re.IGNORECASE)),
    ("asistent AI (EN)", re.compile(r"as an AI language model|as an AI\b|i hope this helps", re.IGNORECASE)),
    ("deschideri „certainly/delve” (EN)", re.compile(r"\bcertainly[,!]\b|\bdelve into\b", re.IGNORECASE)),
    ("tranziții furthermore/moreover (EN)", re.compile(r"\bfurthermore\b|\bmoreover\b", re.IGNORECASE)),
    # rusă: grupele rusofone; formulele vin din aceleași liste de semne ale textului generat
    ("„как языковая модель” (RU)", re.compile(r"\bкак (?:языковая модель|ИИ|искусственный интеллект)\b", re.IGNORECASE)),
    ("„важно отметить” (RU)", re.compile(r"\b(?:важно|стоит|следует) (?:отметить|подчеркнуть|упомянуть)\b|\bнемаловажно\b", re.IGNORECASE)),
    ("„играет ключевую роль” (RU)", re.compile(r"\bиграет (?:ключевую|важную|решающую) роль\b|\bнеотъемлемой? част(?:ь|ью)\b", re.IGNORECASE)),
    ("„в современном мире” (RU)", re.compile(r"\bв (?:современном мире|эпоху цифровых технологий|наше время)\b", re.IGNORECASE)),
    ("„открывает новые возможности” (RU)", re.compile(r"\bоткрыва(?:ет|ют) новые (?:возможности|горизонты)\b", re.IGNORECASE)),
    ("„давайте разберёмся” (RU)", re.compile(r"\bдавайте (?:разбер[её]мся|рассмотрим подробнее)\b", re.IGNORECASE)),
]

# Resturi din conversația cu asistentul și șabloane necompletate. Spre deosebire
# de formulele stilistice, arată că textul nu a fost recitit; nu se șterg automat
# (sunt text vizibil), raportul le arată ca să fie corectate manual.
CHAT_RESIDUE_PATTERNS = [
    ("șablon necompletat [Numele]/[Your Name]",
     re.compile(r"\[(?:your|insert|numele|nume|name|company|compania|data|date)"
                r"(?:[ _][^\]\n]{0,30})?\]", re.IGNORECASE)),
    ("marcaj INSERT_/PLACEHOLDER", re.compile(r"\b(?:INSERT|PLACEHOLDER)_[A-Z_]+\b")),
    ("dată necompletată (2025-xx-xx)", re.compile(r"\b20\d\d-(?:xx|XX)-(?:xx|XX)\b")),
    ("rând „Subject:” / „Subiect:”", re.compile(r"^\s*(?:subject|subiect)\s*:", re.IGNORECASE)),
    ("final de răspuns de chat",
     re.compile(r"\blet me know if\b|\bwould you like me to\b|\bsper (?:că|ca) (?:te|vă|va) ajută\b|"
                r"\bdacă (?:dorești|doriți|vrei),? (?:pot|vă pot|iti pot|îți pot)\b|"
                r"\bнадеюсь,? это поможет\b|\bесли нужно,? могу\b", re.IGNORECASE)),
    ("aprobare de chat la început de frază",
     re.compile(r"^\s*(?:great question|you'?re absolutely right|absolutely!|certainly!|"
                r"întrebare excelentă|desigur!|sigur!|отличный вопрос)", re.IGNORECASE)),
    ("limita cunoștințelor modelului",
     re.compile(r"\bas of my (?:last|latest) (?:update|knowledge)\b|\bknowledge cutoff\b|"
                r"\bconform ultimei mele actualizări\b|\bна момент моего последнего обновления\b",
                re.IGNORECASE)),
]

AI_CUSTOM_PROP_RE = re.compile(
    r"chatgpt|openai|anthropic|claude|gemini|copilot|perplexity|python[-_ ]docx|"
    r"pandoc|generated[-_ ]?by|\bllm\b|\bai[-_ ]?(tool|generator|generated|source)\b",
    re.IGNORECASE)


def _ai_char_category(ch: str):
    cp = ord(ch)
    if cp == 0x00A0:
        return "nbsp"
    if cp in (0x2028, 0x2029):
        return "line_paragraph_sep"
    if cp in _UNICODE_SPACE_CPS:
        return "unicode_spaces"
    if cp == 0x200B:
        return "zwsp"
    if cp in (0x200C, 0x200D):
        return "zwj_zwnj"
    if cp in (0x2060, 0xFEFF, 0x180E):
        return "word_joiner_bom"
    if cp == 0x00AD:
        return "soft_hyphen"
    if cp in (0x200E, 0x200F, 0x061C):
        return "bidi_marks"
    if 0x202A <= cp <= 0x202E or 0x2066 <= cp <= 0x2069:
        return "bidi_controls"
    if 0x206A <= cp <= 0x206F:
        return "bidi_deprecated"
    if cp == 0x034F or cp == 0x2065 or 0x2061 <= cp <= 0x2064:
        return "invisible_operators"
    if cp == 0xE0001 or 0xE0020 <= cp <= 0xE007F:
        return "tag_chars"
    if 0xFE00 <= cp <= 0xFE0F or 0xE0100 <= cp <= 0xE01EF:
        return "variation_selectors"
    if (cp < 0x20 and cp not in (0x09, 0x0A, 0x0D)) or 0x7F <= cp <= 0x9F:
        return "control_chars"
    if cp >= 0x1D400 and cp in _MATH_ALNUM_MAP:
        return "math_alphanumeric"
    if 0xFF01 <= cp <= 0xFF5E:
        return "fullwidth"
    return None


def _visible_context(text: str, idx: int) -> str:
    start = max(0, idx - 28)
    end = min(len(text), idx + 29)
    out = []
    for ch in text[start:end]:
        if ch in "\r\n\t":
            out.append(" ")
        elif _ai_char_category(ch):
            out.append(f"<U+{ord(ch):04X}>")
        else:
            out.append(ch)
    return "".join(out).strip()


def _part_tree(part):
    """(rădăcină XML, necesită rescriere blob) pentru o parte de pachet."""
    root = getattr(part, "_element", None)
    if root is not None:
        return root, False
    try:
        from lxml import etree
        return etree.fromstring(part.blob), True
    except Exception:
        return None, False


def _write_part_tree(part, root):
    from lxml import etree
    part._blob = etree.tostring(root, xml_declaration=True,
                                 encoding="UTF-8", standalone=True)


def _extra_story_parts(doc):
    """Părți footnotes/endnotes/comments (pot fi blob neparsate de python-docx)."""
    out = []
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return out
    for part in parts:
        pname = str(getattr(part, "partname", "")).lower()
        if pname.endswith("footnotes.xml") or pname.endswith("endnotes.xml") \
                or pname.endswith("comments.xml"):
            out.append(part)
    return out


def _story_roots(doc, include_extra=True):
    """Corp + antete/subsoluri (+ footnotes/endnotes/comments dacă s-a cerut)."""
    roots, seen = [], set()

    def _add(el):
        if el is not None and id(el) not in seen:
            seen.add(id(el))
            roots.append(el)

    try:
        _add(doc.element.body)
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        for section in doc.sections:
            for part in (section.header, section.first_page_header,
                         section.footer, section.first_page_footer):
                try:
                    if part is not None:
                        _add(part._element)
                except Exception:
                    log.debug("ignorat", exc_info=True)
    except Exception:
        log.debug("ignorat", exc_info=True)
    if include_extra:
        for part in _extra_story_parts(doc):
            root, _parsed = _part_tree(part)
            _add(root)
    return roots






def _run_on_shaded_background(r_elem) -> bool:
    """True dacă run-ul stă pe fond colorat (w:shd/w:highlight propriu sau pe
    paragraf/celulă) — atunci textul alb e legitim (ex. antet de tabel)."""
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is not None and (rPr.find(qn("w:shd")) is not None
                            or _xml_on(rPr.find(qn("w:highlight")))):
        return True
    el = r_elem.getparent()
    steps = 0
    while el is not None and steps < 14:
        # umbrirea e copil al w:p (w:pPr) / w:tc (w:tcPr), nu strămoș în sine
        pr = None
        if el.tag == qn("w:p"):
            pr = el.find(qn("w:pPr"))
        elif el.tag == qn("w:tc"):
            pr = el.find(qn("w:tcPr"))
        if pr is not None and pr.find(qn("w:shd")) is not None:
            return True
        if el.tag == qn("w:body"):
            break
        el = el.getparent()
        steps += 1
    return False


def _hidden_run_reason(r_elem):
    """Motivul pentru care un run e invizibil: vanish / tiny_font / white_text."""
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        return None
    for tag in ("w:vanish", "w:specVanish", "w:webHidden"):
        if _xml_on(rPr.find(qn(tag))):
            return "vanish"
    sz = rPr.find(qn("w:sz"))
    if sz is not None:
        try:
            if int(sz.get(qn("w:val")) or "999") <= 4:  # ≤2 pt (valori în ½ pt)
                return "tiny_font"
        except (TypeError, ValueError):
            pass
    color = rPr.find(qn("w:color"))
    if color is not None and (color.get(qn("w:val")) or "").upper() == "FFFFFF" \
            and not _run_on_shaded_background(r_elem):
        return "white_text"
    return None


def _clean_tree_hidden_runs(root) -> dict:
    counts = {"vanish": 0, "white_text": 0, "tiny_font": 0, "chars": 0}
    if root is None:
        return counts
    for r in list(root.iter(qn("w:r"))):
        if _run_has_image(r):
            continue  # protecție imagini: niciodată nu ștergem run cu imagine
        text = _run_plain_text(r)
        if not text.strip():
            continue  # run-uri de câmp (PAGE etc.) fără text vizibil rămân intacte
        reason = _hidden_run_reason(r)
        if reason is None:
            continue
        parent = r.getparent()
        if parent is not None:
            parent.remove(r)
            counts[reason] += 1
            counts["chars"] += len(text)
    counts["runs"] = counts["vanish"] + counts["white_text"] + counts["tiny_font"]
    return counts


def _clean_hidden_text(doc) -> dict:
    """Șterge run-urile invizibile din corp/antete (nu din note — vezi extra)."""
    total = {"vanish": 0, "white_text": 0, "tiny_font": 0, "chars": 0, "runs": 0}
    for root in _story_roots(doc, include_extra=False):
        c = _clean_tree_hidden_runs(root)
        for k in total:
            total[k] += c.get(k, 0)
    return total


def _clean_extra_story_parts(doc, deep=True) -> dict:
    """Curăță textul invizibil + run-urile ascunse din footnotes/endnotes/comments."""
    stats = {"extra_text_nodes": 0, "extra_hidden_runs": 0}
    for part in _extra_story_parts(doc):
        root, parsed = _part_tree(part)
        if root is None:
            continue
        changed = False
        hidden = _clean_tree_hidden_runs(root)
        stats["extra_hidden_runs"] += hidden.get("runs", 0)
        changed = changed or bool(hidden.get("runs"))
        for t in root.iter(qn("w:t")):
            old = t.text or ""
            new = clean_text(old, deep=deep)
            if new != old:
                t.text = new
                stats["extra_text_nodes"] += 1
                changed = True
        if changed and parsed:
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return stats


def _accept_tracked_in_tree(root) -> dict:
    """Acceptă toate reviziile dintr-un arbore: w:ins -> dezlewit (păstrat),
    w:del/w:moveFrom -> șters, marcaje *Change șterse (formatarea curentă rămâne)."""
    counts = {"insertions": 0, "deletions": 0, "format_changes": 0}
    if root is None:
        return counts
    for el in reversed(list(root.iter())):
        if not isinstance(el.tag, str):
            continue
        parent = el.getparent()
        if parent is None:
            continue
        local = el.tag.split("}")[-1]
        if local in ("ins", "moveTo"):
            idx = list(parent).index(el)
            for off, child in enumerate(list(el)):
                parent.insert(idx + off, child)
            parent.remove(el)
            counts["insertions"] += 1
        elif local in ("del", "moveFrom"):
            parent.remove(el)
            counts["deletions"] += 1
        elif local in ("moveFromRangeStart", "moveFromRangeEnd",
                       "moveToRangeStart", "moveToRangeEnd"):
            parent.remove(el)
        elif local.endswith("Change"):
            parent.remove(el)
            counts["format_changes"] += 1
    return counts


def _accept_tracked_changes(doc) -> dict:
    total = {"insertions": 0, "deletions": 0, "format_changes": 0}
    for root in _story_roots(doc, include_extra=False):
        c = _accept_tracked_in_tree(root)
        for k in total:
            total[k] += c[k]
    for part in _extra_story_parts(doc):
        root, parsed = _part_tree(part)
        if root is None:
            continue
        c = _accept_tracked_in_tree(root)
        for k in total:
            total[k] += c[k]
        if parsed and any(c.values()):
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return total


def _is_ai_tracking_param(name: str, value: str) -> bool:
    nl = (name or "").lower()
    vl = (value or "").lower()
    if nl in ("oaicite", "ai_source", "ai_referrer", "chatgpt_source"):
        return True
    return ((nl.startswith("utm_") or nl in ("referrer", "ref"))
            and any(tok in vl for tok in _AI_TRACKING_TOKENS))


def _strip_ai_tracking_from_url(url: str):
    """(url nou, nr. parametri eliminați) — doar parametri AI, restul rămâne."""
    try:
        parts = urlsplit(url)
    except Exception:
        return url, 0
    if not parts.query:
        return url, 0
    try:
        pairs = parse_qsl(parts.query, keep_blank_values=True)
    except Exception:
        return url, 0
    kept = [(k, v) for k, v in pairs if not _is_ai_tracking_param(k, v)]
    removed = len(pairs) - len(kept)
    if not removed:
        return url, 0
    new = urlunsplit((parts.scheme, parts.netloc, parts.path,
                      urlencode(kept, doseq=True), parts.fragment))
    return new, removed


def _clean_ai_hyperlinks(doc) -> dict:
    stats = {"links_modified": 0, "params_removed": 0}
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return stats
    seen = set()
    for part in parts:
        try:
            rels = list(part.rels.values())
        except Exception:
            continue
        for rel in rels:
            if id(rel) in seen:
                continue
            seen.add(id(rel))
            try:
                if not rel.is_external:
                    continue
                target = rel.target_ref
            except Exception:
                continue
            if not isinstance(target, str):
                continue
            new_url, removed = _strip_ai_tracking_from_url(target)
            if removed:
                try:
                    rel._target = new_url
                    stats["links_modified"] += 1
                    stats["params_removed"] += removed
                except Exception:
                    log.debug("ignorat", exc_info=True)
    return stats


def _drop_package_part(doc, part):
    """Elimină relațiile către `part` (modelul folosit pentru thumbnail)."""
    try:
        pkg = doc.part.package
        owners = [pkg] + list(pkg.iter_parts())
    except Exception:
        return
    for owner in owners:
        try:
            rids = list(owner.rels.keys())
        except Exception:
            continue
        for rId in rids:
            try:
                rel = owner.rels[rId]
                if rel.is_external or rel.target_part is not part:
                    continue
            except Exception:
                continue
            try:
                owner.drop_rel(rId)
            except Exception:
                try:
                    del owner.rels[rId]
                except Exception:
                    log.debug("ignorat", exc_info=True)


def _custom_properties(doc):
    """[(nume, element Property, parte, rădăcină, parsată)] din docProps/custom.xml."""
    out = []
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return out
    for part in parts:
        if not str(getattr(part, "partname", "")).lower().endswith("docprops/custom.xml"):
            continue
        root, parsed = _part_tree(part)
        if root is None:
            continue
        for child in list(root):
            if isinstance(child.tag, str) and child.tag.split("}")[-1] == "Property":
                out.append((child.get("name") or "", child, part, root, parsed))
    return out


def _clean_ai_custom_properties(doc) -> int:
    """Șterge proprietățile custom care numesc un instrument AI/generator."""
    removed = 0
    by_part = {}
    for name, el, part, root, parsed in _custom_properties(doc):
        if AI_CUSTOM_PROP_RE.search(name or ""):
            by_part.setdefault(id(part), (part, root, parsed, []))[3].append(el)
    for part, root, parsed, els in by_part.values():
        for el in els:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                removed += 1
        remaining = [c for c in list(root)
                     if isinstance(c.tag, str) and c.tag.split("}")[-1] == "Property"]
        if not remaining:
            _drop_package_part(doc, part)
        elif parsed:
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return removed


def _clear_app_company_manager(doc) -> int:
    cleared = 0
    try:
        parts = list(doc.part.package.iter_parts())
    except Exception:
        return 0
    for part in parts:
        if not str(getattr(part, "partname", "")).lower().endswith("docprops/app.xml"):
            continue
        root, parsed = _part_tree(part)
        if root is None or not parsed:
            continue
        changed = False
        for node in root.iter():
            if isinstance(node.tag, str) and node.tag.split("}")[-1] in ("Company", "Manager") \
                    and (node.text or "").strip():
                node.text = None
                cleared += 1
                changed = True
        if changed:
            try:
                _write_part_tree(part, root)
            except Exception:
                log.debug("ignorat", exc_info=True)
    return cleared


def _quick_problem_char_count(doc) -> int:
    total = 0
    for root in _story_roots(doc, include_extra=True):
        for t in root.iter(qn("w:t")):
            if t.text:
                total += len(_RE_ANY_AI_CHAR.findall(t.text))
    return total


def _paragraph_scan_text(p_el) -> str:
    """Textul unui paragraf, cu w:tab reprezentat ca '\\t' (pentru SNOW-cozi)."""
    parts = []
    for el in p_el.iter():
        if el.tag == qn("w:t"):
            parts.append(el.text or "")
        elif el.tag == qn("w:tab"):
            parts.append("\t")
        elif el.tag == qn("w:br") and el.get(qn("w:type")) == "page":
            parts.append("\n")
    return "".join(parts)


_AI_BLUE_FILLS = set(AI_BLUE_COLORS) | {
    "D9E2F3", "DDEBF7", "BDD7EE", "B4C6E7", "DAEEF3", "D9E1F2", "DBE5F1",
    "E7EAF1", "DCE6F1", "C5D9F1", "A9C4E4", "8EAADB", "2E75B6",
    "D3DFEE", "365F91", "4F81BD",  # accent1 din definițiile Light Shading
}


def _generator_fingerprint(doc, pkg_parts, meta, em_dash_per_1000=0.0, words_count=0) -> dict:
    """Amprentă de document generat programmatic/automat, dincolo de invizibile.

    Două familii de dovezi, punctate transparent (nu e „scor AI”):
    - generator: metadate/șablon (nume de generator în core properties, data
      exactă a șablonului implicit python-docx 2013-12-23, TotalTime=0,
      revizie mică cu decalaj mare created→modified, autor ≠ modificator,
      balast de șablon: ~164 stiluri + sute de excepții latentStyles,
      stylesWithEffects mare, părți customXml rămase de la șablon);
    - vizual/structură: toate tabelele în același stil colorat „Accent”
      (Light Shading Accent 1 → albastru din definiția stilului, nu din
      document), culori/umbrire/highlight directe, Title+Subtitle și tabel
      de identificare la început, antet-branding cu majuscule, anomalii de
      ierarhie a titlurilor (H1 folosit pentru tot, enumerări a) b) c)),
      formatare directă pe aproape fiecare run, temă Office ≠ font corp,
      frecvență mare a liniuțelor lungi.
    Un document uman „frumos” poate aduna câteva puncte vizuale; verdictul
    „confirmat” cade doar pe dovezi de generator (metadate/șablon)."""
    indicators = []
    human_indicators = []

    def add(code, label, points, detail, kind):
        indicators.append({"code": code, "label": label, "points": int(points),
                           "detail": detail, "kind": kind})

    def add_human(code, label, points, detail):
        """Dovezi de document uman/editare reală în Word (contrabalansează
        punctajul vizual la verdictul neconfirmat; nu anulează niciodată
        dovezile definitive de generator din metadate)."""
        human_indicators.append({"code": code, "label": label,
                                 "points": int(points), "detail": detail})

    # --- generator: nume de instrument în metadate ---
    try:
        cp = doc.core_properties
        core_vals = {}
        for attr in ("author", "last_modified_by", "title", "subject", "keywords",
                     "category", "comments", "identifier", "version"):
            val = getattr(cp, attr, None)
            if val:
                core_vals[attr] = str(val)
        gen_re = re.compile(r"python-docx|pandoc|libreoffice|generated by|"
                            r"generat\w*\s+de\s+(python|pandoc|libre)|docx\s*generator", re.IGNORECASE)
        gen_fields = [f"{k}={v}" for k, v in core_vals.items() if gen_re.search(v)]
        if gen_fields:
            add("generator_name_in_metadata",
                "Numele unui generator în metadate (core properties)", 35,
                "; ".join(gen_fields)[:160], "generator")
        created_dt, modified_dt = cp.created, cp.modified
        if created_dt is not None:
            cdate = created_dt.strftime("%Y-%m-%d")
            if cdate == "2013-12-23" or created_dt.year <= 2013:
                add("python_docx_default_date",
                    "Data creării = șablonul implicit python-docx (2013-12-23)", 20,
                    f"created={created_dt.isoformat()}", "generator")
            elif created_dt.year < 2020 and modified_dt is not None \
                    and (modified_dt - created_dt).days > 365 \
                    and (getattr(cp, "revision", None) or 99) <= 3:
                add("template_age_gap",
                    "Creat acum ani (șablon vechi), revizie mică, modificat recent", 8,
                    f"created={cdate}, modified={modified_dt.date()}, "
                    f"revision={getattr(cp, 'revision', None)}", "generator")
        author_v = (getattr(cp, "author", "") or "").strip()
        last_v = (getattr(cp, "last_modified_by", "") or "").strip()
        if author_v and last_v and author_v != last_v:
            add("author_modified_mismatch",
                "Autor ≠ ultima modificare (document „pe computer personal”?)", 6,
                f"author={author_v}, last_modified_by={last_v}", "generator")
    except Exception:
        log.debug("ignorat", exc_info=True)
    app = (meta or {}).get("app") or {}
    if str(app.get("TotalTime", "")).strip() == "0":
        add("total_time_zero", "TotalTime=0 în docProps/app.xml (editare de 0 minute)", 8,
            "TotalTime=0", "generator")
    # --- generator: balast de șablon ---
    try:
        styles_el = doc.styles.element
        style_count = len(styles_el.findall(qn("w:style")))
        latent = styles_el.find(qn("w:latentStyles"))
        latent_n = len(latent.findall(qn("w:lsdException"))) if latent is not None else 0
    except Exception:
        style_count, latent_n = None, 0
    template_bloat = False
    if style_count is not None and style_count >= 150 and latent_n >= 250:
        template_bloat = True
        add("template_style_bloat",
            "Balast de șablon implicit: ~164 stiluri + sute de excepții latent", 12,
            f"styles={style_count}, latentStyles={latent_n}", "generator")
    swe_kb = (meta or {}).get("styles_with_effects_kb")
    if swe_kb and swe_kb > 100 and not template_bloat:
        add("styles_with_effects_bloat",
            "stylesWithEffects.xml mare (copia șablonului generatorului)", 8,
            f"stylesWithEffects={swe_kb} KB", "generator")
    custom_xml_parts = [str(p.partname) for p in (pkg_parts or [])
                        if "customxml" in str(getattr(p, "partname", "")).lower()]
    if custom_xml_parts:
        add("customxml_template_parts",
            "Părți customXml rămase de la șablon/generator", 4,
            ", ".join(custom_xml_parts[:3]), "generator")
    # --- vizual: margini în afara preseturilor academice uzuale ---
    try:
        _allowed_margins = [(30, 15, 20, 20), (30, 10, 20, 20), (25, 15, 20, 20)]
        _bad_margins = []
        for _sec in doc.sections:
            _vals = tuple(round(float(getattr(_sec, a).mm)) if getattr(_sec, a) is not None else -1
                          for a in ("left_margin", "right_margin", "top_margin", "bottom_margin"))
            if _vals[0] > 0 and all(max(abs(a - b) for a, b in zip(_vals, preset, strict=True)) > 2
                                    for preset in _allowed_margins):
                _bad_margins.append(_vals)
        if _bad_margins:
            add("nonstandard_margins",
                "Margini nestandard (în afara preseturilor academice uzuale)", 4,
                f"secțiune: L/R/T/B={_bad_margins[0]} mm", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: definiții de numerotare umflate ---
    try:
        num_defs = 0
        for part in (pkg_parts or []):
            if str(getattr(part, "partname", "")).lower().endswith("numbering.xml"):
                root, _parsed = _part_tree(part)
                if root is not None:
                    num_defs = sum(1 for el in root.iter()
                                   if isinstance(el.tag, str)
                                   and el.tag.split("}")[-1] == "abstractNum")
                break
        if num_defs >= 10:
            add("numbering_bloat", f"Definiții de numerotare neutilizate din șablon ({num_defs})",
                4, f"abstractNum={num_defs}", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: tabele toate în același stil colorat „Accent” ---
    table_style_counts = collections.Counter()
    try:
        for t in doc.tables:
            try:
                nm = t.style.name if t.style is not None else ""
            except Exception:
                nm = ""
            table_style_counts[nm or "(fără stil)"] += 1
    except Exception:
        log.debug("ignorat", exc_info=True)
    total_tables = sum(table_style_counts.values())
    accent_tables = sum(n for nm, n in table_style_counts.items()
                        if nm and nm.lower() not in ("table grid", "normal table")
                        and ("accent" in nm.lower()
                             or re.search(r"\b(light|medium|dark)\b.*\b(shading|list|grid)\b",
                                          nm.lower())))
    if total_tables >= 2 and accent_tables >= 2 and accent_tables >= 0.8 * total_tables:
        top = ", ".join(f"{nm} ×{n}" for nm, n in table_style_counts.most_common(3))
        add("accent_table_styles",
            "Toate tabelele în același stil colorat „Accent” (șablon de generator)", 18,
            f"{accent_tables}/{total_tables} tabele: {top}", "visual")
    # --- vizual: tabele fără legendă deasupra („Tabelul 1 – …” / „Таблица 1 – …”) ---
    caption_before = 0
    try:
        _children = list(doc.element.body)
        for _i, _ch in enumerate(_children):
            if _ch.tag != qn("w:tbl"):
                continue
            _prev_text = ""
            for _j in range(_i - 1, max(-1, _i - 4), -1):
                _sib = _children[_j]
                if _sib.tag == qn("w:p"):
                    _candidate = "".join((t.text or "") for t in _sib.iter(qn("w:t"))).strip()
                    if _candidate:
                        _prev_text = _candidate
                        break
                else:
                    break
            if re.match(r"\s*(tabel|tablou|table|таблиц\w*)\b", _prev_text, re.IGNORECASE):
                caption_before += 1
        if total_tables >= 4 and caption_before <= 0.25 * total_tables:
            add("missing_table_captions",
                "Tabele fără legenda standard deasupra („Tabelul 1 – …”)", 8,
                f"legende înaintea tabelelor: {caption_before}/{total_tables}", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # culori din DEFINIȚIILE stilurilor de tabel folosite (albastru „din stil”)
    try:
        styles_el = doc.styles.element
        by_name = {}
        for st in styles_el.findall(qn("w:style")):
            nm_el = st.find(qn("w:name"))
            if nm_el is not None and nm_el.get(qn("w:val")):
                by_name[nm_el.get(qn("w:val")).lower()] = st
        style_fills = collections.Counter()
        for nm in table_style_counts:
            st = by_name.get((nm or "").lower())
            if st is None:
                continue
            for el in st.iter():
                if not isinstance(el.tag, str):
                    continue
                local = el.tag.split("}")[-1]
                if local == "shd":
                    fill = (el.get(qn("w:fill")) or "").upper()
                    theme_fill = el.get(qn("w:themeFill")) or ""
                    style_fills[fill or (f"theme:{theme_fill}" if theme_fill else "(fără fill)")] += 1
                elif local == "srgbClr":
                    style_fills[(el.get("val") or "").upper()] += 1
                elif local == "color":
                    cval = (el.get(qn("w:val")) or "").upper()
                    if cval:
                        style_fills[cval] += 1
                elif local in ("top", "bottom", "left", "right", "insideH", "insideV"):
                    bcval = (el.get(qn("w:color")) or "").upper()
                    if bcval:
                        style_fills[bcval] += 1
        blue_style = {c: n for c, n in style_fills.items()
                      if c in _AI_BLUE_FILLS or c.lower().startswith("theme:accent")}
        if blue_style and (accent_tables or sum(blue_style.values()) >= 3):
            add("style_definition_blue_fills",
                "Albastru de accent în definițiile stilurilor de tabel folosite", 10,
                ", ".join(f"{c}×{n}" for c, n in sorted(blue_style.items(), key=lambda kv: -kv[1])[:5]),
                "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: culori/umbrire/highlight directe în document ---
    try:
        shd_counter = collections.Counter()
        hl_counter = collections.Counter()
        color_counter = collections.Counter()
        border_colors = collections.Counter()
        theme_refs = 0
        for root in _story_roots(doc, include_extra=False):
            for el in root.iter():
                if not isinstance(el.tag, str):
                    continue
                local = el.tag.split("}")[-1]
                if local == "shd":
                    shd_counter[(el.get(qn("w:fill")) or "").upper()
                                or f"themeFill={el.get(qn('w:themeFill'))}"] += 1
                    if el.get(qn("w:themeFill")) not in (None, ""):
                        theme_refs += 1
                elif local == "highlight":
                    hl_counter[el.get(qn("w:val"))] += 1
                elif local == "color":
                    val = (el.get(qn("w:val")) or "").upper()
                    if val and val not in ("000000", "AUTO"):
                        color_counter[val] += 1
                    if el.get(qn("w:themeColor")) is not None:
                        theme_refs += 1
                elif local in ("top", "bottom", "left", "right", "insideH", "insideV"):
                    bc = (el.get(qn("w:color")) or "").upper()
                    if bc and bc not in ("000000", "AUTO"):
                        border_colors[bc] += 1
                    if el.get(qn("w:themeColor")) is not None:
                        theme_refs += 1
        shd_total = sum(shd_counter.values())
        hl_total = sum(hl_counter.values())
        blue_direct = {c: n for c, n in color_counter.items() if c in AI_BLUE_COLORS}
        if shd_total or hl_total or blue_direct or theme_refs >= 20 or sum(border_colors.values()) >= 4:
            pts = 6
            if shd_total >= 20 or len(blue_direct) >= 3 or hl_total >= 5:
                pts = 12
            bits = []
            if shd_total:
                bits.append(f"umbrire ×{shd_total} ({', '.join(f'{c}×{n}' for c, n in shd_counter.most_common(3))})")
            if hl_total:
                bits.append(f"highlight ×{hl_total}")
            if blue_direct:
                bits.append("culori albastre AI: " + ", ".join(f"{c}×{n}" for c, n in blue_direct.items()))
            if theme_refs:
                bits.append(f"referințe themeColor/themeFill ×{theme_refs}")
            if border_colors:
                bits.append("borduri colorate ×" + str(sum(border_colors.values())))
            add("direct_color_formatting",
                "Culori/umbrire/highlight aplicate direct, în afara standardului alb-negru",
                pts, "; ".join(bits)[:180], "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: fonturi, formatare directă, temă ---
    font_chars = collections.Counter()
    size_chars = collections.Counter()
    total_runs = direct_runs = 0
    try:
        for root in _story_roots(doc, include_extra=False):
            for r in root.iter(qn("w:r")):
                if _run_has_image(r):
                    continue
                txt = _run_plain_text(r)
                if not txt.strip():
                    continue
                total_runs += 1
                _rpr = r.find(qn("w:rPr"))
                if _rpr is not None:
                    direct_runs += 1
                    _sz = _rpr.find(qn("w:sz"))
                    if _sz is not None and (_sz.get(qn("w:val")) or "").isdigit():
                        size_chars[int(_sz.get(qn("w:val")))] += len(txt)
                fname = _run_font_name(r)
                if fname:
                    font_chars[fname] += len(txt)
        if total_runs >= 100 and direct_runs >= 0.8 * total_runs:
            add("direct_formatting_everywhere",
                "Formatare directă pe aproape fiecare run (tipic pentru scripturi)", 5,
                f"{direct_runs}/{total_runs} run-uri cu rPr propriu", "visual")
        # fonturi mixte (ex. Calibri lipit din Excel în tabele) = eroare umană
        # clasică la normocontrol, NU semn de generator — contrabalansează
        if len([f for f in font_chars if f]) >= 3:
            add_human("mixed_fonts_human",
                      "Fonturi mixte în document (lipituri din Excel/Word, tipic uman)", 4,
                      ", ".join(f"{f} ({n} car.)" for f, n in font_chars.most_common(5)))
        _explicit_chars = sum(size_chars.values())
        _small_chars = sum(n for szv, n in size_chars.items() if szv <= 18)  # ≤9 pt
        if _explicit_chars >= 1000 and _small_chars >= 0.5 * _explicit_chars:
            add("tiny_table_font",
                "Text predominant la 9 pt sau mai mic (tabele „îndesate” de script)", 4,
                f"{_small_chars}/{_explicit_chars} caractere cu dimensiune explicită ≤9 pt", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    main_font = font_chars.most_common(1)[0][0] if font_chars else ""
    try:
        theme_latins = []
        for part in (pkg_parts or []):
            pname = str(getattr(part, "partname", "")).lower()
            if "theme" in pname and pname.endswith(".xml"):
                root, _parsed = _part_tree(part)
                if root is not None:
                    for el in root.iter():
                        if isinstance(el.tag, str) and el.tag.split("}")[-1] == "latin":
                            tf = (el.get("typeface") or "").strip()
                            if tf:
                                theme_latins.append(tf)
                break
        if theme_latins and main_font and theme_latins[0].lower() != main_font.lower():
            add("theme_body_font_mismatch",
                "Tema Office (major) ≠ fontul corpului — document re-tematizat de generator", 4,
                f"temă major={theme_latins[0]}, corp={main_font}", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: titluri (anomalii de ierarhie) + structură academică umană ---
    try:
        heads = []
        for p in doc.paragraphs:
            try:
                if heading_level(p):
                    heads.append(p)
            except Exception:
                continue

        def _norm_heading(txt):
            dec = unicodedata.normalize("NFKD", txt or "")
            stripped = "".join(c for c in dec if not unicodedata.combining(c))
            return re.sub(r"^[\d\.\s]+", "", stripped.lower()).strip(" .:—-–")

        _structural = {
            "cuprins", "continut", "soderzhanie", "содержание", "contents",
            "introducere", "introducție", "introducție".replace("ție", "tie"),
            "введение", "introduction",
            "concluzii", "concluzie", "заключение", "conclusion", "conclusions",
            "bibliografie", "bibliograph", "referinte", "referințe",
            "список использованных источников", "список литературы",
            "references", "bibliography",
            "anexe", "anexa", "приложения", "appendices", "appendix",
            "abstract", "rezumat", "аннотация",
        }
        _structural.discard("bibliograph")
        _found_structural = set()
        for _p in heads:
            _n = _norm_heading(_p.text)
            for _phrase in _structural:
                if _n == _phrase or _n.startswith(_phrase + " "):
                    _found_structural.add(_phrase)
                    break
        if len(_found_structural) >= 2:
            add_human("structural_headings_human",
                      "Elemente structurale academice prezente ca titluri "
                      "(cuprins/introducere/concluzii/bibliografie…)",
                      6 if len(_found_structural) >= 3 else 4,
                      ", ".join(sorted(_found_structural)[:6]))
        _dot_leaders = sum(1 for _p in doc.paragraphs
                            if re.search(r"\.{5,}\s*\d+\s*$", _p.text or ""))
        if _dot_leaders >= 3:
            add_human("manual_toc_dot_leaders",
                      "Cuprins manual cu puncte de trecere (lucru manual în Word)", 5,
                      f"{_dot_leaders} rânduri cu puncte de trecere")
        try:
            _has_toc = bool(_doc_has_toc(doc))
        except Exception:
            _has_toc = False
        _toc_present = _has_toc or _dot_leaders >= 3 or any(
            _norm_heading(_p.text).startswith(("cuprins", "содержание", "contents"))
            for _p in heads)
        if (words_count or 0) >= 6000 and not _toc_present and len(_found_structural) < 2:
            add("missing_academic_structure",
                "Document lung fără structură academică clasică (cuprins/introducere/concluzii/bibliografie)",
                8, f"~{words_count} cuvinte, elemente structurale={len(_found_structural)}, TOC={_toc_present}",
                "visual")
        # aliniamente diferite la același nivel de titlu = neuniformitate umană
        _align_by_level = {}
        for _p in heads:
            if _p.alignment is not None:
                _align_by_level.setdefault(((_p.style.name or "").lower()),
                                           set()).add(str(_p.alignment))
        if any(len(v) >= 2 for v in _align_by_level.values()):
            add_human("heading_alignment_variance",
                      "Aliniamente diferite pentru titluri de același nivel (neuniformitate umană)", 3,
                      "; ".join(f"{k}: {len(v)} variante" for k, v in _align_by_level.items() if len(v) >= 2))
        # capitolele încep pe pagină nouă (H1) — practică umană GOST; flux continuu = script
        _body_children = list(doc.element.body)
        _child_index = {id(ch): i for i, ch in enumerate(_body_children)}
        _h1_paras = [p for p in heads if ((_p.style.name or "").lower() == "heading 1")]
        if len(_h1_paras) >= 5:
            def _preceded_by_pagebreak(_p):
                _pr = _p._p.pPr
                if _pr is not None and _pr.find(qn("w:pageBreakBefore")) is not None:
                    return True
                _idx = _child_index.get(id(_p._p))
                if _idx is not None and _idx > 0:
                    _prev = _body_children[_idx - 1]
                    return _prev.tag == qn("w:p") and any(
                        br.get(qn("w:type")) == "page" for br in _prev.iter(qn("w:br")))
                return False

            _pb_n = sum(1 for _p in _h1_paras if _preceded_by_pagebreak(_p))
            if _pb_n >= 0.8 * len(_h1_paras):
                add_human("chapters_start_new_page",
                          "Capitolele (H1) încep pe pagină nouă, ca la om", 4,
                          f"{_pb_n}/{len(_h1_paras)} titluri H1 cu început de pagină")
            elif _pb_n < 0.3 * len(_h1_paras):
                add("chapters_flow_continuous",
                    "Capitolele curg continuu, fără început de pagină nouă", 6,
                    f"doar {_pb_n}/{len(_h1_paras)} titluri H1 încep pagină nouă", "visual")
        if len(heads) >= 5:
            h1_n = sum(1 for p in heads
                       if (p.style.name or "").lower() == "heading 1")
            letter_n = sum(1 for p in heads
                           if re.match(r"^\s*[A-Za-zĂÂÎȘȚăâîșț]\s*\)\s+", p.text or ""))
            nonum_n = sum(1 for p in heads
                          if (p.text or "").strip() and not HEADING_NUM_RE.match((p.text or "").strip()))
            if letter_n >= 3 or h1_n >= 0.5 * len(heads):
                add("heading_hierarchy_anomalies",
                    "Ierarhie de titluri tipică generării: același nivel pentru tot / a) b) c)",
                    8, f"titluri={len(heads)}, Heading 1={h1_n}, enumerări literale={letter_n}, "
                       f"fără numerotare={nonum_n}", "visual")
        # figuri fără legendă (figure/рисунок/figura)
        try:
            _n_images = len(doc.inline_shapes)
        except Exception:
            _n_images = 0
        if _n_images >= 5:
            _fig_caps = sum(1 for _p in doc.paragraphs
                            if re.match(r"\s*(figura|fig\.|рисунок|figure)\b",
                                         _norm_heading(_p.text), re.IGNORECASE))
            if _fig_caps < 0.25 * _n_images:
                add("missing_figure_captions",
                    "Imagini multe, legende de figură aproape absente", 5,
                    f"{_fig_caps} legende la {_n_images} imagini", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: Title/Subtitle + tabel de identificare la început ---
    try:
        first_text_paras = [p for p in doc.paragraphs if (p.text or "").strip()][:2]
        title_style_n = sum(1 for p in first_text_paras
                            if (p.style.name or "").lower() in ("title", "subtitle", "titlu", "subtitlu"))
        control_table = False
        control_detail = ""
        body_children = list(doc.element.body)
        first_tbl_idx = next((i for i, ch in enumerate(body_children) if ch.tag == qn("w:tbl")), None)
        first_head_idx = None
        for i, ch in enumerate(body_children):
            if ch.tag == qn("w:p"):
                try:
                    # doar titluri reale de secțiune (Title/Subtitle nu contează aici)
                    para = Paragraph(ch, doc)
                    if (para.style.name or "").lower().startswith("heading"):
                        first_head_idx = i
                        break
                except Exception:
                    continue
        if first_tbl_idx is not None and first_tbl_idx <= 15 \
                and (first_head_idx is None or first_tbl_idx < first_head_idx) and doc.tables:
            t0 = doc.tables[0]
            if len(t0.rows) >= 3 and len(t0.columns) == 2:
                head0 = " ".join(c.text for c in t0.rows[0].cells).lower()
                labels = " ".join(r.cells[0].text for r in t0.rows[1:] if r.cells).lower()
                if re.search(r"valoare|value|detalii|informa", head0) \
                        or sum(1 for w in ("elev", "student", "autor", "grupa", "data",
                                           "produs", "tema", "nume")
                               if re.search(rf"\b{w}", labels)) >= 2:
                    control_table = True
                    control_detail = f"primul tabel ({len(t0.rows)}×2): „{t0.rows[0].cells[0].text.strip()} | {t0.rows[0].cells[1].text.strip()}”"
        # pagina de titlu umană: linii de semnătură / „admis” / oraș+an
        _first_paras = []
        _limit = first_head_idx if first_head_idx is not None else len(body_children)
        for _ch in body_children[:_limit]:
            if _ch.tag == qn("w:p"):
                _first_paras.append("".join((t.text or "") for t in _ch.iter(qn("w:t"))))
            elif _ch.tag == qn("w:tbl"):
                _first_paras.append(" ".join((t.text or "") for t in _ch.iter(qn("w:t"))))
        _first_text = "\n".join(_first_paras)
        _first_lower = _first_text.lower()
        _sig_score, _sig_bits = 0, []
        if re.search(r"_{3,}", _first_text):
            _sig_score += 3; _sig_bits.append("linii de semnătură (____)")
        if re.search(r"admis|допустит|допущен", _first_lower):
            _sig_score += 3; _sig_bits.append("mențiunea „admis/dopusțit”")
        if re.search(r"подпис|semnat|signature", _first_lower):
            _sig_score += 2; _sig_bits.append("cuvinte de semnătură")
        if any(re.match(r"^\s*[A-ZĂÂÎȘȚA-Я][\w\- ]{1,30}\s+(19|20)\d{2}\s*г?\.?\s*$", _t.strip())
               for _t in _first_paras if _t.strip()):
            _sig_score += 2; _sig_bits.append("oraș + an pe pagina de titlu")
        _sig_score = min(_sig_score, 8)
        if _sig_score:
            add_human("human_title_page_signatures",
                      "Pagina de titlu cu semnături / admis / oraș+an (șablon uman)", _sig_score,
                      "; ".join(_sig_bits))
        elif (words_count or 0) >= 1500 and (title_style_n or control_table):
            add("missing_title_requisites",
                "Fără pagina de titlu clasică: nicio linie de semnătură, fără „admis”, fără oraș+an",
                5, "în zona de început (înaintea primului titlu de secțiune)", "visual")
        if control_table and title_style_n:
            add("title_and_id_table",
                "Title/Subtitle + tabel de identificare la început (schelet de șablon)", 12,
                control_detail, "visual")
        elif control_table:
            add("id_table_at_start",
                "Tabel de identificare (label/valoare) chiar la început, înaintea titlurilor", 8,
                control_detail, "visual")
        elif title_style_n >= 2:
            add("title_subtitle_styles", "Deschidere cu stilurile Title + Subtitle", 4,
                "primele paragrafe: Title/Subtitle", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- vizual: antet-branding ---
    try:
        header_text = ""
        for section in doc.sections:
            for part in (section.header, section.first_page_header):
                try:
                    if part is not None and len(part.paragraphs):
                        txt = " ".join(p.text for p in part.paragraphs).strip()
                        if len(txt) > len(header_text):
                            header_text = txt
                except Exception:
                    continue
        if header_text:
            letters = [c for c in header_text if c.isalpha()]
            upper_ratio = (sum(1 for c in letters if c.isupper()) / len(letters)) if letters else 0
            separators = sum(header_text.count(c) for c in ("•", "|", "—"))
            if (letters and upper_ratio >= 0.7 and len(letters) >= 10) or separators >= 2:
                add("header_branding",
                    "Antet de tip „brand”: nume/grup + separatori, majuscule", 6,
                    f"„{header_text[:80]}”", "visual")
    except Exception:
        log.debug("ignorat", exc_info=True)
    # --- uman: istoric de editare plauzibil, comentarii, PAGE, legende GOST ---
    try:
        _plaus, _plaus_bits = 0, []
        try:
            _cp2 = doc.core_properties
            _tt_raw = str(app.get("TotalTime", "")).strip()
            _tt = int(float(_tt_raw)) if _tt_raw else 0
        except Exception:
            _cp2, _tt = None, 0
        if _tt >= 10:
            _plaus += 3; _plaus_bits.append(f"TotalTime={_tt} min")
        if _cp2 is not None:
            try:
                if int(getattr(_cp2, "revision", 0) or 0) >= 3:
                    _plaus += 2; _plaus_bits.append(f"revision={_cp2.revision}")
            except Exception:
                log.debug("ignorat", exc_info=True)
            try:
                if _cp2.created is not None and _cp2.modified is not None \
                        and _cp2.modified > _cp2.created \
                        and (_cp2.modified - _cp2.created).days <= 365:
                    _plaus += 2; _plaus_bits.append("created→modified în același an")
            except Exception:
                log.debug("ignorat", exc_info=True)
            _a2 = (getattr(_cp2, "author", "") or "").strip()
            _l2 = (getattr(_cp2, "last_modified_by", "") or "").strip()
            if _a2 and _l2 and _a2 == _l2:
                _plaus += 2; _plaus_bits.append(f"autor=modificator ({_a2})")
        if _plaus >= 4:
            add_human("plausible_edit_history",
                      "Istoric de editare plauzibil pentru un autor uman", min(_plaus, 8),
                      "; ".join(_plaus_bits))
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        _comment_bits = []
        _n_comments = 0
        for _part in (pkg_parts or []):
            if not str(getattr(_part, "partname", "")).lower().endswith("comments.xml"):
                continue
            _root, _parsed = _part_tree(_part)
            if _root is None:
                continue
            for _el in _root.iter():
                if isinstance(_el.tag, str) and _el.tag.split("}")[-1] == "comment":
                    _n_comments += 1
                    _au = _el.get(qn("w:author")) or ""
                    if _au and _au not in _comment_bits:
                        _comment_bits.append(_au)
        if _n_comments:
            add_human("supervisor_comments",
                      "Comentarii de proces (corecții de conducător/profesor)", 3,
                      f"{_n_comments} comentarii" + (f" de la {', '.join(_comment_bits[:3])}" if _comment_bits else ""))
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        _has_page_field = False
        for _sec in doc.sections:
            for _part in (_sec.footer, _sec.first_page_footer):
                try:
                    if _part is not None and any(
                            "PAGE" in ((it.text or "").upper())
                            for it in _part._element.iter(qn("w:instrText"))):
                        _has_page_field = True
                except Exception:
                    continue
        if _has_page_field:
            add_human("page_number_field",
                      "Numerotare de pagină cu câmp PAGE în subsol", 2,
                      "instrText PAGE prezent în subsol")
    except Exception:
        log.debug("ignorat", exc_info=True)
    try:
        if total_tables >= 2 and not accent_tables and caption_before >= 0.5 * total_tables:
            add_human("gost_table_captions_bw",
                      "Tabele alb-negru cu legendă deasupra (stil GOST/RM)", 4,
                      f"legende înaintea tabelelor: {caption_before}/{total_tables}, fără stiluri Accent")
    except Exception:
        log.debug("ignorat", exc_info=True)
    if em_dash_per_1000 and float(em_dash_per_1000) >= 10:
        add("em_dash_frequency",
            "Frecvență foarte mare a liniuțelor lungi (—)", 5,
            f"{em_dash_per_1000} la 1000 de cuvinte", "visual")

    gen_points = sum(i["points"] for i in indicators if i["kind"] == "generator")
    vis_points = sum(i["points"] for i in indicators if i["kind"] == "visual")
    overall = gen_points + vis_points
    human_points = sum(i["points"] for i in human_indicators)
    human_applied = min(human_points, 20)
    effective = max(0, overall - human_applied)
    codes = {i["code"] for i in indicators}
    if codes & {"generator_name_in_metadata", "python_docx_default_date"}:
        # dovezile definitive de generator nu se anulează cu elemente „umane”
        verdict_code = "confirmed_programmatic"
        verdict_ro = "Generat programatic, confirmat tehnic (metadate, șablon)"
    elif effective >= 45:
        verdict_code = "likely_programmatic"
        verdict_ro = "Amprentă tipică generării automate, foarte probabilă"
    elif effective >= 25:
        verdict_code = "suspect_programmatic"
        verdict_ro = "Amprentă suspectă de generare automată, posibilă"
    elif effective >= 10:
        verdict_code = "weak_fingerprint"
        verdict_ro = "Câteva elemente atipice, neconcludent"
    else:
        verdict_code = "none"
        verdict_ro = "Nicio amprentă de generator/vizuală detectată"
    indicators.sort(key=lambda i: -i["points"])
    human_indicators.sort(key=lambda i: -i["points"])
    return {
        "verdict_code": verdict_code, "verdict_ro": verdict_ro,
        "generator_points": gen_points, "visual_points": vis_points,
        "overall_points": overall,
        "human_points": human_points, "human_points_applied": human_applied,
        "effective_points": effective,
        "indicators": indicators, "human_indicators": human_indicators,
        "table_styles": dict(table_style_counts.most_common(5)),
        "fonts": dict(font_chars.most_common(5)),
    }


def scan_ai_traces_doc(doc, source_name: str = "") -> dict:
    """Raport detaliat al urmelor AI/tehnice. NU modifică documentul."""
    rep = {
        "file": source_name or "",
        "paragraphs": 0, "words": 0,
        "invisible_unicode": {"total": 0, "by_category": {}, "nbsp": 0},
        "unicode_examples": [],
        "hidden_runs": {"total_runs": 0, "chars": 0, "by_reason": {}, "examples": []},
        "ai_citations": {"total": 0, "by_pattern": {}, "examples": []},
        "chat_residue": {"total": 0, "by_pattern": {}, "examples": []},
        "hyperlink_tracking": {"links": 0, "ai_params": 0, "hosts": []},
        "trailing_whitespace_paragraphs": 0,
        "metadata": {"core_populated": {}, "app": {}, "flags": [],
                     "style_count": None, "styles_with_effects_kb": None,
                     "session_ids": 0},
        "custom_properties": {"total": 0, "names": [], "ai_matched": []},
        "tracked_changes": {"insertions": 0, "deletions": 0, "comments": 0,
                            "footnotes": 0, "endnotes": 0},
        "style_indicators": {"em_dash": 0, "em_dash_per_1000_words": 0.0,
                             "phrases": {}, "examples": []},
        "generator_fingerprint": {
            "verdict_code": "none",
            "verdict_ro": "Nicio amprentă de generator/vizuală detectată",
            "generator_points": 0, "visual_points": 0, "overall_points": 0,
            "indicators": []},
        "technical_findings": 0,
    }
    roots = _story_roots(doc, include_extra=True)
    seen_para = set()
    keepalive = []  # ține proxy-urile lxml în viață: id() se poate reutiliza altfel
    examples_per_cat = {}
    for root in roots:
        for p_el in root.iter(qn("w:p")):
            keepalive.append(p_el)
            if id(p_el) in seen_para:
                continue
            seen_para.add(id(p_el))
            text = _paragraph_scan_text(p_el)
            rep["paragraphs"] += 1
            if not text.strip():
                continue
            rep["words"] += len(text.split())
            rep["style_indicators"]["em_dash"] += text.count("\u2014")
            if re.search(r"[ \t]{3,}$", text):
                rep["trailing_whitespace_paragraphs"] += 1
            if _RE_ANY_AI_CHAR.search(text):
                for idx, ch in enumerate(text):
                    cat = _ai_char_category(ch)
                    if not cat:
                        continue
                    byc = rep["invisible_unicode"]["by_category"]
                    byc[cat] = byc.get(cat, 0) + 1
                    rep["invisible_unicode"]["total"] += 1
                    if cat == "nbsp":
                        rep["invisible_unicode"]["nbsp"] += 1
                    if examples_per_cat.get(cat, 0) < 2 and len(rep["unicode_examples"]) < 25:
                        examples_per_cat[cat] = examples_per_cat.get(cat, 0) + 1
                        rep["unicode_examples"].append({
                            "category": cat, "codepoint": f"U+{ord(ch):04X}",
                            "context": _visible_context(text, idx)})
            for label, rx in AI_CITATION_RES:
                matches = list(rx.finditer(text))
                if matches:
                    rep["ai_citations"]["by_pattern"][label] = \
                        rep["ai_citations"]["by_pattern"].get(label, 0) + len(matches)
                    rep["ai_citations"]["total"] += len(matches)
                    if len(rep["ai_citations"]["examples"]) < 10:
                        rep["ai_citations"]["examples"].append(
                            {"pattern": label, "context": _visible_context(text, matches[0].start())})
            for label, rx in CHAT_RESIDUE_PATTERNS:
                matches = list(rx.finditer(text))
                if matches:
                    cr = rep["chat_residue"]
                    cr["by_pattern"][label] = cr["by_pattern"].get(label, 0) + len(matches)
                    cr["total"] += len(matches)
                    if len(cr["examples"]) < 10:
                        cr["examples"].append(
                            {"pattern": label, "context": _visible_context(text, matches[0].start())})
            for label, rx in AI_PHRASE_PATTERNS:
                n = len(rx.findall(text))
                if n:
                    rep["style_indicators"]["phrases"][label] = \
                        rep["style_indicators"]["phrases"].get(label, 0) + n
                    if len(rep["style_indicators"]["examples"]) < 10:
                        m = rx.search(text)
                        rep["style_indicators"]["examples"].append(
                            {"pattern": label, "context": _visible_context(text, m.start())})
    # run-uri ascunse (vanish / alb / font minuscul)
    for root in roots:
        for r in root.iter(qn("w:r")):
            if _run_has_image(r):
                continue
            reason = _hidden_run_reason(r)
            if not reason:
                continue
            text = _run_plain_text(r)
            if not text.strip():
                continue
            byr = rep["hidden_runs"]["by_reason"]
            byr[reason] = byr.get(reason, 0) + 1
            rep["hidden_runs"]["total_runs"] += 1
            rep["hidden_runs"]["chars"] += len(text)
            if len(rep["hidden_runs"]["examples"]) < 10:
                rep["hidden_runs"]["examples"].append({
                    "reason": reason, "text": re.sub(r"\s+", " ", text).strip()[:80]})
    # revizii + comentarii/note
    for root in roots:
        for tag, key in (("w:ins", "insertions"), ("w:del", "deletions")):
            n = len(list(root.iter(qn(tag))))
            if n:
                rep["tracked_changes"][key] += n
    for part in _extra_story_parts(doc):
        pname = str(getattr(part, "partname", "")).lower()
        root, _parsed = _part_tree(part)
        if root is None:
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = el.tag.split("}")[-1]
            if local == "comment":
                rep["tracked_changes"]["comments"] += 1
            elif local in ("footnote", "endnote"):
                if (el.get(qn("w:type")) or "") in ("separator", "continuationSeparator",
                                                    "continuationNotice"):
                    continue
                if "".join((t.text or "") for t in el.iter(qn("w:t"))).strip():
                    rep["tracked_changes"][local + "s"] += 1
    # hyperlink-uri cu parametri de tracking AI
    hosts = set()
    try:
        pkg_parts = list(doc.part.package.iter_parts())
    except Exception:
        pkg_parts = []
    seen_rel = set()
    for part in pkg_parts:
        try:
            rels = list(part.rels.values())
        except Exception:
            continue
        for rel in rels:
            if id(rel) in seen_rel:
                continue
            seen_rel.add(id(rel))
            try:
                if not rel.is_external:
                    continue
                target = rel.target_ref
            except Exception:
                continue
            if not isinstance(target, str):
                continue
            _new, removed = _strip_ai_tracking_from_url(target)
            if removed:
                rep["hyperlink_tracking"]["links"] += 1
                rep["hyperlink_tracking"]["ai_params"] += removed
                host = urlsplit(target).hostname
                if host:
                    hosts.add(host)
    rep["hyperlink_tracking"]["hosts"] = sorted(hosts)
    # metadate + amprente de generator
    meta = rep["metadata"]
    try:
        cp = doc.core_properties
        for attr in ("author", "last_modified_by", "title", "subject", "keywords",
                     "category", "comments", "identifier", "version", "language"):
            val = getattr(cp, attr, None)
            if val:
                meta["core_populated"][attr] = str(val)
        for attr in ("created", "modified"):
            val = getattr(cp, attr, None)
            if val is not None:
                meta["core_populated"][attr] = val.isoformat()
        if getattr(cp, "revision", None):
            meta["core_populated"]["revision"] = str(cp.revision)
        blob = " ".join(meta["core_populated"].values()).lower()
        if "python-docx" in blob:
            meta["flags"].append("„python-docx” în metadate")
        created = meta["core_populated"].get("created", "")
        if str(created)[:4].isdigit() and int(str(created)[:4]) < 2020:
            meta["flags"].append(f"data creării din șablon vechi ({str(created)[:4]})")
    except Exception:
        log.debug("ignorat", exc_info=True)
    for part in pkg_parts:
        pname = str(getattr(part, "partname", "")).lower()
        try:
            blob = part.blob or b""
        except Exception:
            blob = b""
        if blob:
            meta["session_ids"] += len(re.findall(rb"rsid|paraId|textId", blob))
        if pname.endswith("styleswitheffects.xml"):
            meta["styles_with_effects_kb"] = len(blob) // 1024
        if pname.endswith("docprops/app.xml") and blob:
            root, _parsed = _part_tree(part)
            if root is not None:
                for node in root.iter():
                    if isinstance(node.tag, str):
                        local = node.tag.split("}")[-1]
                        if local in ("Application", "Company", "Manager", "Template",
                                     "TotalTime", "AppVersion") and (node.text or "").strip():
                            meta["app"][local] = node.text.strip()
    if meta["app"].get("Application") and meta["app"]["Application"] != "Microsoft Office Word":
        meta["flags"].append(f"Application = „{meta['app']['Application']}”")
    try:
        meta["style_count"] = len(doc.styles.element.findall(qn("w:style")))
    except Exception:
        log.debug("ignorat", exc_info=True)
    names = [name for name, _el, _p, _r, _parsed in _custom_properties(doc)]
    rep["custom_properties"] = {
        "total": len(names), "names": names[:30],
        "ai_matched": [n for n in names if AI_CUSTOM_PROP_RE.search(n or "")][:30]}
    if rep["custom_properties"]["ai_matched"]:
        meta["flags"].append("proprietăți custom care numesc un instrument AI/generator")
    if rep["words"]:
        rep["style_indicators"]["em_dash_per_1000_words"] = round(
            1000.0 * rep["style_indicators"]["em_dash"] / rep["words"], 1)
    # Amprenta vizuală/structurală + de generator (independentă de invizibile:
    # un document poate avea 0 invizibile și totuși fi generat programmatic)
    try:
        rep["generator_fingerprint"] = _generator_fingerprint(
            doc, pkg_parts, meta, rep["style_indicators"]["em_dash_per_1000_words"],
            words_count=rep["words"])
    except Exception:
        log.debug("ignorat", exc_info=True)
    rep["technical_findings"] = (
        rep["invisible_unicode"]["total"] + rep["hidden_runs"]["total_runs"]
        + rep["ai_citations"]["total"] + rep["hyperlink_tracking"]["ai_params"]
        + len(rep["custom_properties"]["ai_matched"]))
    return rep


def scan_ai_traces(src_path: str) -> dict:
    """Deschide documentul și îl scanează. Ridică ValueError cu mesaj clar."""
    if not os.path.isfile(src_path):
        raise ValueError(f"Fișierul nu există: {src_path}")
    if os.path.splitext(src_path)[1].lower() != ".docx":
        raise ValueError("Doar fișierele .docx sunt suportate.")
    try:
        doc = Document(src_path)
    except Exception as e:
        raise ValueError(
            f"Nu pot deschide documentul (posibil protejat cu parolă sau corupt): {e}") from e
    return scan_ai_traces_doc(doc, os.path.basename(src_path))


_AI_CAT_LABELS_RO = {
    "nbsp": "NBSP (U+00A0)", "unicode_spaces": "spații Unicode exotice",
    "line_paragraph_sep": "separatori de linie/paragraf invizibili",
    "zwsp": "zero-width space (U+200B)", "zwj_zwnj": "zero-width joiner/non-joiner",
    "word_joiner_bom": "word joiner / BOM / 180E", "soft_hyphen": "soft hyphen (U+00AD)",
    "bidi_marks": "mărci bidi LRM/RLM", "bidi_controls": "controale bidi (embeddings/overrides)",
    "bidi_deprecated": "controale bidi depreciate", "invisible_operators": "operatori matematici invizibili",
    "tag_chars": "caractere-tag invizibile (smuggling)", "variation_selectors": "variation selectors",
    "control_chars": "caractere de control", "math_alphanumeric": "litere/cifre matematice (fake bold)",
    "fullwidth": "caractere fullwidth",
}
_HIDDEN_REASON_LABELS_RO = {
    "vanish": "text ascuns (w:vanish/specVanish/webHidden)",
    "white_text": "text alb pe fond deschis (invizibil pe pagină)",
    "tiny_font": "font minuscul ≤2 pt",
}


def format_ai_scan_report(rep: dict) -> str:
    """Text românesc, lizibil în fereastra de dialog și salvabil ca .txt."""
    fp = rep.get("generator_fingerprint") or {}
    lines = [f"RAPORT SCANARE AI — {rep.get('file') or 'document.docx'}",
             "Documentul NU a fost modificat de scanare.",
             "",
             f"VERDICT: {fp.get('verdict_ro', 'Nicio amprentă de generator/vizuală detectată')}",
             f"  Scor amprentă generator (metadate/șablon): {fp.get('generator_points', 0)} pct; "
             f"vizual/structură: {fp.get('visual_points', 0)} pct "
             f"(total {fp.get('overall_points', 0)} pct — euristică transparentă, detalii mai jos)"]
    if fp.get("human_indicators"):
        lines.append(f"  Dovezi contrare (document uman/editare Word): {fp.get('human_points', 0)} pct "
                     f"(aplicate la verdict: −{fp.get('human_points_applied', 0)}, "
                     f"scor efectiv {fp.get('effective_points', fp.get('overall_points', 0))} pct)")
    if not rep.get("technical_findings") and fp.get("overall_points"):
        lines.append("  ⚠ Atenție: 0 urme invizibile NU înseamnă „document uman” — "
                     "verdictul de mai sus se bazează pe metadate și pe structura vizuală.")
    lines += ["",
              "=== REZUMAT TEHNIC (invizibile/ascunse) ===",
              f"Urme tehnice invizibile/ascunse/citări detectate (total): {rep.get('technical_findings', 0)}",
             f"  caractere invizibile Unicode: {rep['invisible_unicode']['total']}",
             f"  run-uri ascunse (XML): {rep['hidden_runs']['total_runs']} "
             f"({rep['hidden_runs']['chars']} caractere)",
             f"  fragmente de citare AI: {rep['ai_citations']['total']}",
             f"  parametri de tracking AI în linkuri: {rep['hyperlink_tracking']['ai_params']}",
             f"  proprietăți custom AI/generator: {len(rep['custom_properties']['ai_matched'])}",
             f"  ID-uri de sesiune Word (rsid/paraId/textId în XML): {rep['metadata']['session_ids']}",
             "    (acestea apar și în documente Word legitime; curățarea le elimină)",
             "",
             "=== CARACTERE INVIZIBILE (Unicode) ==="]
    byc = rep["invisible_unicode"]["by_category"]
    if byc:
        for cat, n in sorted(byc.items(), key=lambda kv: -kv[1]):
            lines.append(f"  {_AI_CAT_LABELS_RO.get(cat, cat)}: {n}")
        for ex in rep["unicode_examples"]:
            lines.append(f"    ex. <{ex['codepoint']}> …{ex['context']}…")
    else:
        lines.append("  Niciun caracter invizibil detectat.")
    lines += ["", "=== TEXT ASCUND ÎN XML (INVIZIBIL ÎN WORD) ==="]
    byr = rep["hidden_runs"]["by_reason"]
    if byr:
        for reason, n in sorted(byr.items(), key=lambda kv: -kv[1]):
            lines.append(f"  {_HIDDEN_REASON_LABELS_RO.get(reason, reason)}: {n} run-uri")
        for ex in rep["hidden_runs"]["examples"]:
            lines.append(f"    ex. [{ex['reason']}] „{ex['text']}”")
    else:
        lines.append("  Niciun run ascuns detectat.")
    lines += ["", "=== CITĂRI ȘI LINKURI AI ==="]
    if rep["ai_citations"]["total"]:
        for label, n in sorted(rep["ai_citations"]["by_pattern"].items(), key=lambda kv: -kv[1]):
            lines.append(f"  {label}: {n}")
        for ex in rep["ai_citations"]["examples"]:
            lines.append(f"    ex. …{ex['context']}…")
    else:
        lines.append("  Niciun fragment de citare AI detectat.")
    hl = rep["hyperlink_tracking"]
    lines.append(f"  linkuri cu parametri AI (ex. utm_source=chatgpt.com): {hl['links']} "
                 f"({hl['ai_params']} parametri"
                 + (f", gazde: {', '.join(hl['hosts'])}" if hl["hosts"] else "") + ")")
    cr = rep.get("chat_residue") or {"total": 0}
    lines += ["", "=== RESTURI DE CHAT ȘI ȘABLOANE NECOMPLETATE (de corectat manual) ==="]
    if cr["total"]:
        for label, n in sorted(cr["by_pattern"].items(), key=lambda kv: -kv[1]):
            lines.append(f"  {label}: {n}")
        for ex in cr["examples"]:
            lines.append(f"    ex. …{ex['context']}…")
        lines.append("  Curățarea NU le șterge: sunt text vizibil, trebuie recitit și corectat.")
    else:
        lines.append("  Nimic găsit.")
    lines += ["", "=== METADATE ȘI AMPRENTE DE GENERATOR ==="]
    for flag in rep["metadata"]["flags"]:
        lines.append(f"  ⚠ {flag}")
    if rep["metadata"]["core_populated"]:
        lines.append("  core properties completate: "
                     + ", ".join(f"{k}={v}" for k, v in rep["metadata"]["core_populated"].items()))
    if rep["metadata"]["app"]:
        lines.append("  docProps/app.xml: "
                     + ", ".join(f"{k}={v}" for k, v in rep["metadata"]["app"].items()))
    lines.append(f"  stiluri definite: {rep['metadata']['style_count']}, "
                 f"stylesWithEffects: {rep['metadata']['styles_with_effects_kb']} KB")
    cp = rep["custom_properties"]
    lines.append(f"  proprietăți custom: {cp['total']}"
                 + (f" ({', '.join(cp['names'])})" if cp["names"] else ""))
    if cp["ai_matched"]:
        lines.append(f"  ⚠ numesc un instrument AI/generator: {', '.join(cp['ai_matched'])}")
    if not rep["metadata"]["flags"] and not rep["metadata"]["core_populated"] \
            and not rep["metadata"]["app"] and not cp["ai_matched"]:
        lines.append("  Nicio amprentă de generator detectată în metadate.")
    lines += ["", "=== AMPRENTĂ VIZUALĂ/STRUCTURALĂ ȘI DE GENERATOR ==="]
    if fp.get("indicators"):
        for ind in fp["indicators"]:
            kind_ro = "generator" if ind.get("kind") == "generator" else "vizual"
            lines.append(f"  [{ind.get('points', 0)} pct · {kind_ro}] {ind.get('label', '')} — {ind.get('detail', '')}")
        lines.append("  Notă: culorile albastre pot veni din definițiile stilurilor "
                     "(ex. „Light Shading Accent 1”), nu doar din document — le analizăm și pe acelea.")
    else:
        lines.append("  Nicio amprentă vizuală/structurală de generator detectată.")
    if fp.get("human_indicators"):
        lines.append("  Dovezi contrare — semne de lucru uman în Word (comparate cu "
                     "diplome/cursuri reale: titlu cu semnături, conținut cu puncte de trecere, "
                     "structură clasică, istoric plauzibil):")
        for hind in fp["human_indicators"]:
            lines.append(f"    [−{hind.get('points', 0)} pct] {hind.get('label', '')} — {hind.get('detail', '')}")
    else:
        lines.append("  Nicio dovadă de editare umană detectată "
                     "(fără semnături pe titlu, fără conținut manual, fără istoric plauzibil).")
    tc = rep["tracked_changes"]
    lines += ["", "=== REVIZII, COMENTARII, NOTE ===",
              f"  modificări urmărite (track changes): inserări={tc['insertions']}, "
              f"ștergeri={tc['deletions']} (curățarea profundă le ACCEPTĂ)",
              f"  comentarii: {tc['comments']} (raportate, NU se șterg automat), "
              f"note de subsol: {tc['footnotes']}, note de sfârșit: {tc['endnotes']}"]
    if rep["trailing_whitespace_paragraphs"]:
        lines += ["", "=== SPAȚII FINALE SUSPECTE ===",
                  f"  {rep['trailing_whitespace_paragraphs']} paragrafe se termină cu ≥3 spații/taburi "
                  "(posibilă codificare SNOW; curățarea le taie)."]
    si = rep["style_indicators"]
    lines += ["", "=== INDICATORI STILISTICI (nu dovedesc autoratul AI) ===",
              f"  cuvinte: ~{rep['words']}, liniuțe lungi (—): {si['em_dash']} "
              f"({si['em_dash_per_1000_words']} la 1000 de cuvinte)"]
    if si["phrases"]:
        for label, n in sorted(si["phrases"].items(), key=lambda kv: -kv[1]):
            lines.append(f"  formulă „{label}”: {n}")
        for ex in si["examples"]:
            lines.append(f"    ex. …{ex['context']}…")
    else:
        lines.append("  Nicio formulă tipică AI detectată.")
    lines += ["",
              "Notă: indicatorii stilistici apar și în texte umane și nu constituie",
              "o dovadă de autorat AI. Curățarea elimină urmele tehnice de mai sus;",
              "nu garantează niciun scor la detectoare AI și nu înlocuiește",
              "obligația de a declara folosirea instrumentelor AI, unde e cerută."]
    return "\n".join(lines)
