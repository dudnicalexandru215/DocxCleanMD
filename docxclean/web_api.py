"""Punctul de intrare pentru versiunea web (Pyodide, în browserul telefonului).

Funcțiile primesc și întorc JSON ca text: așa trec ușor granița JS/Python.
Erorile previzibile se întorc ca {"error": "..."} cu text pentru om, nu ca
excepții, ca pagina să le poată arăta direct.
"""

import json
import os

from .check.ai_traces import format_ai_scan_report, scan_ai_traces
from .check.finder import KINDS, find_mistakes
from .check.report import (
    _append_notes,
    add_file_info,
    add_web_check,
    annotate_docx,
    render_html,
    verdict_line,
)
from .check.web_check import result_from, samples
from .clean.pipeline import PROGRESS_STEPS, process_document_with_stats
from .clean.summary import summarize_changes
from .clean.title_page import apply_title_page
from .compare.archive import compare_with_archive
from .compare.review import apply_review, diff_documents
from .compare.similarity import compare_group as _compare_group
from .compare.similarity import compare_versions as _compare_versions
from .compare.similarity import render_group_html
from .core.config import TITLE_FIELDS, __version__, log
from .core.profiles import (
    BUILTIN_PROFILES,
    DEFAULT_PROFILE_ID,
    LIMITS,
    builtin_profile,
    profile_from_dict,
)
from .core.readers import count_words, open_document
from .workspace.groups import style_metrics, style_outliers
from .workspace.settings import clean_min_words, clean_phrases, clean_words

_STEP_INDEX = {key: i for i, (key, _label) in enumerate(PROGRESS_STEPS)}


def _error(exc: Exception, path: str) -> str:
    if isinstance(exc, ValueError):
        # mesajele din pipeline sunt scrise pentru om; detaliul tehnic de după
        # „: ” conține calea din sistemul de fișiere virtual, care nu spune nimic
        message = str(exc)
        if path in message:
            message = message.split(": ", 1)[0] + "."
    else:
        log.exception("eroare neprevăzută")
        message = "Documentul nu a putut fi procesat. Verifică dacă se deschide în Word."
    return json.dumps({"error": message}, ensure_ascii=False)


def _profile(opts: dict):
    """„profile” e id-ul unui profil inclus sau profilul propriu, ca dicționar
    (ecranul Setări al telefonului). „preset” e numele vechi, din pagina veche."""
    chosen = opts.get("profile", opts.get("preset"))
    if isinstance(chosen, dict):
        try:
            return profile_from_dict(chosen)
        except ValueError:
            log.warning("profil propriu stricat, folosesc cel implicit")
            return builtin_profile(DEFAULT_PROFILE_ID)
    ids = {p.id for p in BUILTIN_PROFILES}
    return builtin_profile(chosen if chosen in ids else DEFAULT_PROFILE_ID)


def profiles() -> str:
    """Profilurile incluse și limitele câmpurilor, pentru ecranul Setări."""
    return json.dumps({"builtin": [p.to_dict() | {"label": p.label()} for p in BUILTIN_PROFILES],
                       "limits": LIMITS, "default": DEFAULT_PROFILE_ID, "version": __version__},
                      ensure_ascii=False)


def clean(path: str, options_json: str, progress=None) -> str:
    opts = json.loads(options_json or "{}")

    def on_step(key):
        if progress is not None:
            progress(_STEP_INDEX[key] + 1, PROGRESS_STEPS[_STEP_INDEX[key]][1])

    try:
        out, stats = process_document_with_stats(
            path, bool(opts.get("ai", True)), bool(opts.get("rm", True)),
            add_toc=bool(opts.get("toc", True)), profile=_profile(opts),
            header_text=(opts.get("header") or "").strip() or None,
            deep_ai=bool(opts.get("deep", True)), progress=on_step)
    except Exception as exc:
        return _error(exc, path)
    return json.dumps({
        "out_path": out,
        "out_name": os.path.basename(out),
        "changes": summarize_changes(stats),
        "issues": [i["message"] for i in stats.get("compliance") or []],
        "steps": len(PROGRESS_STEPS),
    }, ensure_ascii=False)


def scan(path: str) -> str:
    try:
        report = scan_ai_traces(path)
        text = format_ai_scan_report(report)
    except Exception as exc:
        return _error(exc, path)
    fp = report.get("generator_fingerprint") or {}
    return json.dumps({
        "verdict_code": fp.get("verdict_code", "none"),
        "verdict_ro": fp.get("verdict_ro", ""),
        "points": fp.get("effective_points", 0),
        "technical": report.get("technical_findings", 0),
        "chat_residue": (report.get("chat_residue") or {}).get("total", 0),
        "report": text,
    }, ensure_ascii=False)


def _archive_option(found):
    """Rezultatul arhivei calculat de pagină (compare_archive + numele din IndexedDB),
    adus la forma din archive.archive_summary."""
    if not isinstance(found, dict):
        return None
    matches = [{"name": str(m.get("name", "")), "share": int(m.get("share", 0)),
                "fuzzy": int(m.get("fuzzy", m.get("share", 0)))}
               for m in found.get("matches") or [] if isinstance(m, dict)]
    return {"total": int(found.get("total", 0)),
            "fuzzy_total": int(found.get("fuzzy_total", found.get("total", 0))),
            "checked": int(found.get("checked", 0)), "matches": matches}


def word_count(path: str) -> str:
    """Câte cuvinte are lucrarea: pagina întreabă înainte de a verifica un text prea scurt."""
    try:
        return json.dumps({"words": count_words(path)})
    except Exception as exc:
        return _error(exc, path)


def web_samples(path: str, options_json: str = "{}") -> str:
    """Bucățile de căutat pe internet, pentru pagina de pe telefon:
    {"lang", "samples": [{"para", "start", "end", "phrase"}]}."""
    opts = json.loads(options_json or "{}")
    try:
        doc = open_document(path, text_only=True)
        report = find_mistakes(doc, ["copy"], fingerprint=False, spelling=False,
                               lang=opts.get("lang"))
    except Exception as exc:
        return _error(exc, path)
    return json.dumps({"lang": report["lang"],
                       "samples": samples(report["paragraphs"])}, ensure_ascii=False)


def check(path: str, options_json: str = "{}") -> str:
    """Mistake-Finder: raportul HTML (îl arată pagina) și copia .docx cu comentarii."""
    opts = json.loads(options_json or "{}")
    kinds = [k for k in opts.get("kinds") or KINDS if k in KINDS]
    phrases = clean_phrases(opts.get("phrases") or [])
    try:
        doc = open_document(path, text_only=True)
        is_docx = os.path.splitext(path)[1].lower() == ".docx"
        report = find_mistakes(doc, kinds, fingerprint=is_docx, phrases=phrases,
                               spelling=opts.get("spelling", True) is not False,
                               lang=opts.get("lang"), words=clean_words(opts.get("words") or []),
                               min_words=clean_min_words(opts.get("min_words"), 0))
        add_file_info(report, doc, is_docx, str(opts.get("student") or "")[:120])
        report["archive"] = _archive_option(opts.get("archive"))
        if isinstance(opts.get("web"), dict):
            # căutarea în Wikipedia o face pagina (fetch), aici vine doar rezultatul
            web = opts["web"]
            add_web_check(report, result_from(web.get("samples") or [], report["lang"],
                                              web.get("error", "")))
        text = "\n".join(p.text for p in doc.paragraphs)
        page = render_html(report, os.path.basename(path))
        annotate_docx(doc, report)
        _append_notes(doc, report)
        out = os.path.splitext(path)[0] + "_Verificare.docx"
        doc.save(out)
    except Exception as exc:
        return _error(exc, path)
    return json.dumps({
        "out_path": out,
        "out_name": os.path.basename(out),
        "html": page,
        "total": report["total"],
        "counts": report["counts"],
        "verdict_code": report["verdict_code"],
        "verdict": verdict_line(report),
        "lang": report["lang"],
        "style": style_metrics(text),
        "file_warnings": report["file_warnings"],
        "short": report["short"],
    }, ensure_ascii=False)


def compare_group(paths_json: str) -> str:
    """Lucrările între ele: pagina raportului și perechile, cele mai asemănătoare primele."""
    paths = json.loads(paths_json)
    try:
        result = _compare_group(paths)
        page = render_group_html(result)
    except Exception as exc:
        return _error(exc, "")
    pairs = [{"a": os.path.basename(p["a"]["path"]), "b": os.path.basename(p["b"]["path"]),
              "share": p["share"]} for p in result["pairs"]]
    errors = [{"name": os.path.basename(path), "error": msg} for path, msg in result["errors"]]
    return json.dumps({"html": page, "pairs": pairs, "errors": errors}, ensure_ascii=False)


def compare_versions(paths_json: str) -> str:
    """[versiunea veche, cea nouă] -> .docx cu diferențele ca revizii Word."""
    old, new = json.loads(paths_json)
    try:
        r = _compare_versions(old, new)
    except Exception as exc:
        return _error(exc, new)
    return json.dumps({"out_path": r["path"], "out_name": os.path.basename(r["path"]),
                       "paragraphs": r["paragraphs"], "inserted": r["inserted"],
                       "deleted": r["deleted"]}, ensure_ascii=False)


def title_fields() -> str:
    """Câmpurile foii de titlu, ca pagina să construiască formularul."""
    return json.dumps([{"key": k, "label": label, "default": default, "required": req}
                       for k, label, default, req in TITLE_FIELDS], ensure_ascii=False)


def title(path: str, fields_json: str) -> str:
    fields = json.loads(fields_json or "{}")
    known = {k for k, *_ in TITLE_FIELDS}
    fields = {k: str(v).strip() for k, v in fields.items() if k in known}
    missing = [label for k, label, _d, req in TITLE_FIELDS if req and not fields.get(k)]
    if missing:
        return json.dumps({"error": "Completează: " + ", ".join(missing) + "."},
                          ensure_ascii=False)
    try:
        out, action = apply_title_page(path, fields, replace_if_exists=True)
    except Exception as exc:
        return _error(exc, path)
    return json.dumps({"out_path": out, "out_name": os.path.basename(out),
                       "replaced": action == "replaced"}, ensure_ascii=False)


def review(paths_json: str) -> str:
    """[originalul, documentul curățat] -> schimbările, pentru „Înainte și după”."""
    original, cleaned = json.loads(paths_json)
    try:
        changes = diff_documents(original, cleaned)
    except Exception as exc:
        return _error(exc, cleaned)
    return json.dumps({"changes": changes}, ensure_ascii=False)


def review_apply(paths_json: str, options_json: str) -> str:
    """Pune la loc schimbările respinse ({"rejected": [id, ...]}) și întoarce documentul.
    Schimbările se calculează din nou: același original și același rezultat dau
    aceleași id-uri, iar pagina nu trebuie să trimită textele înapoi."""
    original, cleaned = json.loads(paths_json)
    rejected = [int(i) for i in json.loads(options_json or "{}").get("rejected") or []]
    try:
        undone = apply_review(cleaned, diff_documents(original, cleaned), rejected)
    except Exception as exc:
        return _error(exc, cleaned)
    return json.dumps({"out_path": cleaned, "out_name": os.path.basename(cleaned),
                       "undone": undone}, ensure_ascii=False)


def style_check(options_json: str) -> str:
    """{"metrics": {nume: măsuri}} -> numele lucrărilor scrise altfel decât restul
    lucrărilor aceluiași student. Măsurile vin de la check(), ținute pe telefon."""
    metrics = json.loads(options_json or "{}").get("metrics") or {}
    usable = {str(k): v for k, v in metrics.items() if isinstance(v, dict)}
    return json.dumps({"outliers": sorted(style_outliers(usable))}, ensure_ascii=False)


def compare_archive(paths_json: str) -> str:
    """[lucrarea, apoi arhiva de pe telefon] -> asemănările; „index” e poziția în arhivă
    (fără lucrare), ca pagina să știe al cui e fișierul chiar dacă numele se repetă."""
    path, *others = json.loads(paths_json)
    try:
        result = compare_with_archive(path, others)
    except Exception as exc:
        return _error(exc, path)
    where = {p: i for i, p in enumerate(others)}
    return json.dumps({"total": result["total"], "fuzzy_total": result["fuzzy_total"],
                       "checked": result["checked"],
                       "matches": [{"index": where[m["path"]], "share": m["share"],
                                    "fuzzy": m["fuzzy"]} for m in result["matches"]]},
                      ensure_ascii=False)
