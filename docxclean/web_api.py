"""Punctul de intrare pentru versiunea web (Pyodide, în browserul telefonului).

Funcțiile primesc și întorc JSON ca text: așa trec ușor granița JS/Python.
Erorile previzibile se întorc ca {"error": "..."} cu text pentru om, nu ca
excepții, ca pagina să le poată arăta direct.
"""

import json
import os

from .ai_traces import format_ai_scan_report, scan_ai_traces
from .compare import compare_versions as _compare_versions
from .compare import render_group_html
from .compare import compare_group as _compare_group
from .config import TITLE_FIELDS, log
from .mistake_finder import KINDS, annotate_docx, find_mistakes, render_html, verdict_line
from .pipeline import PROGRESS_STEPS, process_document_with_stats
from .profiles import BUILTIN_PROFILES, DEFAULT_PROFILE_ID, LIMITS, builtin_profile, \
    profile_from_dict
from .readers import open_document
from .summary import summarize_changes
from .title_page import apply_title_page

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
                       "limits": LIMITS, "default": DEFAULT_PROFILE_ID}, ensure_ascii=False)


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


def check(path: str, options_json: str = "{}") -> str:
    """Mistake-Finder: raportul HTML (îl arată pagina) și copia .docx cu comentarii."""
    opts = json.loads(options_json or "{}")
    kinds = [k for k in opts.get("kinds") or KINDS if k in KINDS]
    try:
        doc = open_document(path, text_only=True)
        is_docx = os.path.splitext(path)[1].lower() == ".docx"
        report = find_mistakes(doc, kinds, fingerprint=is_docx)
        page = render_html(report, os.path.basename(path))
        annotate_docx(doc, report)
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
