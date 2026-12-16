"""Punctul de intrare pentru versiunea web (Pyodide, în browserul telefonului).

Funcțiile primesc și întorc JSON ca text: așa trec ușor granița JS/Python.
Erorile previzibile se întorc ca {"error": "..."} cu text pentru om, nu ca
excepții, ca pagina să le poată arăta direct.
"""

import json
import os

from .ai_traces import format_ai_scan_report, scan_ai_traces
from .config import DEFAULT_PRESET_ID, TITLE_FIELDS, _PRESET_BY_ID, log
from .mistake_finder import annotate_docx, find_mistakes, render_html
from .pipeline import PROGRESS_STEPS, open_docx, process_document_with_stats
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


def clean(path: str, options_json: str, progress=None) -> str:
    opts = json.loads(options_json or "{}")
    preset = opts.get("preset") if opts.get("preset") in _PRESET_BY_ID else DEFAULT_PRESET_ID

    def on_step(key):
        if progress is not None:
            progress(_STEP_INDEX[key] + 1, PROGRESS_STEPS[_STEP_INDEX[key]][1])

    try:
        out, stats = process_document_with_stats(
            path, bool(opts.get("ai", True)), bool(opts.get("rm", True)),
            add_toc=bool(opts.get("toc", True)), preset=preset,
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


def check(path: str) -> str:
    """Mistake-Finder: raportul HTML (îl arată pagina) și copia .docx cu comentarii."""
    try:
        doc = open_docx(path)
        report = find_mistakes(doc)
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
    }, ensure_ascii=False)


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
