"""Lista „Ce s-a schimbat” din statistica procesării.
Separat de gui.py ca să o folosească și versiunea web (fără customtkinter)."""

import os

from .config import _PRESET_BY_ID


def summarize_changes(stats: dict) -> list:
    """Lista „Ce s-a schimbat” din statistica procesării (doar valori nenule)."""
    lines = []
    deep = stats.get("deep") or {}
    if stats.get("invisible_removed"):
        lines.append(f"{stats['invisible_removed']} caractere invizibile eliminate")
    hidden = ((deep.get("hidden_runs") or {}).get("runs", 0)
              + (deep.get("extra") or {}).get("extra_hidden_runs", 0))
    if hidden:
        lines.append(f"{hidden} fragmente de text ascuns eliminate")
    tracked = sum((deep.get("tracked_accepted") or {}).values())
    if tracked:
        lines.append(f"{tracked} revizii acceptate")
    links = (deep.get("hyperlinks") or {}).get("links_modified", 0)
    if links:
        lines.append(f"{links} linkuri curățate de parametri AI")
    rm = stats.get("rm") or {}
    if stats.get("pdf_error"):
        lines.append(f"PDF nu s-a creat: {stats['pdf_error']}")
    if stats.get("pdf"):
        lines.append(f"PDF salvat: {os.path.basename(stats['pdf'])} (cuprins și pagini actualizate)")
    if rm.get("diacritics"):
        lines.append(f"{rm['diacritics']} litere ş/ţ cu sedilă înlocuite cu ș/ț")
    if rm.get("headings"):
        lines.append(f"{rm['headings']} titluri curățate și numerotate")
    captions = rm.get("captions_renumbered", 0) + rm.get("captions_moved", 0)
    if captions:
        lines.append(f"{captions} legende de figuri/tabele corectate")
    if rm.get("object_references"):
        lines.append(f"{rm['object_references']} referințe la figuri/tabele adăugate în text")
    if rm.get("toc"):
        lines.append("cuprins automat inserat")
    if rm.get("bibliography"):
        lines.append(f"{rm['bibliography']} surse din bibliografie numerotate")
    if rm.get("preset") in _PRESET_BY_ID:
        lines.append(f"margini: {_PRESET_BY_ID[rm['preset']][1]}")
    return lines
