"""Lista „Ce s-a schimbat” din statistica procesării.
Separat de gui.py ca să o folosească și versiunea web (fără customtkinter)."""

import os

from ..core.config import _PRESET_BY_ID


def _count(n, one, many):
    """„1 titlu”, „2 titluri”, „20 de titluri”: în română de la 20 se pune „de”."""
    if n == 1:
        return f"1 {one}"
    return f"{n} de {many}" if n % 100 >= 20 or (n >= 100 and n % 100 == 0) else f"{n} {many}"

def summarize_changes(stats: dict) -> list:
    """Lista „Ce s-a schimbat” din statistica procesării (doar valori nenule)."""
    lines = []
    deep = stats.get("deep") or {}
    if stats.get("invisible_removed"):
        lines.append(_count(stats['invisible_removed'], "caracter invizibil eliminat", "caractere invizibile eliminate"))
    hidden = ((deep.get("hidden_runs") or {}).get("runs", 0)
              + (deep.get("extra") or {}).get("extra_hidden_runs", 0))
    if hidden:
        lines.append(_count(hidden, "fragment de text ascuns eliminat", "fragmente de text ascuns eliminate"))
    tracked = sum((deep.get("tracked_accepted") or {}).values())
    if tracked:
        lines.append(_count(tracked, "revizie acceptată", "revizii acceptate"))
    links = (deep.get("hyperlinks") or {}).get("links_modified", 0)
    if links:
        lines.append(_count(links, "link curățat de parametri AI", "linkuri curățate de parametri AI"))
    rm = stats.get("rm") or {}
    if stats.get("pdf_error"):
        lines.append(f"PDF nu s-a creat: {stats['pdf_error']}")
    if stats.get("pdf"):
        lines.append(f"PDF salvat: {os.path.basename(stats['pdf'])} (cuprins și pagini actualizate)")
    if rm.get("diacritics"):
        lines.append(_count(rm['diacritics'], "literă ş/ţ cu sedilă înlocuită cu ș/ț", "litere ş/ţ cu sedilă înlocuite cu ș/ț"))
    if rm.get("headings"):
        lines.append(_count(rm['headings'], "titlu curățat și numerotat", "titluri curățate și numerotate"))
    captions = rm.get("captions_renumbered", 0) + rm.get("captions_moved", 0)
    if captions:
        lines.append(_count(captions, "legendă de figură/tabel corectată", "legende de figuri/tabele corectate"))
    if rm.get("object_references"):
        lines.append(_count(rm['object_references'], "referință la figură/tabel adăugată în text", "referințe la figuri/tabele adăugate în text"))
    if rm.get("toc"):
        lines.append("cuprins automat inserat")
    if rm.get("bibliography"):
        lines.append(_count(rm['bibliography'], "sursă din bibliografie numerotată", "surse din bibliografie numerotate"))
    if rm.get("profile"):
        lines.append(f"formatare: {rm['profile']}")
    elif rm.get("preset") in _PRESET_BY_ID:
        lines.append(f"margini: {_PRESET_BY_ID[rm['preset']][1]}")
    return lines
