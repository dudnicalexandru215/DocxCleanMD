"""Verificarea versiunii noi pe GitHub Releases (doar citire, fără descărcare).

Se face o singură cerere GET către api.github.com la pornire, pe un fir separat.
Nu se trimite nimic despre utilizator sau documente. Se poate opri din setări
(cheia "check_updates": false)."""

import json
import re
import urllib.error
import urllib.request

from .core.config import GITHUB_REPO, __version__, log

RELEASES_URL = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
TIMEOUT_S = 6


def version_tuple(text: str) -> tuple:
    """„v1.10.2” -> (1, 10, 2); comparația pe numere, nu pe text („1.10” > „1.9”)."""
    return tuple(int(n) for n in re.findall(r"\d+", text)[:3])


def newer_release(current: str = __version__, fetch=None):
    """(versiune, link) dacă pe GitHub e o versiune mai nouă, altfel None.
    fetch(url) -> dict poate fi înlocuit în teste."""
    fetch = fetch or _fetch_json
    try:
        data = fetch(RELEASES_URL)
    except (urllib.error.URLError, OSError, ValueError) as exc:
        # fără internet sau fără release-uri (404): nu e o eroare pentru utilizator
        log.info("Verificarea actualizărilor nu a mers: %s", exc)
        return None
    tag = str(data.get("tag_name") or "")
    url = str(data.get("html_url") or "")
    if not tag or not url.startswith("https://github.com/"):
        return None
    if version_tuple(tag) > version_tuple(current):
        return tag.lstrip("vV"), url
    return None


def _fetch_json(url: str) -> dict:
    req = urllib.request.Request(url, headers={
        "Accept": "application/vnd.github+json",
        "User-Agent": f"DocxCleanMD/{__version__}",
    })
    with urllib.request.urlopen(req, timeout=TIMEOUT_S) as res:
        return json.loads(res.read().decode("utf-8"))
