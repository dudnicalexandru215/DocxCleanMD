"""Istoricul rulărilor (pagina „Activitate”): ultimele 50, în docxclean_history.json
lângă fișierul de setări. Ora se ține în UTC și se arată în ora locală."""

import json
import os
from datetime import datetime, timezone

from ..core.config import _config_path, log

MAX_ENTRIES = 50
KINDS = {"clean": "Curățare", "check": "Verificare", "compare": "Comparare",
         "versions": "Versiuni", "title": "Foaie de titlu"}


def _path() -> str:
    return os.path.join(os.path.dirname(_config_path()), "docxclean_history.json")


def load(path=None) -> list:
    try:
        with open(path or _path(), encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return []
    return [e for e in data if isinstance(e, dict) and "kind" in e] if isinstance(data, list) else []


def add(kind: str, files, outputs, summary: str, path=None) -> dict:
    entry = {"time": datetime.now(timezone.utc).isoformat(timespec="seconds"), "kind": kind,
             "files": [str(f) for f in files], "outputs": [str(o) for o in outputs if o],
             "summary": summary}
    entries = [entry] + load(path)
    try:
        with open(path or _path(), "w", encoding="utf-8") as f:
            json.dump(entries[:MAX_ENTRIES], f, ensure_ascii=False, indent=1)
    except OSError:
        log.warning("Nu pot salva istoricul", exc_info=True)
    return entry


def clear(path=None):
    try:
        os.remove(path or _path())
    except FileNotFoundError:
        pass


def local_time(entry: dict) -> datetime:
    try:
        return datetime.fromisoformat(entry["time"]).astimezone()
    except (KeyError, ValueError):
        return datetime.now()


def day_label(when: datetime, now: datetime = None) -> str:
    now = now or datetime.now().astimezone()
    days = (now.date() - when.date()).days
    return "Azi" if days == 0 else "Ieri" if days == 1 else when.strftime("%d.%m.%Y")
