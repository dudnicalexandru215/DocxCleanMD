"""Setările programului: un singur fișier settings.json cu versiune de format.

De ce versiune: la o actualizare, cheile se pot redenumi sau muta. `migrate`
aduce orice fișier vechi la forma curentă, iar valorile necunoscute sau
stricate se înlocuiesc cu cele implicite, deci programul pornește mereu.

Forma 1 (până la 1.2.0) era un dicționar plat fără „version”: margin_preset,
deep_ai, export_pdf, header_text, appearance, check_updates, title.
"""

import copy
import json
import uuid

from .config import TITLE_FIELDS, load_config, log, save_config
from .mistake_finder import KINDS
from .pipeline import DEFAULT_SUFFIX, OutputOptions
from .profiles import DEFAULT_PROFILE_ID, all_profiles, get_profile, profile_from_dict

SCHEMA_VERSION = 2

APPEARANCES = ("light", "dark", "system")
ACCENTS = ("verde", "albastru", "turcoaz", "grafit")
UI_SCALES = (1.0, 1.25, 1.5)
MODES = ("clean", "check")

DEFAULTS = {
    "version": SCHEMA_VERSION,
    "appearance": "light",
    "accent": "verde",
    "ui_scale": 1.0,
    "mode": "clean",
    "profile": DEFAULT_PROFILE_ID,
    "custom_profiles": [],
    "clean": {"ai": True, "deep_ai": True, "rm": True, "toc": True, "pdf": False,
              "header_text": ""},
    "output": {"folder": "", "suffix": DEFAULT_SUFFIX, "open_after": False},
    "title": {},
    "finder": {"kinds": list(KINDS)},
    "check_updates": True,
}

_TITLE_KEYS = {key for key, *_ in TITLE_FIELDS}


def _bool(value, default):
    return value if isinstance(value, bool) else default


def migrate(raw) -> dict:
    """Orice conținut citit din fișier -> setări valide în forma curentă."""
    data = raw if isinstance(raw, dict) else {}
    s = copy.deepcopy(DEFAULTS)
    old = data.get("version") is None   # forma 1: dicționar plat

    if data.get("appearance") in APPEARANCES:
        s["appearance"] = data["appearance"]
    s["check_updates"] = _bool(data.get("check_updates"), True)
    if isinstance(data.get("title"), dict):
        s["title"] = {k: str(v) for k, v in data["title"].items() if k in _TITLE_KEYS}

    if old:
        if isinstance(data.get("margin_preset"), str):
            s["profile"] = data["margin_preset"]
        s["clean"]["deep_ai"] = _bool(data.get("deep_ai"), True)
        s["clean"]["pdf"] = _bool(data.get("export_pdf"), False)
        s["clean"]["header_text"] = str(data.get("header_text") or "")
    else:
        if data.get("accent") in ACCENTS:
            s["accent"] = data["accent"]
        if data.get("ui_scale") in UI_SCALES:
            s["ui_scale"] = data["ui_scale"]
        if data.get("mode") in MODES:
            s["mode"] = data["mode"]
        if isinstance(data.get("profile"), str):
            s["profile"] = data["profile"]
        if isinstance(data.get("custom_profiles"), list):
            s["custom_profiles"] = [p.to_dict() for p in all_profiles(data["custom_profiles"])
                                    if not p.builtin]
        clean = data.get("clean") if isinstance(data.get("clean"), dict) else {}
        for key in ("ai", "deep_ai", "rm", "toc", "pdf"):
            s["clean"][key] = _bool(clean.get(key), s["clean"][key])
        s["clean"]["header_text"] = str(clean.get("header_text") or "")
        output = data.get("output") if isinstance(data.get("output"), dict) else {}
        s["output"]["folder"] = str(output.get("folder") or "")
        s["output"]["suffix"] = OutputOptions(suffix=str(output.get("suffix") or "")).clean_suffix()
        s["output"]["open_after"] = _bool(output.get("open_after"), False)
        finder = data.get("finder") if isinstance(data.get("finder"), dict) else {}
        if isinstance(finder.get("kinds"), list):
            s["finder"]["kinds"] = [k for k in KINDS if k in finder["kinds"]]

    # profil șters sau necunoscut -> cel implicit
    s["profile"] = get_profile(s["profile"], s["custom_profiles"]).id
    return s


class Settings:
    """Setările încărcate, cu salvare imediată după fiecare schimbare."""

    def __init__(self, data=None, persist=True):
        """persist=False: setările stau doar în memorie (teste, previzualizări)."""
        self.persist = persist
        self.data = migrate(load_config() if data is None else data)

    def get(self, *path):
        value = self.data
        for key in path:
            value = value[key]
        return value

    def set(self, *path_and_value, save=True):
        *path, value = path_and_value
        target = self.data
        for key in path[:-1]:
            target = target[key]
        target[path[-1]] = value
        if save:
            self.save()

    def save(self):
        if self.persist:
            save_config(self.data)

    # --- profiluri
    def profiles(self):
        return all_profiles(self.data["custom_profiles"])

    def profile(self):
        return get_profile(self.data["profile"], self.data["custom_profiles"])

    def save_profile(self, values: dict) -> str:
        """Profil nou (fără id) sau modificat (cu id). Returnează id-ul.
        ValueError dacă lipsește numele."""
        values = dict(values)
        values["id"] = values.get("id") or "p_" + uuid.uuid4().hex[:8]
        profile = profile_from_dict(values)    # verifică numele și limitele
        if profile.id in {p.id for p in self.profiles() if p.builtin}:
            raise ValueError("Profilurile incluse nu se pot schimba. Fă o copie.")
        customs = [p for p in self.data["custom_profiles"] if p.get("id") != profile.id]
        customs.append(profile.to_dict())
        self.data["custom_profiles"] = customs
        self.data["profile"] = profile.id
        self.save()
        return profile.id

    def delete_profile(self, profile_id: str):
        self.data["custom_profiles"] = [p for p in self.data["custom_profiles"]
                                        if p.get("id") != profile_id]
        if self.data["profile"] == profile_id:
            self.data["profile"] = DEFAULT_PROFILE_ID
        self.save()

    def output_options(self) -> OutputOptions:
        return OutputOptions(folder=self.data["output"]["folder"],
                             suffix=self.data["output"]["suffix"])

    # --- resetare, export, import
    def reset(self):
        self.data = copy.deepcopy(DEFAULTS)
        self.save()

    def export_to(self, path: str):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    def import_from(self, path: str):
        """Setările unui coleg. ValueError dacă fișierul nu e JSON."""
        try:
            with open(path, encoding="utf-8") as f:
                raw = json.load(f)
        except (OSError, ValueError) as e:
            log.warning("Import setări eșuat: %s", path, exc_info=True)
            raise ValueError("Fișierul nu conține setări DocxClean MD.") from e
        if not isinstance(raw, dict):
            raise ValueError("Fișierul nu conține setări DocxClean MD.")
        self.data = migrate(raw)
        self.save()
