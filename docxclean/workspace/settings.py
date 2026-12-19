"""Setările programului: un singur fișier settings.json cu versiune de format.

De ce versiune: la o actualizare, cheile se pot redenumi sau muta. `migrate`
aduce orice fișier vechi la forma curentă, iar valorile necunoscute sau
stricate se înlocuiesc cu cele implicite, deci programul pornește mereu.

Forma 1 (până la 1.2.0) era un dicționar plat fără „version”: margin_preset,
deep_ai, export_pdf, header_text, appearance, check_updates, title.
Forma 3 (1.3.0) adaugă stilul ferestrei, paginile, regulile proprii,
grupele, integrarea cu Windows și fereastra mini.
"""

import copy
import json
import uuid

from ..check.finder import KINDS
from ..clean.pipeline import DEFAULT_SUFFIX, OutputOptions
from ..core.config import TITLE_FIELDS, load_config, log, save_config
from ..core.profiles import DEFAULT_PROFILE_ID, all_profiles, get_profile, profile_from_dict

SCHEMA_VERSION = 3

APPEARANCES = ("light", "dark", "system")
ACCENTS = ("stil", "verde", "albastru", "turcoaz", "grafit")
WINDOW_STYLES = ("win11", "win10", "win7", "xp")
PAGES = ("home", "clean", "check", "compare", "groups", "title", "rules", "activity")
MAX_RECENT = 10
UI_SCALES = (1.0, 1.25, 1.5)
MODES = ("clean", "check")

DEFAULTS = {
    "version": SCHEMA_VERSION,
    "appearance": "light",
    "window_style": "win11",
    "accent": "stil",
    "ui_scale": 1.0,
    "mode": "clean",
    "page": "home",
    "setup_done": False,
    "recent": [],
    "rules": {"phrases": [], "words": []},
    "groups_dir": "",
    "mini": {"topmost": True, "watch": False, "watch_folder": ""},
    "notify": True,
    "profile": DEFAULT_PROFILE_ID,
    "custom_profiles": [],
    "clean": {"ai": True, "deep_ai": True, "rm": True, "toc": True, "pdf": False,
              "header_text": ""},
    "output": {"folder": "", "suffix": DEFAULT_SUFFIX, "open_after": False},
    "title": {},
    "finder": {"kinds": list(KINDS), "spelling": True, "web": False, "min_words": 300},
    "check_updates": True,
}

_TITLE_KEYS = {key for key, *_ in TITLE_FIELDS}


def _bool(value, default):
    return value if isinstance(value, bool) else default


MAX_MIN_WORDS = 5000   # pragul „text prea scurt”; 0 îl oprește


def clean_min_words(value, default=300) -> int:
    if isinstance(value, bool) or not isinstance(value, (int, float, str)):
        return default
    try:
        number = int(value)
    except ValueError:
        return default
    return min(max(number, 0), MAX_MIN_WORDS)


MAX_WORDS = 2000      # „Cuvintele mele”: destul pentru numele unei catedre întregi
MAX_WORD_LEN = 60


def clean_words(items) -> list:
    """„Cuvintele mele”: cuvinte pe care ortografia nu le marchează (nume, firme, termeni).
    items: listă sau text cu cuvinte despărțite de spații, virgule sau rânduri noi."""
    if isinstance(items, str):
        items = items.replace(",", " ").replace(";", " ").split()
    out, seen = [], set()
    for item in items if isinstance(items, list) else []:
        word = str(item).strip(" .:!?()\"'„”«»")
        if word and len(word) <= MAX_WORD_LEN and word.lower() not in seen:
            seen.add(word.lower())
            out.append(word)
    return out[:MAX_WORDS]


def clean_phrases(items) -> list:
    """Expresiile proprii din Reguli: text nevid, tip cunoscut, fără dubluri."""
    out, seen = [], set()
    for item in items:
        if not isinstance(item, dict):
            continue
        text = " ".join(str(item.get("text") or "").split())
        kind = item.get("kind") if item.get("kind") in KINDS else "ai_style"
        if text and text.lower() not in seen:
            seen.add(text.lower())
            out.append({"text": text, "kind": kind})
    return out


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

    # cine are deja setări a folosit programul: fără expertul de la prima pornire
    s["setup_done"] = _bool(data.get("setup_done"), bool(data))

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
        if data.get("window_style") in WINDOW_STYLES:
            s["window_style"] = data["window_style"]
        if data.get("page") in PAGES:
            s["page"] = data["page"]
        if isinstance(data.get("recent"), list):
            s["recent"] = [str(p) for p in data["recent"] if isinstance(p, str)][:MAX_RECENT]
        rules = data.get("rules") if isinstance(data.get("rules"), dict) else {}
        if isinstance(rules.get("phrases"), list):
            s["rules"]["phrases"] = clean_phrases(rules["phrases"])
        if isinstance(rules.get("words"), list):
            s["rules"]["words"] = clean_words(rules["words"])
        s["groups_dir"] = str(data.get("groups_dir") or "")
        mini = data.get("mini") if isinstance(data.get("mini"), dict) else {}
        s["mini"]["topmost"] = _bool(mini.get("topmost"), True)
        s["mini"]["watch"] = _bool(mini.get("watch"), False)
        s["mini"]["watch_folder"] = str(mini.get("watch_folder") or "")
        s["notify"] = _bool(data.get("notify"), True)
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
        s["finder"]["spelling"] = _bool(finder.get("spelling"), True)
        s["finder"]["web"] = _bool(finder.get("web"), False)   # trimite bucăți de text pe internet
        s["finder"]["min_words"] = clean_min_words(finder.get("min_words"))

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

    def add_recent(self, paths):
        """Documentele deschise recent, cele noi primele (pagina Acasă)."""
        recent = [p for p in paths if isinstance(p, str)]
        recent += [p for p in self.data["recent"] if p not in recent]
        self.data["recent"] = recent[:MAX_RECENT]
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
