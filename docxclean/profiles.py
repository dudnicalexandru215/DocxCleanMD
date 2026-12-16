"""Profiluri de formatare: ce aplică „standardul academic” documentului.

Un profil adună tot ce înainte era fixat în cod (font, dimensiuni, interlinie,
alineat, margini). Profilurile incluse corespund presetelor de margini vechi,
cu tipografia ghidurilor RM; utilizatorul își poate face profilurile proprii
în „Setări” (se salvează în settings.json ca dicționare).
"""

from dataclasses import asdict, dataclass, fields, replace

from .config import (
    DEFAULT_PRESET_ID,
    FONT_MAIN,
    H1_SIZE,
    H2_SIZE,
    INDENT_CM,
    MARGIN_PRESETS,
    NORMAL_SIZE,
    TABLE_SIZE,
)

# limitele valorilor introduse de om: în afara lor documentul iese nefolositor
LIMITS = {
    "size": (8.0, 20.0),
    "h1_size": (8.0, 28.0),
    "h2_size": (8.0, 24.0),
    "table_size": (6.0, 16.0),
    "line_spacing": (1.0, 3.0),
    "indent_cm": (0.0, 3.0),
    "margin_left": (5.0, 50.0),
    "margin_right": (5.0, 50.0),
    "margin_top": (5.0, 50.0),
    "margin_bottom": (5.0, 50.0),
}


@dataclass(frozen=True)
class FormatProfile:
    id: str
    name: str
    font: str = FONT_MAIN
    size: float = NORMAL_SIZE
    h1_size: float = H1_SIZE
    h2_size: float = H2_SIZE
    table_size: float = TABLE_SIZE
    line_spacing: float = 1.5
    indent_cm: float = INDENT_CM
    margin_left: float = 30.0      # mm
    margin_right: float = 15.0
    margin_top: float = 20.0
    margin_bottom: float = 20.0
    builtin: bool = False

    @property
    def margins(self) -> tuple:
        return (self.margin_left, self.margin_right, self.margin_top, self.margin_bottom)

    def label(self) -> str:
        left, right, top, bottom = (f"{m:g}" for m in self.margins)
        return f"{self.name} ({left}/{right}/{top}/{bottom})"

    def to_dict(self) -> dict:
        data = asdict(self)
        data.pop("builtin")
        return data


BUILTIN_PROFILES = [
    FormatProfile(id=pid, name=label.split(" (")[0], margin_left=left, margin_right=right,
                  margin_top=top, margin_bottom=bottom, builtin=True)
    for pid, label, left, right, top, bottom in MARGIN_PRESETS
]
DEFAULT_PROFILE_ID = DEFAULT_PRESET_ID
_BUILTIN_BY_ID = {p.id: p for p in BUILTIN_PROFILES}


def builtin_profile(profile_id) -> FormatProfile:
    """Profil inclus după id; id necunoscut -> „Universal” (ca presetele vechi)."""
    return _BUILTIN_BY_ID.get(profile_id) or _BUILTIN_BY_ID["universal"]


def profile_from_dict(data: dict) -> FormatProfile:
    """Profil salvat de utilizator -> FormatProfile. Valorile lipsă sau în afara
    limitelor devin cele implicite, ca un settings.json stricat să nu strice
    documentul. Ridică ValueError dacă lipsește id-ul sau numele."""
    if not isinstance(data, dict) or not data.get("id") or not str(data.get("name", "")).strip():
        raise ValueError("Profilul are nevoie de un nume.")
    base = FormatProfile(id=str(data["id"]), name=str(data["name"]).strip())
    values = {}
    for f in fields(FormatProfile):
        if f.name in ("id", "name", "builtin") or f.name not in data:
            continue
        if f.name == "font":
            font = str(data["font"]).strip()
            if font:
                values["font"] = font
            continue
        try:
            number = float(data[f.name])
        except (TypeError, ValueError):
            continue
        low, high = LIMITS[f.name]
        if low <= number <= high:
            values[f.name] = number
    return replace(base, **values)


def all_profiles(custom=None) -> list:
    """Profilurile incluse, apoi cele ale utilizatorului (cele stricate se sar)."""
    result = list(BUILTIN_PROFILES)
    for data in custom or []:
        try:
            profile = profile_from_dict(data)
        except ValueError:
            continue
        if profile.id not in _BUILTIN_BY_ID:
            result.append(profile)
    return result


def get_profile(profile_id, custom=None) -> FormatProfile:
    """Profil după id; un id necunoscut (profil șters) -> profilul implicit."""
    for profile in all_profiles(custom):
        if profile.id == profile_id:
            return profile
    return _BUILTIN_BY_ID[DEFAULT_PROFILE_ID]
