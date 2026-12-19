"""Integrarea cu Windows pentru utilizatorul curent (HKCU, fără drepturi de administrator).

- meniul de clic dreapta în Explorer: submeniul „DocxClean MD” cu Curăță,
  Verifică, Foaie de titlu și Deschide, pe .docx, .doc și .odt;
- „Deschide cu”: programul apare în listă pentru documentele suportate,
  fără să devină programul implicit (Word rămâne);
- pornirea cu Windows în tavă (fereastra mini și urmărirea folderului).

Instalatorul face aceleași lucruri; aici sunt pentru Setări și pentru
varianta portabilă. Toate cheile se scriu și se șterg doar sub numele nostru.
"""

import os
import sys

from .core.config import PROJECT_DIR, log

APP_KEY = "DocxCleanMD"
PROG_ID = "DocxCleanMD.Document"
MENU_EXTS = (".docx", ".doc", ".odt")
OPEN_WITH_EXTS = (".docx", ".doc", ".odt", ".rtf", ".txt", ".md")
# cifra din față ține ordinea: Explorer sortează submeniul după numele cheii
VERBS = (("1clean", "Curăță", "--clean"), ("2check", "Verifică greșelile", "--check"),
         ("3title", "Adaugă foaia de titlu", "--title"), ("4open", "Deschide în DocxClean MD", ""))
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"

try:
    import winreg
except ImportError:      # alt sistem: integrarea nu există
    winreg = None


def is_frozen() -> bool:
    """Programul rulează din exe-ul PyInstaller (instalat), nu din codul sursă."""
    return bool(getattr(sys, "frozen", False))


def command_line(*args) -> str:
    """Comanda care pornește programul: exe-ul sau, din surse, pythonw + main.py."""
    if is_frozen():
        parts = [sys.executable]
    else:
        exe = sys.executable
        pythonw = os.path.join(os.path.dirname(exe), "pythonw.exe")
        parts = [pythonw if os.path.isfile(pythonw) else exe, os.path.join(PROJECT_DIR, "main.py")]
    return " ".join(f'"{p}"' for p in [*parts, *args] if p)


def _icon() -> str:
    return f'"{sys.executable}",0' if getattr(sys, "frozen", False) else ""


def _set(root, path, values):
    with winreg.CreateKeyEx(root, path, 0, winreg.KEY_WRITE) as key:
        for name, value in values.items():
            winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)


def _delete_tree(root, path):
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | winreg.KEY_WRITE) as key:
            while True:
                try:
                    child = winreg.EnumKey(key, 0)
                except OSError:
                    break
                _delete_tree(root, path + "\\" + child)
        winreg.DeleteKey(root, path)
    except FileNotFoundError:
        pass


def _exists(root, path) -> bool:
    try:
        winreg.OpenKey(root, path).Close()
        return True
    except OSError:
        return False


# --- meniul de clic dreapta --------------------------------------------------

def _menu_key(ext):
    return rf"Software\Classes\SystemFileAssociations\{ext}\shell\{APP_KEY}"


def context_menu_enabled(root=None) -> bool:
    return bool(winreg) and _exists(root or winreg.HKEY_CURRENT_USER, _menu_key(".docx"))


def set_context_menu(enabled: bool, root=None):
    root = root or winreg.HKEY_CURRENT_USER
    for ext in MENU_EXTS:
        base = _menu_key(ext)
        _delete_tree(root, base)
        if not enabled:
            continue
        _set(root, base, {"MUIVerb": "DocxClean MD", "SubCommands": "", "Icon": _icon()})
        for key, text, flag in VERBS:
            _set(root, rf"{base}\shell\{key}", {"MUIVerb": text, "Icon": _icon()})
            _set(root, rf"{base}\shell\{key}\command",
                 {"": command_line(*([flag] if flag else []), "%1")})
    log.info("Meniul din Explorer: %s", "pornit" if enabled else "oprit")


# --- „Deschide cu” ---------------------------------------------------------------

def open_with_enabled(root=None) -> bool:
    return bool(winreg) and _exists(root or winreg.HKEY_CURRENT_USER,
                                    rf"Software\Classes\{PROG_ID}")


def set_open_with(enabled: bool, root=None):
    root = root or winreg.HKEY_CURRENT_USER
    _delete_tree(root, rf"Software\Classes\{PROG_ID}")
    for ext in OPEN_WITH_EXTS:
        path = rf"Software\Classes\{ext}\OpenWithProgids"
        try:
            with winreg.OpenKey(root, path, 0, winreg.KEY_WRITE) as key:
                winreg.DeleteValue(key, PROG_ID)
        except OSError:
            pass
    if not enabled:
        return
    _set(root, rf"Software\Classes\{PROG_ID}", {"": "Document (DocxClean MD)"})
    if _icon():
        _set(root, rf"Software\Classes\{PROG_ID}\DefaultIcon", {"": _icon()})
    _set(root, rf"Software\Classes\{PROG_ID}\shell\open\command", {"": command_line("%1")})
    for ext in OPEN_WITH_EXTS:
        with winreg.CreateKeyEx(root, rf"Software\Classes\{ext}\OpenWithProgids", 0,
                                winreg.KEY_WRITE) as key:
            winreg.SetValueEx(key, PROG_ID, 0, winreg.REG_NONE, b"")


# --- pornire cu Windows ------------------------------------------------------

def autostart_enabled(root=None) -> bool:
    if not winreg:
        return False
    try:
        with winreg.OpenKey(root or winreg.HKEY_CURRENT_USER, RUN_KEY) as key:
            winreg.QueryValueEx(key, APP_KEY)
            return True
    except OSError:
        return False


def set_autostart(enabled: bool, root=None):
    root = root or winreg.HKEY_CURRENT_USER
    with winreg.CreateKeyEx(root, RUN_KEY, 0, winreg.KEY_WRITE) as key:
        if enabled:
            winreg.SetValueEx(key, APP_KEY, 0, winreg.REG_SZ, command_line("--tray"))
        else:
            try:
                winreg.DeleteValue(key, APP_KEY)
            except FileNotFoundError:
                pass


def notify_shell():
    """Explorer citește din nou asocierile (altfel meniul apare abia după repornire)."""
    try:
        import ctypes
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)
    except (AttributeError, OSError):
        pass
