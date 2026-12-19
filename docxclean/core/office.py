"""Microsoft Office pe Windows: e instalat Word sau PowerPoint și cu ce PowerShell
se pornesc conversiile. Pe telefon și pe alte sisteme întoarce mereu False."""

import os
import sys


def _powershell_exe() -> str:
    """Cale absolută: un powershell.exe pus în folderul curent sau în PATH nu e luat."""
    root = os.environ.get("SystemRoot", r"C:\Windows")
    return os.path.join(root, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")


def word_available() -> bool:
    """Word e înregistrat ca server COM (doar pe Windows)."""
    if sys.platform != "win32":
        return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            return True
    except OSError:
        return False


def _powerpoint_available() -> bool:
    """PowerPoint înregistrat ca server COM (cheia PowerPoint.Application)."""
    if sys.platform != "win32":
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"))
        return True
    except OSError:
        return False
