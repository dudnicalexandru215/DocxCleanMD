"""Textul din scanări și poze, prin Tesseract OCR (doar pe PC, dacă e instalat).

Tesseract e un program separat (Apache 2.0, github.com/tesseract-ocr/tesseract);
pe Windows se instalează din pachetul UB Mannheim, cu limbile română și rusă.
Programul nu-l cere: fără el, scanările primesc un mesaj cu ce trebuie instalat.
Pozele se citesc pe rând, fără fereastră (CREATE_NO_WINDOW).
"""

import os
import shutil
import subprocess
import tempfile

from .config import log

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}
OCR_TIMEOUT_S = 120          # pe pagină
MAX_PAGES = 60               # o scanare mai lungă se oprește aici, ca să nu blocheze coada
WANTED_LANGS = ("ron", "rus", "eng")
INSTALL_HINT = ("Pentru scanări și poze e nevoie de Tesseract OCR, cu limbile română și rusă "
                "(github.com/UB-Mannheim/tesseract/wiki).")


def tesseract_exe():
    found = shutil.which("tesseract")
    if found:
        return found
    for root in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                 os.environ.get("LOCALAPPDATA")):
        if root:
            exe = os.path.join(root, "Tesseract-OCR", "tesseract.exe")
            if os.path.isfile(exe):
                return exe
    return None


def available() -> bool:
    return tesseract_exe() is not None


def _run(args, timeout=OCR_TIMEOUT_S) -> str:
    result = subprocess.run(args, capture_output=True, timeout=timeout,
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return result.stdout.decode("utf-8", errors="replace")


def languages(exe: str) -> str:
    """„ron+rus+eng”, doar cu limbile instalate; „eng” dacă nu e niciuna din ele."""
    try:
        listed = set(_run([exe, "--list-langs"], timeout=30).split())
    except (OSError, subprocess.TimeoutExpired):
        listed = set()
    found = [lang for lang in WANTED_LANGS if lang in listed]
    return "+".join(found) or "eng"


def image_text(paths) -> str:
    """Textul pozelor, în ordine; ValueError dacă Tesseract lipsește sau nu găsește nimic."""
    exe = tesseract_exe()
    if not exe:
        raise ValueError(INSTALL_HINT)
    langs = languages(exe)
    pages = []
    for path in list(paths)[:MAX_PAGES]:
        try:
            pages.append(_run([exe, path, "stdout", "-l", langs]))
        except subprocess.TimeoutExpired:
            log.warning("OCR a durat prea mult pentru %s", path)
        except OSError as e:
            raise ValueError(f"Tesseract nu a pornit: {e}") from e
    text = "\n\n".join(p.strip() for p in pages if p.strip())
    if not text:
        raise ValueError("Pe imagine nu s-a găsit text.")
    return text


def pdf_scan_text(path: str) -> str:
    """Un PDF scanat: pozele din pagini, scoase cu pypdf, apoi OCR."""
    from pypdf import PdfReader
    if not available():
        raise ValueError("PDF-ul nu are text (e scanat ca imagine). " + INSTALL_HINT)
    with tempfile.TemporaryDirectory(prefix="docxclean_ocr_") as tmp:
        images = []
        for n, page in enumerate(PdfReader(path).pages[:MAX_PAGES]):
            try:
                found = list(page.images)
            except (ValueError, KeyError, OSError):   # filtru de imagine pe care pypdf nu-l știe
                log.warning("Imaginile paginii %d nu s-au citit", n + 1, exc_info=True)
                continue
            for k, image in enumerate(found):
                ext = os.path.splitext(image.name)[1] or ".png"
                target = os.path.join(tmp, f"p{n:03}_{k:02}{ext}")
                with open(target, "wb") as f:
                    f.write(image.data)
                images.append(target)
        if not images:
            raise ValueError("PDF-ul nu are nici text, nici imagini de citit.")
        return image_text(images)
