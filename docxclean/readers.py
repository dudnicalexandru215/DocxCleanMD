"""Citirea documentelor care nu sunt .docx.

Tot programul lucrează pe un document python-docx. Formatele de aici se
transformă întâi în unul:
- .txt și .md direct în Python (Markdown: titluri, liste, cod, **bold**);
- .doc, .odt și .rtf prin Microsoft Word (COM, ca exportul PDF) sau, fără
  Word, prin LibreOffice în linie de comandă. Fișierul original nu se schimbă;
  conversia se face într-un folder temporar.
"""

import io
import os
import re
import shutil
import subprocess
import tempfile

from docx import Document
from docx.shared import Pt

from .config import log

DOCX = ".docx"
TEXT_EXTS = {".txt", ".md", ".markdown"}
OFFICE_EXTS = {".doc", ".odt", ".rtf"}
SUPPORTED_EXTS = {DOCX} | TEXT_EXTS | OFFICE_EXTS

CONVERT_TIMEOUT_S = 180
_CODE_FONT = "Consolas"   # rm_standard recunoaște codul după fontul monospace

# Word: deschide doar pentru citire, fără macrocomenzi și fără legături externe,
# salvează ca .docx (wdFormatDocumentDefault = 16)
_PS_CONVERT = r"""
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $word.Options.UpdateLinksAtOpen = $false
    $word.Options.ConfirmConversions = $false
    $doc = $word.Documents.Open($env:DCX_SRC, $false, $true, $false)
    $doc.SaveAs2($env:DCX_OUT, 16)
    $doc.Close($false)
} finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
"""


def is_supported(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in SUPPORTED_EXTS


def open_document(path: str):
    """Orice format suportat -> document python-docx. ValueError cu mesaj
    pentru om dacă fișierul lipsește, formatul nu e suportat sau conversia
    a eșuat."""
    if not os.path.isfile(path):
        raise ValueError(f"Fișierul nu există: {path}")
    ext = os.path.splitext(path)[1].lower()
    if ext == DOCX:
        try:
            return Document(path)
        except Exception as e:
            raise ValueError(
                f"Nu pot deschide documentul (posibil protejat cu parolă sau corupt): {e}") from e
    if ext in TEXT_EXTS:
        return text_to_document(_read_text(path), markdown=ext != ".txt")
    if ext in OFFICE_EXTS:
        return _office_to_document(path)
    raise ValueError("Formatul nu e suportat. Se pot deschide: "
                     + ", ".join(sorted(SUPPORTED_EXTS)) + ".")


# ------------------------------------------------------------------ text

def _read_text(path: str) -> str:
    """UTF-8 (și cu BOM), altfel codificarea Windows pentru română (cp1250)."""
    with open(path, "rb") as f:
        raw = f.read()
    for encoding in ("utf-8-sig", "cp1250"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


_MD_HEADING = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
_MD_BULLET = re.compile(r"^\s*[-*+]\s+(.*)$")
_MD_NUMBER = re.compile(r"^\s*\d+[.)]\s+(.*)$")
_MD_FENCE = re.compile(r"^\s*(```|~~~)")
_MD_RULE = re.compile(r"^\s*([-*_])(\s*\1){2,}\s*$")
_MD_INLINE = re.compile(r"(\*\*|__)(.+?)\1|(\*|_)(?!\s)(.+?)(?<!\s)\3|`([^`]+)`")


def text_to_document(text: str, markdown: bool = True):
    """Text simplu sau Markdown -> document. În .txt rândurile unui paragraf
    se unesc (textul copiat e adesea rupt la 80 de caractere); un rând gol
    separă paragrafele."""
    doc = Document()
    buffer = []

    def flush():
        if buffer:
            _add_inline(doc.add_paragraph(), " ".join(buffer), markdown)
            buffer.clear()

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    in_code = False
    for line in lines:
        if markdown and _MD_FENCE.match(line):
            flush()
            in_code = not in_code
            continue
        if in_code:
            run = doc.add_paragraph().add_run(line)
            run.font.name = _CODE_FONT
            run.font.size = Pt(10)
            continue
        if not line.strip():
            flush()
            continue
        if markdown:
            heading = _MD_HEADING.match(line)
            bullet = _MD_BULLET.match(line)
            number = _MD_NUMBER.match(line)
            if heading:
                flush()
                level = min(len(heading.group(1)), 3)
                doc.add_heading(_strip_md(heading.group(2)), level=level)
                continue
            if _MD_RULE.match(line):
                flush()
                continue
            if bullet or number:
                flush()
                style = "List Bullet" if bullet else "List Number"
                _add_inline(doc.add_paragraph(style=style), (bullet or number).group(1), True)
                continue
        buffer.append(line.strip())
    flush()
    return doc


def _strip_md(text: str) -> str:
    return _MD_INLINE.sub(lambda m: m.group(2) or m.group(4) or m.group(5), text)


def _add_inline(paragraph, text: str, markdown: bool):
    """**bold**, *italic* și `cod` devin formatare, nu rămân ca semne în text."""
    if not markdown:
        paragraph.add_run(text)
        return
    pos = 0
    for m in _MD_INLINE.finditer(text):
        if m.start() > pos:
            paragraph.add_run(text[pos:m.start()])
        if m.group(2):
            paragraph.add_run(m.group(2)).bold = True
        elif m.group(4):
            paragraph.add_run(m.group(4)).italic = True
        else:
            run = paragraph.add_run(m.group(5))
            run.font.name = _CODE_FONT
        pos = m.end()
    if pos < len(text):
        paragraph.add_run(text[pos:])


# ------------------------------------------------------------------ Word / LibreOffice

def _libreoffice_exe():
    found = shutil.which("soffice")
    if found:
        return found
    for root in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
        if root:
            exe = os.path.join(root, "LibreOffice", "program", "soffice.exe")
            if os.path.isfile(exe):
                return exe
    return None


def converter_available() -> bool:
    from .pdf_export import word_available   # Word e doar pe Windows; web-ul nu-l încarcă
    return word_available() or _libreoffice_exe() is not None


def _office_to_document(path: str):
    from .pdf_export import _powershell_exe, word_available
    ext = os.path.splitext(path)[1].lower()
    with tempfile.TemporaryDirectory(prefix="docxclean_") as tmp:
        out = os.path.join(tmp, "document.docx")
        try:
            if word_available():
                env = dict(os.environ, DCX_SRC=os.path.abspath(path), DCX_OUT=out)
                subprocess.run([_powershell_exe(), "-NoProfile", "-NonInteractive",
                                "-Command", _PS_CONVERT],
                               env=env, capture_output=True, text=True,
                               timeout=CONVERT_TIMEOUT_S,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            elif _libreoffice_exe():
                src = os.path.join(tmp, "document" + ext)
                shutil.copyfile(path, src)
                subprocess.run([_libreoffice_exe(), "--headless", "--convert-to", "docx",
                                "--outdir", tmp, src],
                               capture_output=True, text=True, timeout=CONVERT_TIMEOUT_S,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            else:
                raise ValueError(f"Pentru fișierele {ext} e nevoie de Microsoft Word sau "
                                 "LibreOffice. Salvează documentul ca .docx și încearcă din nou.")
        except subprocess.TimeoutExpired as e:
            raise ValueError("Conversia a durat prea mult. Închide ferestrele Word "
                             "deschise și încearcă din nou.") from e
        if not os.path.isfile(out):
            log.error("Conversia %s a eșuat", path)
            raise ValueError(f"Nu am putut deschide fișierul {ext}. Deschide-l în Word, "
                             "salvează-l ca .docx și încearcă din nou.")
        # Document() citește tot fișierul în memorie: folderul temporar se poate șterge
        with open(out, "rb") as f:
            return Document(io.BytesIO(f.read()))
