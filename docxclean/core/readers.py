"""Citirea documentelor care nu sunt .docx.

Tot programul lucrează pe un document python-docx. Formatele de aici se
transformă întâi în unul:
- .txt și .md direct în Python (Markdown: titluri, liste, cod, **bold**);
- .doc, .odt și .rtf prin Microsoft Word (COM, ca exportul PDF) sau, fără
  Word, prin LibreOffice în linie de comandă. Fișierul original nu se schimbă;
  conversia se face într-un folder temporar.
Doar pentru Verificare și Comparare (textul, fără formatare):
- .pdf, .pptx; .ppt prin PowerPoint sau LibreOffice;
- .odp, .html, .htm, .epub, .ipynb, .tex, cod sursă și .zip cu proiectul (formats.py);
- scanări și poze prin Tesseract OCR, dacă e instalat (ocr.py).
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
from .formats import (
    CODE_EXTS,
    code_blocks,
    epub_blocks,
    html_file_blocks,
    ipynb_markdown,
    odf_blocks,
    pptx_text_from_zip,
    tex_blocks,
    zip_blocks,
)
from .ocr import IMAGE_EXTS, image_text, pdf_scan_text

DOCX = ".docx"
TEXT_EXTS = {".txt", ".md", ".markdown"}
OFFICE_EXTS = {".doc", ".odt", ".rtf"}
SUPPORTED_EXTS = {DOCX} | TEXT_EXTS | OFFICE_EXTS
# doar pentru verificare și comparare: se ia textul, formatarea se pierde
PRESENTATION_EXTS = {".pptx", ".ppt", ".odp"}
WEB_EXTS = {".html", ".htm", ".epub"}
READ_ONLY_EXTS = ({".pdf", ".ipynb", ".tex", ".zip"} | PRESENTATION_EXTS | WEB_EXTS
                  | CODE_EXTS | IMAGE_EXTS)
CHECK_EXTS = SUPPORTED_EXTS | READ_ONLY_EXTS

CONVERT_TIMEOUT_S = 180
_CODE_FONT = "Consolas"   # rm_standard recunoaște codul după fontul monospace

# PowerPoint: fără fereastră (WithWindow = 0), doar citire, salvează ca .pptx (24)
_PS_CONVERT_PPT = r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
    $app.DisplayAlerts = 1
    $app.AutomationSecurity = 3
    $prs = $app.Presentations.Open($env:DCX_SRC, -1, 0, 0)
    $prs.SaveAs($env:DCX_OUT, 24)
    $prs.Close()
} finally {
    $app.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
"""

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


def open_document(path: str, text_only: bool = False):
    """Orice format suportat -> document python-docx. ValueError cu mesaj
    pentru om dacă fișierul lipsește, formatul nu e suportat sau conversia
    a eșuat. text_only=True acceptă și .pdf și .pptx (doar textul)."""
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
    if text_only and ext == ".odt":
        # pentru verificare ajunge textul: fără Word, mai repede, și pe telefon
        return blocks_to_document(odf_blocks(path))
    if ext in OFFICE_EXTS:
        return _office_to_document(path)
    if text_only and ext in READ_ONLY_EXTS:
        return _read_only_document(path, ext)
    allowed = CHECK_EXTS if text_only else SUPPORTED_EXTS
    raise ValueError("Formatul nu e suportat. Se pot deschide: "
                     + ", ".join(sorted(allowed)) + ".")


def _read_only_document(path: str, ext: str):
    if ext == ".pdf":
        return text_to_document(_pdf_text(path), markdown=False)
    if ext == ".pptx":
        return text_to_document(_pptx_text(path), markdown=False)
    if ext == ".ppt":
        return text_to_document(_ppt_text(path), markdown=False)
    if ext == ".ipynb":
        return text_to_document(ipynb_markdown(path), markdown=True)
    if ext in IMAGE_EXTS:
        return text_to_document(image_text([path]), markdown=False)
    readers = {".odp": odf_blocks, ".html": html_file_blocks, ".htm": html_file_blocks,
               ".epub": epub_blocks, ".tex": tex_blocks, ".zip": zip_blocks}
    return blocks_to_document(readers.get(ext, code_blocks)(path))


def blocks_to_document(blocks):
    """Blocurile din formats.py -> document; codul cu font monospace, ca rm_standard
    și Mistake-Finder să-l recunoască (fără ortografie și diacritice în cod)."""
    doc = Document()
    for kind, text, level in blocks.items:
        if kind == "h":
            doc.add_heading(text, level=max(1, min(level, 3)))
        elif kind == "li":
            doc.add_paragraph(text, style="List Bullet")
        elif kind == "code":
            for line in text.split("\n"):
                run = doc.add_paragraph().add_run(line.rstrip())
                run.font.name = _CODE_FONT
                run.font.size = Pt(10)
        else:
            doc.add_paragraph(text)
    return doc


def _pdf_text(path: str) -> str:
    from pypdf import PdfReader
    from pypdf.errors import PdfReadError
    try:
        reader = PdfReader(path)
        if reader.is_encrypted:
            raise ValueError("PDF-ul e protejat cu parolă.")
        pages = [page.extract_text() or "" for page in reader.pages]
    except PdfReadError as e:
        raise ValueError(f"Nu pot citi PDF-ul: {e}") from e
    text = _join_pdf_lines("\n\n".join(pages))
    if not text.strip():
        return pdf_scan_text(path)      # scanat: OCR, dacă Tesseract e instalat
    return text


def _join_pdf_lines(text: str) -> str:
    """În PDF fiecare rând vizual e o linie separată. Liniile unui paragraf se
    lipesc la loc; paragraf nou doar după un rând gol sau o propoziție încheiată
    urmată de majusculă."""
    out = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            out.append("")
        elif out and out[-1] and not (out[-1][-1] in ".!?:" and line[0].isupper()):
            out[-1] = out[-1][:-1] + line if out[-1].endswith("-") else f"{out[-1]} {line}"
        else:
            out.append(line)
    return "\n\n".join(p for p in out if p)


def _pptx_text(path: str) -> str:
    try:
        from pptx import Presentation
        from pptx.exc import PackageNotFoundError
    except ImportError:            # pe telefon python-pptx nu e: ajunge XML-ul diapozitivelor
        return pptx_text_from_zip(path)
    try:
        prs = Presentation(path)
    except (PackageNotFoundError, KeyError, ValueError) as e:
        raise ValueError(f"Nu pot deschide prezentarea: {e}") from e
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                parts += [p.text for p in shape.text_frame.paragraphs if p.text.strip()]
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame
            if notes is not None and notes.text.strip():
                parts.append(notes.text)
    if not parts:
        raise ValueError("Prezentarea nu are text.")
    return "\n\n".join(parts)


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
    from ..clean.pdf_export import word_available  # Word e doar pe Windows; web-ul nu-l încarcă
    return word_available() or _libreoffice_exe() is not None


def _ppt_text(path: str) -> str:
    """.ppt vechi: PowerPoint (fără fereastră) sau LibreOffice -> .pptx, apoi textul."""
    from ..clean.pdf_export import _powershell_exe
    with tempfile.TemporaryDirectory(prefix="docxclean_") as tmp:
        out = os.path.join(tmp, "prezentare.pptx")
        try:
            if _powerpoint_available():
                env = dict(os.environ, DCX_SRC=os.path.abspath(path), DCX_OUT=out)
                subprocess.run([_powershell_exe(), "-NoProfile", "-NonInteractive",
                                "-Command", _PS_CONVERT_PPT],
                               env=env, capture_output=True, text=True,
                               timeout=CONVERT_TIMEOUT_S,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            elif _libreoffice_exe():
                src = os.path.join(tmp, "prezentare.ppt")
                shutil.copyfile(path, src)
                subprocess.run([_libreoffice_exe(), "--headless", "--convert-to", "pptx",
                                "--outdir", tmp, src],
                               capture_output=True, text=True, timeout=CONVERT_TIMEOUT_S,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            else:
                raise ValueError("Pentru fișierele .ppt e nevoie de PowerPoint sau LibreOffice. "
                                 "Salvează prezentarea ca .pptx și încearcă din nou.")
        except subprocess.TimeoutExpired as e:
            raise ValueError("Conversia prezentării a durat prea mult.") from e
        if not os.path.isfile(out):
            raise ValueError("Nu am putut deschide prezentarea .ppt. Salveaz-o ca .pptx.")
        return _pptx_text(out)


def _powerpoint_available() -> bool:
    """PowerPoint înregistrat ca server COM (cheia PowerPoint.Application)."""
    try:
        import winreg
    except ImportError:
        return False
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"))
        return True
    except OSError:
        return False


def _office_to_document(path: str):
    from ..clean.pdf_export import _powershell_exe, word_available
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


_COUNT_RE = re.compile(r"[^\W_]+", re.UNICODE)


def count_words(path: str) -> int:
    """Câte cuvinte are documentul (text și tabele), înainte de verificare:
    la un text foarte scurt programul întreabă dacă merită verificat."""
    doc = open_document(path, text_only=True)
    texts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        texts += [cell.text for row in table.rows for cell in row.cells]
    return sum(len(_COUNT_RE.findall(t)) for t in texts)
