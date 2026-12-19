"""Export PDF prin Microsoft Word instalat pe calculator.

De ce Word și nu o bibliotecă Python: cuprinsul (câmp TOC) și numerele de
pagină le calculează doar un motor de paginare. Word le actualizează, apoi
salvează PDF-ul exact cum îl vede profesorul. Fără Word, opțiunea e dezactivată.

Word e pornit prin PowerShell (COM), nu prin pywin32: nu adaugă o dependență
și nici module ascunse pentru PyInstaller. Căile se transmit prin variabile de
mediu, nu în textul comenzii, ca un nume de fișier cu ghilimele să nu poată
schimba scriptul.

Se actualizează doar cuprinsul; numerele de pagină (PAGE) Word le calculează
oricum la export. Nu se apelează Fields.Update() pe tot documentul: câmpuri ca
INCLUDETEXT, INCLUDEPICTURE sau LINK ar încărca fișiere și adrese din document
(inclusiv de pe un server din rețea, care poate afla hash-ul parolei Windows).
"""

import os
import subprocess
import sys

from docx import Document
from docx.oxml.ns import qn

from ..core.config import log

# timp maxim pentru un document (Word pornește încet la prima rulare)
PDF_TIMEOUT_S = 240

_PS_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    # macrocomenzile documentului nu rulează (msoAutomationSecurityForceDisable)
    $word.AutomationSecurity = 3
    $word.Options.UpdateLinksAtOpen = $false
    $doc = $word.Documents.Open($env:DCX_SRC, $false, $false, $false)
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() | Out-Null }
    if ($env:DCX_SAVE_DOCX -eq '1') { $doc.Save() } else { $doc.Saved = $true }
    $doc.ExportAsFixedFormat($env:DCX_PDF, 17)
    $doc.Close()
} finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
"""


# Câmpuri pe care Word le poate actualiza fără să citească nimic din afara
# documentului. Orice alt câmp (INCLUDEPICTURE, LINK, DDE, câmpuri noi pe care
# nu le cunoaștem) se blochează: listă de permise, nu de interzise.
_SAFE_FIELDS = {"TOC", "PAGE", "NUMPAGES", "SECTIONPAGES", "SECTION", "PAGEREF", "REF",
                "SEQ", "STYLEREF", "HYPERLINK", "DATE", "TIME", "CREATEDATE", "SAVEDATE",
                "PRINTDATE", "TITLE", "AUTHOR", "NUMWORDS", "NOTEREF", "TC", "XE", "INDEX",
                "LISTNUM", "AUTONUM", "AUTONUMLGL", "AUTONUMOUT", "SYMBOL", "QUOTE", "="}
_HYPERLINK_RELTYPE = "/hyperlink"
_TEMPLATE_RELTYPE = "/attachedTemplate"


def _field_name(instr: str) -> str:
    words = (instr or "").split()
    return words[0].upper() if words else ""


def _lock_unsafe_fields(root) -> int:
    locked = 0
    for fld in root.iter(qn("w:fldSimple")):
        if _field_name(fld.get(qn("w:instr"))) not in _SAFE_FIELDS:
            fld.set(qn("w:fldLock"), "1")
            locked += 1
    # câmpuri complexe: begin ... instrText ... separate/end, pot fi imbricate;
    # instrucțiunea se adună din toate instrText-urile câmpului curent
    stack = []
    for el in root.iter(qn("w:fldChar"), qn("w:instrText")):
        if el.tag == qn("w:instrText"):
            if stack:
                stack[-1][1].append(el.text or "")
            continue
        kind = el.get(qn("w:fldCharType"))
        if kind == "begin":
            stack.append((el, []))
        elif kind == "end" and stack:
            begin, parts = stack.pop()
            if _field_name("".join(parts)) not in _SAFE_FIELDS:
                begin.set(qn("w:fldLock"), "1")
                locked += 1
    return locked


def _prepare_for_word(docx_path: str) -> int:
    """Pregătește fișierul pentru Word: blochează câmpurile care nu sunt pe
    lista de permise în toate părțile (corp, antete, note, comentarii), scoate
    „actualizează câmpurile la deschidere” și șablonul atașat. Dacă rămân
    legături externe (imagini legate, obiecte OLE, subdocumente), refuză:
    Word le-ar încărca de pe disc sau din rețea. Returnează câmpurile blocate."""
    doc = Document(docx_path)
    settings = doc.settings.element
    for tag in ("w:updateFields", "w:attachedTemplate"):
        el = settings.find(qn(tag))
        if el is not None:
            settings.remove(el)
    locked = 0
    external = set()
    for part in doc.part.package.iter_parts():
        element = getattr(part, "_element", None)
        if element is not None:
            locked += _lock_unsafe_fields(element)
        for rid, rel in list(part.rels.items()):
            if not rel.is_external or rel.reltype.endswith(_HYPERLINK_RELTYPE):
                continue
            if rel.reltype.endswith(_TEMPLATE_RELTYPE):
                part.rels.pop(rid)
            else:
                external.add(rel.reltype.rsplit("/", 1)[-1])
    if external:
        raise ValueError("Documentul conține elemente legate din afara lui ("
                         + ", ".join(sorted(external)) + "). Pentru siguranță PDF-ul nu se "
                         "creează automat: salvează-l din Word cu Fișier, Salvare ca PDF.")
    doc.save(docx_path)
    return locked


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


def export_pdf(docx_path: str, update_docx: bool = True) -> str:
    """Creează <nume>.pdf lângă documentul dat și îl returnează.

    update_docx: salvează și în .docx cuprinsul și câmpurile actualizate,
    ca documentul să nu mai arate textul provizoriu al cuprinsului."""
    if not word_available():
        raise ValueError("Exportul PDF are nevoie de Microsoft Word instalat pe calculator.")
    locked = _prepare_for_word(docx_path)
    if locked:
        log.warning("Export PDF: %d câmpuri blocate în %s", locked, docx_path)
    pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    env = dict(os.environ, DCX_SRC=os.path.abspath(docx_path),
               DCX_PDF=os.path.abspath(pdf_path),
               DCX_SAVE_DOCX="1" if update_docx else "0")
    try:
        proc = subprocess.run(
            [_powershell_exe(), "-NoProfile", "-NonInteractive",
             "-Command", _PS_SCRIPT],
            env=env, capture_output=True, text=True, timeout=PDF_TIMEOUT_S,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired as e:
        raise ValueError("Word nu a răspuns la timp. Închide ferestrele Word deschise "
                         "și încearcă din nou.") from e
    if proc.returncode != 0 or not os.path.isfile(pdf_path):
        log.error("Export PDF eșuat (%s): %s", proc.returncode, proc.stderr.strip())
        raise ValueError("Word nu a putut salva PDF-ul. Dacă PDF-ul cu același nume e "
                         "deschis, închide-l și încearcă din nou.")
    return pdf_path
