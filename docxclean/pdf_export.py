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

from .config import log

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
    pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    env = dict(os.environ, DCX_SRC=os.path.abspath(docx_path),
               DCX_PDF=os.path.abspath(pdf_path),
               DCX_SAVE_DOCX="1" if update_docx else "0")
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive",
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
