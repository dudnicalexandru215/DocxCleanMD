"""Procesarea completă a unui fișier și salvarea rezultatului *_Curat.docx."""

import os
import re
from dataclasses import dataclass

from docx import Document

from ..check.ai_traces import _quick_problem_char_count
from ..core.config import log
from ..core.readers import SUPPORTED_EXTS, open_document
from .ai_clean import clean_ai_slop
from .compliance import check_compliance
from .rm_standard import apply_rm_standard

# ---------------------------------------------------------------------------
# Procesare completă
# ---------------------------------------------------------------------------


DEFAULT_SUFFIX = "_Curat"
_SUFFIX_OK_RE = re.compile(r"^[\w\-. ]{1,30}$")


@dataclass(frozen=True)
class OutputOptions:
    """Unde se salvează rezultatul: folder gol = lângă original."""
    folder: str = ""
    suffix: str = DEFAULT_SUFFIX
    # pus de interfață când în aceeași listă sunt a.doc și a.odt: altfel
    # ambele ar da a_Curat.docx și al doilea l-ar rescrie pe primul
    keep_ext: bool = False

    def clean_suffix(self) -> str:
        # sufixul vine din setări: fără separatoare de cale sau caractere interzise
        return self.suffix if _SUFFIX_OK_RE.match(self.suffix or "") else DEFAULT_SUFFIX


def _output_candidates(src_path: str, output=None):
    """Numele posibile ale rezultatului, în ordine: <nume>_Curat.docx,
    <nume>_Curat_2.docx, ... Sufixul existent nu se mai dublează (foaie de
    titlu -> curățare dădea înainte „x_Curat_Curat.docx”), iar fișierul
    sursă nu e suprascris niciodată."""
    output = output or OutputOptions()
    suffix = output.clean_suffix()
    base, ext = os.path.splitext(src_path)
    if output.keep_ext and ext:
        base = f"{base}_{ext[1:].lower()}"
    if output.folder:
        base = os.path.join(output.folder, os.path.basename(base))
    base = re.sub(re.escape(suffix) + r"(?:_\d+)?$", "", base, flags=re.IGNORECASE)
    src_norm = os.path.normcase(os.path.abspath(src_path))
    for i in range(1, 100):
        cand = f"{base}{suffix}.docx" if i == 1 else f"{base}{suffix}_{i}.docx"
        if os.path.normcase(os.path.abspath(cand)) != src_norm:
            yield cand


def save_document(doc, src_path: str, output=None) -> str:
    """Salvează ca <nume>_Curat.docx (cu fallback _Curat_2, _Curat_3... dacă
    fișierul e deschis în Word sau e protejat la scriere)."""
    if output and output.folder:
        os.makedirs(output.folder, exist_ok=True)
    out_path = None
    for out_path in _output_candidates(src_path, output):
        try:
            doc.save(out_path)
            return out_path
        except PermissionError:
            continue
    raise PermissionError(
        f"Nu pot salva {out_path}: fișierul este deschis în Word sau este protejat la scriere.")


# rezultatele programului și fișierele temporare Word nu se reiau la o procesare de folder
_OWN_OUTPUT_RE = re.compile(r"_(?:Curat|Verificare)(?:_\d+)?\.docx$", re.IGNORECASE)


def expand_docx_paths(paths) -> tuple:
    """Fișiere și foldere -> (documente .docx, câte elemente au fost sărite).
    Dintr-un folder se iau toate .docx, și din subfoldere, fără „~$…” (fișierul
    temporar al unui document deschis în Word) și fără rezultatele noastre."""
    found, skipped = [], 0
    for path in paths:
        if os.path.isdir(path):
            for folder, _dirs, names in os.walk(path):
                for name in sorted(names):
                    if (name.lower().endswith(".docx") and not name.startswith("~$")
                            and not _OWN_OUTPUT_RE.search(name)):
                        found.append(os.path.join(folder, name))
        elif path.lower().endswith(".docx"):
            found.append(path)
        else:
            skipped += 1
    return list(dict.fromkeys(found)), skipped


def expand_input_paths(paths, exts=SUPPORTED_EXTS) -> tuple:
    """Ca expand_docx_paths, dar ia toate formatele pe care le citește programul
    (.docx, .txt, .md, .doc, .odt, .rtf; la Verificare și .pdf, .pptx).
    Folosită de interfață."""
    found, skipped = [], 0
    for path in paths:
        if os.path.isdir(path):
            for folder, _dirs, names in os.walk(path):
                for name in sorted(names):
                    if (os.path.splitext(name)[1].lower() in exts
                            and not name.startswith("~$") and not _OWN_OUTPUT_RE.search(name)):
                        found.append(os.path.join(folder, name))
        elif os.path.splitext(path)[1].lower() in exts:
            found.append(path)
        else:
            skipped += 1
    return list(dict.fromkeys(found)), skipped


def open_docx(src_path: str):
    """Deschide un .docx sau aruncă ValueError cu un mesaj pentru om."""
    if not os.path.isfile(src_path):
        raise ValueError(f"Fișierul nu există: {src_path}")

    _, ext = os.path.splitext(src_path)
    ext_l = ext.lower()
    if ext_l == ".doc":
        raise ValueError(
            "Formatul vechi .doc nu este suportat. Deschide documentul în Word "
            "și salvează-l ca .docx, apoi repetați curățarea.")
    if ext_l != ".docx":
        raise ValueError("Doar fișierele .docx sunt suportate.")

    try:
        return Document(src_path)
    except Exception as e:
        raise ValueError(
            f"Nu pot deschide documentul (posibil protejat cu parolă sau corupt): {e}") from e


class OperationCancelled(Exception):
    """Utilizatorul a apăsat „Anulează” între doi pași ai procesării."""


# pașii afișați în bara de progres: (cheie, text pentru utilizator)
PROGRESS_STEPS = [
    ("open", "Deschid documentul"),
    ("ai", "Curăț urmele AI"),
    ("rm", "Aplic standardul academic RM"),
    ("save", "Salvez rezultatul"),
]


def process_document(src_path: str, do_ai: bool, do_rm: bool,
                     strict=False, add_toc=True, preset=None, header_text=None,
                     deep_ai: bool = True, stats=None, progress=None, profile=None,
                     output=None) -> str:
    """profile: FormatProfile pentru standardul RM (altfel presetul inclus `preset`).
    output: OutputOptions (folder, sufix); implicit lângă original, cu _Curat.
    progress (opțional): funcție apelată cu cheia pasului din PROGRESS_STEPS
    înainte de fiecare pas. Poate arunca OperationCancelled ca să oprească
    procesarea; fișierul sursă rămâne neatins, rezultatul nu se salvează."""
    def _step(key):
        if progress is not None:
            progress(key)

    _step("open")
    doc = open_document(src_path)

    # Pentru raportul GUI/CLI: numărăm caracterele problematice înainte/după
    # (doar când ni se cere statistica — apelurile vechi rămân rapide ca înainte)
    if stats is not None and do_ai and deep_ai:
        try:
            stats["invisible_before"] = _quick_problem_char_count(doc)
        except Exception:
            stats["invisible_before"] = None
    if do_ai:
        _step("ai")
        clean_ai_slop(doc, deep_ai=deep_ai, stats=stats)
    if do_rm:
        _step("rm")
        rm_stats = stats.setdefault("rm", {}) if stats is not None else None
        apply_rm_standard(doc, strict=strict, add_toc=add_toc, preset=preset,
                          header_text=header_text, stats=rm_stats, profile=profile)
        if stats is not None:
            stats["compliance"] = check_compliance(doc)
    if not do_ai and not do_rm:
        raise ValueError("Selectează cel puțin o opțiune de curățare.")
    if stats is not None and do_ai and deep_ai and stats.get("invisible_before") is not None:
        try:
            after = _quick_problem_char_count(doc)
            stats["invisible_after"] = after
            stats["invisible_removed"] = max(0, stats["invisible_before"] - after)
        except Exception:
            log.debug("ignorat", exc_info=True)

    _step("save")
    return save_document(doc, src_path, output)


def process_document_with_stats(src_path: str, do_ai: bool, do_rm: bool,
                                strict=False, add_toc=True, preset=None,
                                header_text=None, deep_ai: bool = True, progress=None,
                                profile=None, output=None):
    """Ca process_document, dar returnează și statistica modificărilor."""
    stats = {}
    out = process_document(src_path, do_ai, do_rm, strict=strict, add_toc=add_toc,
                           preset=preset, header_text=header_text,
                           deep_ai=deep_ai, stats=stats, progress=progress,
                           profile=profile, output=output)
    return out, stats
