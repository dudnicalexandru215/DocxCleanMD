"""Procesarea unei liste de documente, comună curățării și Mistake-Finder.

Rulează într-un fir separat și trimite totul printr-o coadă, fiindcă Tk nu
se poate atinge din alt fir. Mesajele:
  ("progress", idx, key)          pasul `key` al documentului idx a început
  ("done", idx, True, result)     documentul idx e gata
  ("done", idx, False, mesaj)     eroare, mesajul e deja scris pentru om
  ("cancelled", idx)              utilizatorul a apăsat „Anulează”
  ("finished", total)             ultimul mesaj, mereu
"""

import threading

from ..core.config import log, log_file_path
from .pipeline import OperationCancelled


def friendly_error(exc: Exception) -> str:
    """Mesaj pentru utilizator: ce s-a întâmplat și ce să facă.
    Detaliile tehnice ajung doar în jurnal."""
    if isinstance(exc, PermissionError):
        return ("Documentul e deschis în Word sau e protejat la scriere. "
                "Închide-l și încearcă din nou.")
    if isinstance(exc, ValueError):
        return str(exc)   # mesajele din pipeline sunt deja scrise pentru om
    return ("Nu am putut procesa documentul. "
            f"Detaliile tehnice sunt în jurnal: {log_file_path()}")


def run_batch(paths, job, out_q, cancel: threading.Event, pause: threading.Event = None):
    """job(path, progress) -> rezultat. progress(key) anunță pasul curent și
    aruncă OperationCancelled dacă s-a cerut anularea. Cât timp `pause` e
    setat, lucrul stă între pași (pagina Activitate, butonul „Pauză”)."""
    for idx, path in enumerate(paths):
        def progress(key, idx=idx):
            while pause is not None and pause.is_set() and not cancel.is_set():
                cancel.wait(0.2)
            if cancel.is_set():
                raise OperationCancelled()
            out_q.put(("progress", idx, key))
        try:
            progress("open")
            out_q.put(("done", idx, True, job(path, progress)))
        except OperationCancelled:
            out_q.put(("cancelled", idx))
            break
        except Exception as e:
            log.exception("Procesarea a eșuat: %s", path)
            out_q.put(("done", idx, False, friendly_error(e)))
    out_q.put(("finished", len(paths)))


def start_batch(paths, job, out_q, cancel: threading.Event,
                pause: threading.Event = None) -> threading.Thread:
    thread = threading.Thread(target=run_batch, args=(list(paths), job, out_q, cancel, pause),
                              daemon=True)
    thread.start()
    return thread
