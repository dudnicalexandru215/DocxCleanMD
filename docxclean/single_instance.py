"""Un singur program deschis: a doua pornire (de exemplu „Curăță” din meniul
Explorer cât programul stă lângă ceas) trimite fișierele primei și se închide.

Legătura e un named pipe Windows al utilizatorului curent (multiprocessing.
connection, din biblioteca standard). Se trimit doar octeți JSON, niciodată
obiecte pickle: alt program local nu poate rula cod prin pipe, poate cel mult
propune căi, iar acestea se verifică la fel ca argumentele din linia de comandă.
"""

import getpass
import hashlib
import json
import queue
import sys
import threading
from multiprocessing import AuthenticationError
from multiprocessing.connection import Client, Listener

from .core.config import log

AUTHKEY = b"DocxCleanMD-single-instance"
MAX_MESSAGE = 64 * 1024


def _address() -> str:
    user = hashlib.sha1(getpass.getuser().encode("utf-8")).hexdigest()[:12]
    return rf"\\.\pipe\DocxCleanMD-{user}"


def send_to_running(argv) -> bool:
    """True dacă un program deschis a primit argumentele (atunci acesta se închide)."""
    if sys.platform != "win32":
        return False
    try:
        with Client(_address(), family="AF_PIPE", authkey=AUTHKEY) as conn:
            conn.send_bytes(json.dumps(list(argv)).encode("utf-8"))
        return True
    except (OSError, EOFError):
        return False


class InstanceServer:
    """Primește argumentele celorlalte porniri; fereastra le citește cu poll()."""

    def __init__(self):
        self.messages = queue.Queue()
        self.listener = None
        if sys.platform != "win32":
            return
        try:
            self.listener = Listener(_address(), family="AF_PIPE", authkey=AUTHKEY)
        except OSError:
            log.warning("Pipe-ul pentru a doua pornire nu s-a creat", exc_info=True)
            return
        threading.Thread(target=self._serve, daemon=True).start()

    def _serve(self):
        while True:
            try:
                with self.listener.accept() as conn:
                    data = json.loads(conn.recv_bytes(MAX_MESSAGE).decode("utf-8"))
            except OSError:
                return              # listener închis
            except (EOFError, ValueError, AuthenticationError):
                log.warning("Mesaj greșit de la a doua pornire", exc_info=True)
                continue
            if isinstance(data, list) and all(isinstance(a, str) for a in data):
                self.messages.put(data)

    def poll(self):
        """Toate argumentele primite de la ultima citire."""
        out = []
        while True:
            try:
                out.append(self.messages.get_nowait())
            except queue.Empty:
                return out
