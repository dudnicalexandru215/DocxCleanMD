"""Iconița din tavă (lângă ceas), prin Shell_NotifyIconW din ctypes.

Fără pachete noi: pystray e LGPL și nu mai primește versiuni. Iconița are
fereastra ei ascunsă și bucla ei de mesaje Windows pe un fir separat; Tk nu
se atinge de pe firul acela: comenzile ajung în coadă și le citește
fereastra principală cu after().
"""

import ctypes
import os
import queue
import sys
import threading
from ctypes import wintypes

from ..core.config import PROJECT_DIR, log

WM_APP_TRAY = 0x8000 + 1
WM_CLOSE, WM_DESTROY, WM_COMMAND = 0x0010, 0x0002, 0x0111
WM_LBUTTONUP, WM_RBUTTONUP, WM_LBUTTONDBLCLK = 0x0202, 0x0205, 0x0203
NIM_ADD, NIM_DELETE = 0, 2
NIF_MESSAGE, NIF_ICON, NIF_TIP = 1, 2, 4
TPM_RETURNCMD, TPM_RIGHTBUTTON = 0x100, 0x2
MF_STRING, MF_SEPARATOR = 0, 0x800
IMAGE_ICON, LR_LOADFROMFILE, LR_DEFAULTSIZE = 1, 0x10, 0x40
MENU = (("open", "Deschide DocxClean MD"), ("mini", "Fereastra mini"), None,
        ("quit", "Ieșire"))

LRESULT = ctypes.c_ssize_t
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM,
                             wintypes.LPARAM)


class WNDCLASSW(ctypes.Structure):
    _fields_ = [("style", wintypes.UINT), ("lpfnWndProc", WNDPROC),
                ("cbClsExtra", ctypes.c_int), ("cbWndExtra", ctypes.c_int),
                ("hInstance", wintypes.HINSTANCE), ("hIcon", wintypes.HICON),
                ("hCursor", wintypes.HANDLE), ("hbrBackground", wintypes.HBRUSH),
                ("lpszMenuName", wintypes.LPCWSTR), ("lpszClassName", wintypes.LPCWSTR)]


class NOTIFYICONDATAW(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.DWORD), ("hWnd", wintypes.HWND), ("uID", wintypes.UINT),
                ("uFlags", wintypes.UINT), ("uCallbackMessage", wintypes.UINT),
                ("hIcon", wintypes.HICON), ("szTip", wintypes.WCHAR * 128),
                ("dwState", wintypes.DWORD), ("dwStateMask", wintypes.DWORD),
                ("szInfo", wintypes.WCHAR * 256), ("uVersion", wintypes.UINT),
                ("szInfoTitle", wintypes.WCHAR * 64), ("dwInfoFlags", wintypes.DWORD),
                ("guidItem", ctypes.c_byte * 16), ("hBalloonIcon", wintypes.HICON)]


def _icon_path():
    base = getattr(sys, "_MEIPASS", PROJECT_DIR)
    path = os.path.join(base, "icon.ico")
    if not os.path.isfile(path):
        path = os.path.join(PROJECT_DIR, "assets", "icon.ico")
    return path if os.path.isfile(path) else None


class TrayIcon:
    POLL_MS = 200

    def __init__(self, app):
        self.app = app
        self.commands = queue.Queue()
        self.hwnd = None
        self._ready = threading.Event()
        if sys.platform != "win32":
            return
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()
        self._ready.wait(2)
        app.root.after(self.POLL_MS, self._poll)

    # ---- firul iconiței
    def _run(self):
        user32, shell32 = ctypes.windll.user32, ctypes.windll.shell32
        user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM,
                                          wintypes.LPARAM]
        user32.DefWindowProcW.restype = LRESULT
        hinst = ctypes.windll.kernel32.GetModuleHandleW(None)
        # callback-ul trebuie ținut în viață cât trăiește fereastra
        self._proc = WNDPROC(self._wndproc)
        wc = WNDCLASSW(lpfnWndProc=self._proc, hInstance=hinst,
                       lpszClassName="DocxCleanMDTray")
        user32.RegisterClassW(ctypes.byref(wc))
        user32.CreateWindowExW.restype = wintypes.HWND
        self.hwnd = user32.CreateWindowExW(0, "DocxCleanMDTray", "DocxClean MD", 0, 0, 0, 0, 0,
                                           None, None, hinst, None)
        path = _icon_path()
        user32.LoadImageW.restype = wintypes.HANDLE
        hicon = user32.LoadImageW(None, path, IMAGE_ICON, 0, 0,
                                  LR_LOADFROMFILE | LR_DEFAULTSIZE) if path else None
        if not hicon:
            user32.LoadIconW.restype = wintypes.HICON
            hicon = user32.LoadIconW(None, ctypes.c_void_p(32512))   # IDI_APPLICATION
        self.nid = NOTIFYICONDATAW(cbSize=ctypes.sizeof(NOTIFYICONDATAW), hWnd=self.hwnd,
                                   uID=1, uFlags=NIF_MESSAGE | NIF_ICON | NIF_TIP,
                                   uCallbackMessage=WM_APP_TRAY, hIcon=hicon,
                                   szTip="DocxClean MD")
        if not shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(self.nid)):
            log.warning("Iconița din tavă nu s-a adăugat")
        self._ready.set()
        msg = wintypes.MSG()
        while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            user32.TranslateMessage(ctypes.byref(msg))
            user32.DispatchMessageW(ctypes.byref(msg))

    def _wndproc(self, hwnd, msg, wparam, lparam):
        user32 = ctypes.windll.user32
        if msg == WM_APP_TRAY:
            if lparam in (WM_LBUTTONUP, WM_LBUTTONDBLCLK):
                self.commands.put("open")
            elif lparam == WM_RBUTTONUP:
                self._menu(hwnd)
            return 0
        if msg == WM_CLOSE:
            ctypes.windll.shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(self.nid))
            user32.DestroyWindow(hwnd)
            return 0
        if msg == WM_DESTROY:
            user32.PostQuitMessage(0)
            return 0
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    def _menu(self, hwnd):
        user32 = ctypes.windll.user32
        menu = user32.CreatePopupMenu()
        for i, item in enumerate(MENU, start=1):
            if item is None:
                user32.AppendMenuW(menu, MF_SEPARATOR, 0, None)
            else:
                user32.AppendMenuW(menu, MF_STRING, i, item[1])
        pt = wintypes.POINT()
        user32.GetCursorPos(ctypes.byref(pt))
        user32.SetForegroundWindow(hwnd)    # altfel meniul nu se închide la clic în afară
        chosen = user32.TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON, pt.x, pt.y, 0,
                                       hwnd, None)
        user32.DestroyMenu(menu)
        if chosen and MENU[chosen - 1]:
            self.commands.put(MENU[chosen - 1][0])

    # ---- firul principal
    def _poll(self):
        try:
            while True:
                command = self.commands.get_nowait()
                if command == "open":
                    self.app.restore()
                elif command == "mini":
                    self.app.open_mini()
                elif command == "quit":
                    self.app.quit()
                    return
        except queue.Empty:
            pass
        if self.hwnd:
            self.app.root.after(self.POLL_MS, self._poll)

    def remove(self):
        if self.hwnd:
            ctypes.windll.user32.PostMessageW(self.hwnd, WM_CLOSE, 0, 0)
            self.hwnd = None
