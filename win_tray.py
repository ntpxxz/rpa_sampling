"""
Pure-ctypes Windows system tray — drop-in replacement for the pystray+Pillow
version. Same TrayApp public API as the old tray.py, so rpa_iqc.py is unchanged.

Uses Shell_NotifyIconW + TrackPopupMenu + LoadImageW directly — no PIL image
decoding, no pystray backend — which shaves ~5-6 MB from the frozen EXE.
"""
import ctypes
import os
import queue
import subprocess
import threading
import tkinter as tk
from ctypes import wintypes
from tkinter import scrolledtext
from datetime import datetime

user32   = ctypes.windll.user32
shell32  = ctypes.windll.shell32
kernel32 = ctypes.windll.kernel32

# ── Win32 constants ──────────────────────────────────────────────────
WM_DESTROY        = 0x0002
WM_COMMAND        = 0x0111
WM_APP            = 0x8000
WM_LBUTTONUP      = 0x0202
WM_LBUTTONDBLCLK  = 0x0203
WM_RBUTTONUP      = 0x0205
WM_USER_TRAY      = WM_APP + 1

NIM_ADD    = 0x0
NIM_MODIFY = 0x1
NIM_DELETE = 0x2
NIF_MESSAGE = 0x01
NIF_ICON    = 0x02
NIF_TIP     = 0x04
NIF_INFO    = 0x10
NIIF_INFO   = 0x01

TPM_RIGHTBUTTON = 0x02
TPM_BOTTOMALIGN = 0x20

MF_STRING    = 0x00
MF_SEPARATOR = 0x800

IMAGE_ICON      = 1
LR_LOADFROMFILE = 0x0010
LR_DEFAULTSIZE  = 0x0040
LR_SHARED       = 0x8000

WS_OVERLAPPED = 0x00000000
IDC_ARROW     = 32512
IDI_APPLICATION = 32512

LRESULT = ctypes.c_long if ctypes.sizeof(ctypes.c_void_p) == 4 else ctypes.c_longlong
WNDPROC = ctypes.WINFUNCTYPE(
    LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
)


# ── Structures ───────────────────────────────────────────────────────
class POINT(ctypes.Structure):
    _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]


class GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_ulong),
        ("Data2", ctypes.c_ushort),
        ("Data3", ctypes.c_ushort),
        ("Data4", ctypes.c_byte * 8),
    ]


class WNDCLASSEXW(ctypes.Structure):
    _fields_ = [
        ("cbSize",        wintypes.UINT),
        ("style",         wintypes.UINT),
        ("lpfnWndProc",   WNDPROC),
        ("cbClsExtra",    ctypes.c_int),
        ("cbWndExtra",    ctypes.c_int),
        ("hInstance",     wintypes.HINSTANCE),
        ("hIcon",         wintypes.HICON),
        ("hCursor",       wintypes.HANDLE),
        ("hbrBackground", wintypes.HBRUSH),
        ("lpszMenuName",  wintypes.LPCWSTR),
        ("lpszClassName", wintypes.LPCWSTR),
        ("hIconSm",       wintypes.HICON),
    ]


class MSG(ctypes.Structure):
    _fields_ = [
        ("hwnd",    wintypes.HWND),
        ("message", wintypes.UINT),
        ("wParam",  wintypes.WPARAM),
        ("lParam",  wintypes.LPARAM),
        ("time",    wintypes.DWORD),
        ("pt",      POINT),
    ]


class NOTIFYICONDATAW(ctypes.Structure):
    _fields_ = [
        ("cbSize",               wintypes.DWORD),
        ("hWnd",                 wintypes.HWND),
        ("uID",                  wintypes.UINT),
        ("uFlags",               wintypes.UINT),
        ("uCallbackMessage",     wintypes.UINT),
        ("hIcon",                wintypes.HICON),
        ("szTip",                ctypes.c_wchar * 128),
        ("dwState",              wintypes.DWORD),
        ("dwStateMask",          wintypes.DWORD),
        ("szInfo",               ctypes.c_wchar * 256),
        ("uTimeout_or_Version",  wintypes.UINT),
        ("szInfoTitle",          ctypes.c_wchar * 64),
        ("dwInfoFlags",          wintypes.DWORD),
        ("guidItem",             GUID),
        ("hBalloonIcon",         wintypes.HICON),
    ]


# ── Function signatures ──────────────────────────────────────────────
user32.CreateWindowExW.restype    = wintypes.HWND
user32.DefWindowProcW.restype     = LRESULT
user32.LoadImageW.argtypes        = [wintypes.HINSTANCE, wintypes.LPCWSTR,
                                     wintypes.UINT, ctypes.c_int, ctypes.c_int,
                                     wintypes.UINT]
user32.LoadImageW.restype         = wintypes.HANDLE
user32.LoadIconW.restype          = wintypes.HICON
user32.LoadCursorW.restype        = wintypes.HANDLE
user32.CreatePopupMenu.restype    = wintypes.HMENU
user32.GetCursorPos.argtypes      = [ctypes.POINTER(POINT)]
user32.GetMessageW.argtypes       = [ctypes.POINTER(MSG), wintypes.HWND,
                                     wintypes.UINT, wintypes.UINT]
user32.DispatchMessageW.restype   = LRESULT
shell32.Shell_NotifyIconW.argtypes = [wintypes.DWORD,
                                      ctypes.POINTER(NOTIFYICONDATAW)]

# Menu IDs
ID_SHOW  = 1001
ID_LOG   = 1002
ID_PAUSE = 1003
ID_STOP  = 1099


class TrayApp:
    def __init__(self, title: str, icon_path: str, log_path: str,
                 stop_event: threading.Event, pause_event: threading.Event):
        self.title = title
        self.icon_path = icon_path
        self.log_path = log_path
        self.stop_event = stop_event
        self.pause_event = pause_event
        self._status_queue: queue.Queue[str] = queue.Queue()
        self._hwnd = None
        self._hicon = None
        self._hinst = None
        self._nid = None
        self._wndproc = None
        self._tk_root: tk.Tk | None = None
        self._tk_text: scrolledtext.ScrolledText | None = None
        self._tk_ready = threading.Event()

    # ── Public API (same shape as the old pystray version) ───────────
    def push(self, msg: str):
        stamp = datetime.now().strftime("%H:%M:%S")
        self._status_queue.put(f"[{stamp}] {msg}")

    def notify(self, msg: str, title: str | None = None):
        """Windows tray balloon notification — non-blocking."""
        if not self._hwnd or self._nid is None:
            return
        try:
            self._nid.uFlags = NIF_INFO
            self._nid.szInfo = (msg or "")[:255]
            self._nid.szInfoTitle = (title or self.title)[:63]
            self._nid.dwInfoFlags = NIIF_INFO
            shell32.Shell_NotifyIconW(NIM_MODIFY, ctypes.byref(self._nid))
        except Exception:
            pass

    # ── Tkinter status window (own thread) ───────────────────────────
    def _tk_thread(self):
        self._tk_root = tk.Tk()
        self._tk_root.title(f"{self.title} — Status")
        self._tk_root.geometry("560x340")
        self._tk_root.protocol("WM_DELETE_WINDOW", self._hide_status)
        try:
            self._tk_root.iconbitmap(self.icon_path)
        except Exception:
            pass
        self._tk_text = scrolledtext.ScrolledText(
            self._tk_root, state="disabled", font=("Consolas", 10),
            bg="#0b0b0b", fg="#8cff8c", insertbackground="#8cff8c",
            padx=8, pady=6,
        )
        self._tk_text.pack(fill="both", expand=True)
        self._tk_root.withdraw()
        self._tk_root.after(100, self._pump_queue)
        self._tk_ready.set()
        self._tk_root.mainloop()

    def _pump_queue(self):
        try:
            while True:
                self._append(self._status_queue.get_nowait())
        except queue.Empty:
            pass
        if self._tk_root:
            self._tk_root.after(200, self._pump_queue)

    def _append(self, line: str):
        self._tk_text.configure(state="normal")
        self._tk_text.insert("end", line + "\n")
        total = int(self._tk_text.index("end-1c").split(".")[0])
        if total > 500:
            self._tk_text.delete("1.0", f"{total - 500}.0")
        self._tk_text.see("end")
        self._tk_text.configure(state="disabled")

    def _show_status(self):
        if self._tk_root:
            self._tk_root.after(0, lambda: (
                self._tk_root.deiconify(),
                self._tk_root.lift(),
                self._tk_root.focus_force(),
            ))

    def _hide_status(self):
        if self._tk_root:
            self._tk_root.after(0, self._tk_root.withdraw)

    # ── Menu actions ─────────────────────────────────────────────────
    def _open_log(self):
        if not os.path.exists(self.log_path):
            self.push(f"log file not found: {self.log_path}")
            return
        try:
            os.startfile(self.log_path)
        except Exception:
            subprocess.Popen(["notepad.exe", self.log_path])

    def _toggle_pause(self):
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.push("RESUMED")
        else:
            self.pause_event.set()
            self.push("PAUSED (new polls will skip)")

    def _stop(self):
        self.push("stopping — bye")
        self.stop_event.set()
        if self._tk_root:
            try:
                self._tk_root.after(0, self._tk_root.destroy)
            except Exception:
                pass
        if self._nid is not None:
            try:
                shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(self._nid))
            except Exception:
                pass
        if self._hwnd:
            user32.DestroyWindow(self._hwnd)
        user32.PostQuitMessage(0)

    # ── Right-click popup menu ───────────────────────────────────────
    def _show_menu(self):
        pt = POINT()
        user32.GetCursorPos(ctypes.byref(pt))
        hmenu = user32.CreatePopupMenu()
        user32.AppendMenuW(hmenu, MF_STRING, ID_SHOW, "Open Status Window")
        user32.AppendMenuW(hmenu, MF_STRING, ID_LOG,  "Open Log File")
        user32.AppendMenuW(hmenu, MF_SEPARATOR, 0, None)
        pause_label = "Resume" if self.pause_event.is_set() else "Pause"
        user32.AppendMenuW(hmenu, MF_STRING, ID_PAUSE, pause_label)
        user32.AppendMenuW(hmenu, MF_SEPARATOR, 0, None)
        user32.AppendMenuW(hmenu, MF_STRING, ID_STOP, "Stop")
        user32.SetForegroundWindow(self._hwnd)
        user32.TrackPopupMenu(hmenu, TPM_RIGHTBUTTON | TPM_BOTTOMALIGN,
                              pt.x, pt.y, 0, self._hwnd, None)
        user32.DestroyMenu(hmenu)

    # ── WndProc + init plumbing ──────────────────────────────────────
    def _wnd_proc_impl(self, hwnd, msg, wparam, lparam):
        try:
            if msg == WM_USER_TRAY:
                evt = lparam & 0xFFFF
                if evt == WM_RBUTTONUP:
                    self._show_menu()
                elif evt in (WM_LBUTTONDBLCLK, WM_LBUTTONUP):
                    self._show_status()
                return 0
            if msg == WM_COMMAND:
                cmd = wparam & 0xFFFF
                if cmd == ID_SHOW:    self._show_status()
                elif cmd == ID_LOG:   self._open_log()
                elif cmd == ID_PAUSE: self._toggle_pause()
                elif cmd == ID_STOP:  self._stop()
                return 0
            if msg == WM_DESTROY:
                user32.PostQuitMessage(0)
                return 0
        except Exception:
            pass
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    def _load_hicon(self):
        if self._hicon:
            return self._hicon
        if os.path.exists(self.icon_path):
            self._hicon = user32.LoadImageW(
                None, self.icon_path, IMAGE_ICON, 0, 0,
                LR_LOADFROMFILE | LR_DEFAULTSIZE | LR_SHARED)
        if not self._hicon:
            self._hicon = user32.LoadIconW(None, IDI_APPLICATION)
        return self._hicon

    def _register_class(self):
        self._hinst = kernel32.GetModuleHandleW(None)
        self._wndproc = WNDPROC(self._wnd_proc_impl)
        wc = WNDCLASSEXW()
        wc.cbSize = ctypes.sizeof(WNDCLASSEXW)
        wc.lpfnWndProc = self._wndproc
        wc.hInstance = self._hinst
        wc.hIcon = self._load_hicon()
        wc.hCursor = user32.LoadCursorW(None, IDC_ARROW)
        wc.hbrBackground = 0
        wc.lpszClassName = "IQC_RPA_TRAY"
        wc.hIconSm = wc.hIcon
        user32.RegisterClassExW(ctypes.byref(wc))
        return "IQC_RPA_TRAY"

    def _create_window(self, cls_name):
        self._hwnd = user32.CreateWindowExW(
            0, cls_name, self.title, WS_OVERLAPPED,
            0, 0, 0, 0, None, None, self._hinst, None)

    def _add_tray_icon(self):
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self._hwnd
        nid.uID = 1
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP
        nid.uCallbackMessage = WM_USER_TRAY
        nid.hIcon = self._load_hicon()
        nid.szTip = self.title[:127]
        shell32.Shell_NotifyIconW(NIM_ADD, ctypes.byref(nid))
        self._nid = nid

    def run(self):
        # Status window lives on its own thread (tkinter mainloop)
        threading.Thread(target=self._tk_thread, daemon=True).start()
        self._tk_ready.wait(timeout=5)
        cls = self._register_class()
        self._create_window(cls)
        self._add_tray_icon()
        msg = MSG()
        while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            user32.TranslateMessage(ctypes.byref(msg))
            user32.DispatchMessageW(ctypes.byref(msg))
