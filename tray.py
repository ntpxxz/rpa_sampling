"""
Tray icon + status window for IQC RPA.

Runs the Windows system tray icon (right-click menu) on the main thread, a
tkinter status window on a worker thread, and accepts friendly status messages
from the RPA polling loop via push(msg).

Menu:
  - Open Status Window   (default — double-click the tray icon too)
  - Open Log File        (opens run.log next to the EXE/script)
  - Pause / Resume       (toggles the shared pause_event)
  - Stop                 (sets stop_event, closes windows, exits tray)
"""
import os
import queue
import subprocess
import threading
import tkinter as tk
from tkinter import scrolledtext
from datetime import datetime

import pystray
from PIL import Image


class TrayApp:
    def __init__(self, title: str, icon_path: str, log_path: str,
                 stop_event: threading.Event, pause_event: threading.Event):
        self.title = title
        self.icon_path = icon_path
        self.log_path = log_path
        self.stop_event = stop_event
        self.pause_event = pause_event
        self._status_queue: queue.Queue[str] = queue.Queue()
        self._icon: pystray.Icon | None = None
        self._tk_root: tk.Tk | None = None
        self._tk_text: scrolledtext.ScrolledText | None = None
        self._tk_ready = threading.Event()

    # ── push a friendly status line (safe from any thread) ─────────────
    def push(self, msg: str):
        stamp = datetime.now().strftime("%H:%M:%S")
        self._status_queue.put(f"[{stamp}] {msg}")

    def notify(self, msg: str, title: str | None = None):
        """Show a Windows balloon notification from the tray icon."""
        if self._icon is None:
            return
        try:
            self._icon.notify(msg, title or self.title)
        except Exception:
            pass

    def _load_icon(self) -> Image.Image:
        if os.path.exists(self.icon_path):
            try:
                return Image.open(self.icon_path)
            except Exception:
                pass
        img = Image.new("RGB", (64, 64), (0, 120, 215))
        return img

    # ── tkinter status window (runs on its own thread) ─────────────────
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
                line = self._status_queue.get_nowait()
                self._append(line)
        except queue.Empty:
            pass
        if self._tk_root:
            self._tk_root.after(200, self._pump_queue)

    def _append(self, line: str):
        self._tk_text.configure(state="normal")
        self._tk_text.insert("end", line + "\n")
        max_lines = 500
        total = int(self._tk_text.index("end-1c").split(".")[0])
        if total > max_lines:
            self._tk_text.delete("1.0", f"{total - max_lines}.0")
        self._tk_text.see("end")
        self._tk_text.configure(state="disabled")

    def _show_status(self, icon=None, item=None):
        if self._tk_root:
            self._tk_root.after(0, lambda: (
                self._tk_root.deiconify(),
                self._tk_root.lift(),
                self._tk_root.focus_force(),
            ))

    def _hide_status(self):
        if self._tk_root:
            self._tk_root.after(0, self._tk_root.withdraw)

    # ── menu actions ───────────────────────────────────────────────────
    def _open_log(self, icon=None, item=None):
        if not os.path.exists(self.log_path):
            self.push(f"log file not found: {self.log_path}")
            return
        try:
            os.startfile(self.log_path)
        except Exception:
            subprocess.Popen(["notepad.exe", self.log_path])

    def _toggle_pause(self, icon=None, item=None):
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.push("▶ RESUMED")
        else:
            self.pause_event.set()
            self.push("⏸ PAUSED (new polls will skip)")
        if self._icon:
            self._icon.update_menu()

    def _stop(self, icon=None, item=None):
        self.push("stopping — bye")
        self.stop_event.set()
        if self._tk_root:
            self._tk_root.after(0, self._tk_root.destroy)
        if self._icon:
            self._icon.stop()

    def _menu(self):
        return pystray.Menu(
            pystray.MenuItem("Open Status Window", self._show_status, default=True),
            pystray.MenuItem("Open Log File", self._open_log),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(
                lambda item: "Resume" if self.pause_event.is_set() else "Pause",
                self._toggle_pause,
            ),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Stop", self._stop),
        )

    def run(self):
        threading.Thread(target=self._tk_thread, daemon=True).start()
        self._tk_ready.wait(timeout=5)
        self._icon = pystray.Icon("iqc_rpa", self._load_icon(),
                                  self.title, menu=self._menu())
        self._icon.run()
