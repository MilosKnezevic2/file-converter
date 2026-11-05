"""Mali prozor instalera/deinstalera u stilu aplikacije (ui_common): naslov, sadržaj, dugmad dole."""

from __future__ import annotations

import ctypes
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import ttk

import ui_common as ui
from ui_common import C, FlatButton, px, setup_display


def resource(name: str) -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent / "konverter")) / name


class Wizard:
    """Jedan prozor sa stranama. Posao (install/uninstall) radi u pozadinskom thread-u,
    a napredak stiže kroz queue kao i u glavnoj aplikaciji."""

    def __init__(self, title: str):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
        self.root = root = tk.Tk()
        setup_display(root)
        icon = resource("ikona.ico")
        if icon.exists():
            try:
                root.iconbitmap(default=str(icon))
            except tk.TclError:
                pass
        root.title(title)
        root.configure(bg=C["bg"])
        root.resizable(False, False)
        w, h = px(540), px(380)
        root.geometry(f"{w}x{h}+{(root.winfo_screenwidth() - w) // 2}+{(root.winfo_screenheight() - h) // 2}")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("K.Horizontal.TProgressbar", troughcolor="#E3E7F0", background=C["accent"],
                        bordercolor="#E3E7F0", lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(6))
        self.events: queue.Queue = queue.Queue()
        self.busy = False
        self.page: tk.Frame | None = None
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---- strane

    def new_page(self, title: str, subtitle: str = "") -> tk.Frame:
        if self.page is not None:
            self.page.destroy()
        self.page = page = tk.Frame(self.root, bg=C["bg"], padx=px(28), pady=px(22))
        page.pack(fill="both", expand=True)
        tk.Label(page, text=title, font=(ui.FONT_TITLE, 17), bg=C["bg"], fg=C["text"]).pack(anchor="w")
        if subtitle:
            tk.Label(page, text=subtitle, font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"]).pack(anchor="w",
                                                                                           pady=(px(2), 0))
        self.buttons = tk.Frame(page, bg=C["bg"])
        self.buttons.pack(fill="x", side="bottom")
        self.body = tk.Frame(page, bg=C["bg"])
        self.body.pack(fill="both", expand=True, pady=(px(16), px(10)))
        return self.body

    def text(self, parent, text: str, muted=False, **kw) -> tk.Label:
        lbl = tk.Label(parent, text=text, font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"] if muted else C["text"],
                       justify="left", anchor="w", wraplength=px(480), **kw)
        lbl.pack(fill="x", anchor="w", pady=(0, px(8)))
        return lbl

    def check(self, parent, text: str, var: tk.BooleanVar) -> tk.Checkbutton:
        cb = tk.Checkbutton(parent, text=text, variable=var, font=(ui.FONT, 10), bg=C["bg"], fg=C["text"],
                            activebackground=C["bg"], selectcolor=C["card"], cursor="hand2", anchor="w")
        cb.pack(fill="x", anchor="w", pady=(px(2), px(2)))
        return cb

    def button(self, text: str, command, primary=False) -> FlatButton:
        b = FlatButton(self.buttons, text, command, primary=primary)
        b.pack(side="right", padx=(px(8), 0))
        return b

    def progress_page(self, title: str):
        body = self.new_page(title)
        self.status = tk.Label(body, text="", font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"], anchor="w")
        self.status.pack(fill="x", pady=(px(20), px(8)))
        self.bar = ttk.Progressbar(body, style="K.Horizontal.TProgressbar", mode="determinate", maximum=1.0)
        self.bar.pack(fill="x")

    # ---- pozadinski posao

    def run(self, job, on_done, on_error):
        """job(progress) radi u thread-u; on_done(rezultat) / on_error(poruka) u Tk thread-u."""
        self.busy = True

        def work():
            try:
                res = job(lambda f, s: self.events.put(("p", f, s)))
                self.events.put(("done", res))
            except Exception as e:
                self.events.put(("error", str(e) or e.__class__.__name__))

        threading.Thread(target=work, daemon=True).start()
        self._poll(on_done, on_error)

    def _poll(self, on_done, on_error):
        try:
            while True:
                ev = self.events.get_nowait()
                if ev[0] == "p":
                    self.bar["value"] = ev[1]
                    self.status.configure(text=ev[2])
                else:
                    self.busy = False
                    (on_done if ev[0] == "done" else on_error)(ev[1])
                    return
        except queue.Empty:
            pass
        self.root.after(100, lambda: self._poll(on_done, on_error))

    def on_close(self):
        if not self.busy:
            self.root.destroy()
