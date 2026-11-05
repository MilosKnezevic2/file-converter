"""Zajednički delovi interfejsa: boje, fontovi, skaliranje, dugmad i podešavanja.

Fontove i faktor skaliranja postavlja setup_display() tek kad Tk postoji, pa ih
ostali moduli čitaju kao ui_common.FONT / ui_common.S u trenutku crtanja
(ne `from ui_common import FONT`, jer bi to bila stara vrednost).
"""

from __future__ import annotations

import json
import os
import tkinter as tk
from pathlib import Path

SETTINGS_FILE = Path(os.environ.get("APPDATA", Path.home())) / "Konverter" / "podesavanja.json"

C = {
    "bg": "#F4F6FA",
    "card": "#FFFFFF",
    "border": "#DDE2EC",
    "text": "#1E2430",
    "muted": "#6B7385",
    "accent": "#3157D5",
    "accent_hover": "#2647B8",
    "accent_soft": "#EAF0FF",
    "ok": "#1E8E4E",
    "err": "#C62F2F",
    "work": "#3157D5",
}
FONT = "Segoe UI"         # pravi izbor se pravi u setup_display() kad Tk već postoji
FONT_TITLE = "Segoe UI"
ICON_FONT = None
S = 1.0                   # faktor skaliranja ekrana (1.5 na 150%)


def px(n: float) -> int:
    return int(round(n * S))


def setup_display(root: tk.Tk):
    """Na nekim Windows 11 računarima postoji samo „Segoe UI Variable“, a Tk bi tada
    tiho uzeo rukopisni font. Zato biramo font koji stvarno postoji."""
    global FONT, FONT_TITLE, ICON_FONT, S
    import tkinter.font as tkfont

    families = set(tkfont.families(root))
    FONT = next((f for f in ("Segoe UI", "Segoe UI Variable Text", "Arial") if f in families), "TkDefaultFont")
    FONT_TITLE = next((f for f in ("Segoe UI Semibold", "Segoe UI Variable Display Semib",
                                   "Segoe UI Variable Display") if f in families), FONT)
    ICON_FONT = next((f for f in ("Segoe Fluent Icons", "Segoe MDL2 Assets") if f in families), None)
    S = max(1.0, root.winfo_fpixels("1i") / 96)
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        tkfont.nametofont(name).configure(family=FONT)


def load_settings() -> dict:
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(data: dict):
    try:
        SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


class FlatButton(tk.Label):
    def __init__(self, master, text, command, primary=False, **kw):
        self.primary = primary
        self.command = command
        self.enabled = True
        super().__init__(master, text=text, cursor="hand2", padx=px(18), pady=px(8),
                         font=(FONT, 10, "bold" if primary else "normal"), **kw)
        self._paint(False)
        self.bind("<Enter>", lambda e: self._paint(True))
        self.bind("<Leave>", lambda e: self._paint(False))
        self.bind("<Button-1>", lambda e: self.enabled and self.command())

    def _paint(self, hover):
        if not self.enabled:
            self.configure(bg="#C9CFDB" if self.primary else C["card"], fg="#FFFFFF" if self.primary else "#A8AFBD",
                           highlightthickness=0 if self.primary else 1, highlightbackground=C["border"])
        elif self.primary:
            self.configure(bg=C["accent_hover"] if hover else C["accent"], fg="#FFFFFF", highlightthickness=0)
        else:
            self.configure(bg=C["accent_soft"] if hover else C["card"], fg=C["text"],
                           highlightthickness=1, highlightbackground=C["border"])

    def set_enabled(self, on: bool):
        self.enabled = on
        self.configure(cursor="hand2" if on else "arrow")
        self._paint(False)

    def set_text(self, text):
        self.configure(text=text)


class Segmented(tk.Frame):
    def __init__(self, master, options: list[tuple[str, str]], value: str, on_change):
        super().__init__(master, bg=C["border"], padx=1, pady=1)
        self.value = value
        self.on_change = on_change
        self.labels: dict[str, tk.Label] = {}
        for key, text in options:
            lbl = tk.Label(self, text=text, font=(FONT, 10), padx=px(16), pady=px(6), cursor="hand2")
            lbl.pack(side="left", padx=(0, 1))
            lbl.bind("<Button-1>", lambda e, k=key: self.select(k))
            self.labels[key] = lbl
        self._paint()

    def select(self, key):
        if key != self.value:
            self.value = key
            self._paint()
            self.on_change(key)

    def _paint(self):
        for key, lbl in self.labels.items():
            on = key == self.value
            lbl.configure(bg=C["accent"] if on else C["card"], fg="#FFFFFF" if on else C["text"],
                          font=(FONT, 10, "bold" if on else "normal"))
