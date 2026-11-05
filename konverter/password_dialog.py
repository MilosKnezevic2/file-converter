"""Dijalog za lozinku zaštićenog fajla.

    password, apply_all = ask_password(root, "ugovor.pdf")             # glavni (Tk) thread
    password, apply_all = ask_from_thread(post, "ugovor.pdf", ...)     # pozadinski thread

Tk sme da se dira samo iz glavnog thread-a. Zato pozadinski thread ne otvara
dijalog sam: pošalje PasswordRequest u red događaja aplikacije i čeka na
threading.Event; glavni thread (App._poll, koji se vrti preko root.after) pozove
req.show(root), a to otvori modalni dijalog i po zatvaranju postavi Event.
"""

from __future__ import annotations

import threading
import tkinter as tk

import ui_common as ui
from i18n import t
from ui_common import C, FlatButton, px

_LOCK_ICON = ""  # Lock u Segoe Fluent Icons / MDL2 Assets


class PasswordDialog(tk.Toplevel):
    def __init__(self, parent, filename: str, error: str | None = None, apply_all: bool = False):
        super().__init__(parent, bg=C["bg"])
        self.result: tuple[str | None, bool] = (None, apply_all)
        self.withdraw()
        self.title(t("Fajl je zaštićen lozinkom"))
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self._cancel)

        wrap = tk.Frame(self, bg=C["bg"], padx=px(22), pady=px(18))
        wrap.pack(fill="both", expand=True)
        head = tk.Frame(wrap, bg=C["bg"])
        head.pack(fill="x")
        if ui.ICON_FONT:
            tk.Label(head, text=_LOCK_ICON, font=(ui.ICON_FONT, 16), bg=C["bg"], fg=C["accent"]).pack(
                side="left", anchor="n", padx=(0, px(10)), pady=(px(2), 0))
        text = tk.Frame(head, bg=C["bg"])
        text.pack(side="left", fill="x", expand=True)
        tk.Label(text, text=t("Fajl je zaštićen lozinkom"), font=(ui.FONT_TITLE, 13), bg=C["bg"],
                 fg=C["text"], anchor="w").pack(fill="x")
        if len(filename) > 70:
            filename = filename[:42] + "…" + filename[-26:]
        self.name = tk.Label(text, text=filename, font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"],
                             anchor="w", justify="left", wraplength=px(330))
        self.name.pack(fill="x", pady=(px(4), 0))
        tk.Label(text, text=t("Upiši lozinku da bi fajl mogao da se konvertuje."), font=(ui.FONT, 9),
                 bg=C["bg"], fg=C["muted"], anchor="w").pack(fill="x", pady=(px(2), 0))

        box = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"],
                       highlightcolor=C["accent"])
        box.pack(fill="x", pady=(px(14), 0))
        self.var = tk.StringVar()
        self.entry = tk.Entry(box, textvariable=self.var, show="•", font=(ui.FONT, 11), relief="flat",
                              bg=C["card"], fg=C["text"], insertbackground=C["text"], width=34)
        self.entry.pack(fill="x", padx=px(10), pady=px(7))
        self.entry.bind("<FocusIn>", lambda e=None: box.configure(highlightbackground=C["accent"]))
        self.entry.bind("<FocusOut>", lambda e=None: box.configure(highlightbackground=C["border"]))

        self.error = tk.Label(wrap, text=error or "", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], anchor="w",
                              justify="left", wraplength=px(380))
        self.error.pack(fill="x", pady=(px(6), 0))

        self.show_var = tk.BooleanVar(value=False)
        self.all_var = tk.BooleanVar(value=apply_all)
        for var, label, cmd in ((self.show_var, t("Prikaži lozinku"), self._toggle_show),
                                (self.all_var, t("Primeni na sve preostale fajlove"), None)):
            tk.Checkbutton(wrap, text=label, variable=var, command=cmd, font=(ui.FONT, 10), bg=C["bg"],
                           fg=C["text"], activebackground=C["bg"], selectcolor=C["card"], cursor="hand2",
                           anchor="w").pack(fill="x", pady=(px(2), 0))

        btns = tk.Frame(wrap, bg=C["bg"])
        btns.pack(fill="x", pady=(px(16), 0))
        self.btn_ok = FlatButton(btns, t("Otvori"), self._ok, primary=True)
        self.btn_ok.pack(side="right")
        self.btn_skip = FlatButton(btns, t("Preskoči fajl"), self._cancel)
        self.btn_skip.pack(side="right", padx=(0, px(8)))

        self.bind("<Return>", lambda e=None: self._ok())
        self.bind("<KP_Enter>", lambda e=None: self._ok())
        self.bind("<Escape>", lambda e=None: self._cancel())
        self._place(parent)

    def _place(self, parent):
        self.update_idletasks()
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        if parent.winfo_viewable():
            self.transient(parent)
            x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        else:
            x, y = (self.winfo_screenwidth() - w) // 2, (self.winfo_screenheight() - h) // 3
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)  # konverzija radi u pozadini, pa prozor ume da ostane iza drugih
        self.after(300, lambda: self.winfo_exists() and self.attributes("-topmost", False))

    def _toggle_show(self):
        self.entry.configure(show="" if self.show_var.get() else "•")

    def _ok(self):
        if not self.var.get():
            self.error.configure(text=t("Upiši lozinku ili klikni „Preskoči fajl“."))
            self.entry.focus_set()
            return
        self._close((self.var.get(), self.all_var.get()))

    def _cancel(self):
        self._close((None, self.all_var.get()))

    def _close(self, result):
        # Zatvaranje tek kad se završi tekući događaj (klik na dugme koje se uništava)
        self.result = result
        self.after_idle(self.destroy)

    def run(self) -> tuple[str | None, bool]:
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_force()
        self.entry.focus_set()
        self.wait_window()
        return self.result


def ask_password(parent, filename: str, error: str | None = None, apply_all: bool = False) -> tuple[str | None, bool]:
    """Modalni dijalog; samo iz glavnog thread-a. Vraća (lozinka ili None ako je
    korisnik odustao, „Primeni na sve preostale fajlove“)."""
    return PasswordDialog(parent, filename, error, apply_all).run()


class PasswordRequest:
    """Zahtev pozadinskog thread-a za lozinkom; odgovara ga glavni thread."""

    def __init__(self, filename: str, error: str | None = None, apply_all: bool = False):
        self.filename, self.error = filename, error
        self.password: str | None = None
        self.apply_all = apply_all
        self._done = threading.Event()

    def show(self, parent):
        """Glavni thread: otvori dijalog i javi odgovor pozadinskom thread-u."""
        try:
            self.password, self.apply_all = ask_password(parent, self.filename, self.error, self.apply_all)
        finally:
            self._done.set()

    def cancel(self):
        self._done.set()

    def wait(self, cancelled=None, step: float = 0.2) -> tuple[str | None, bool]:
        """Pozadinski thread: čekaj odgovor; cancelled() -> True prekida čekanje."""
        while not self._done.wait(step):
            if cancelled and cancelled():
                return None, self.apply_all
        return self.password, self.apply_all


def ask_from_thread(post, filename: str, error: str | None = None, apply_all: bool = False,
                    cancelled=None) -> tuple[str | None, bool]:
    """Iz pozadinskog thread-a: post(("password", req)) stavlja zahtev u red koji
    glavni thread prazni i tamo zove req.show(root)."""
    req = PasswordRequest(filename, error, apply_all)
    post(("password", req))
    return req.wait(cancelled)
