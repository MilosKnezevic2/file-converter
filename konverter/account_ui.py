"""Prozor za prijavu e-mailom (pre glavnog prozora) i stavka „Nalog“ u podešavanjima.

    ok = account_ui.sign_in(root)        # False: korisnik je odustao -> aplikacija se zatvara
"""

from __future__ import annotations

import threading
import tkinter as tk
import webbrowser

import account
import ui_common as ui
from i18n import t
from ui_common import C, FlatButton, px

_MAIL_ICON = ""  # Mail u Segoe Fluent Icons / MDL2 Assets


class SignInDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent, bg=C["bg"])
        self.ok = False
        self.busy = False
        self.withdraw()
        self.title(t("Prijava — File Converter"))
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self._quit)

        wrap = tk.Frame(self, bg=C["bg"], padx=px(24), pady=px(20))
        wrap.pack(fill="both", expand=True)
        head = tk.Frame(wrap, bg=C["bg"])
        head.pack(fill="x")
        if ui.ICON_FONT:
            tk.Label(head, text=_MAIL_ICON, font=(ui.ICON_FONT, 18), bg=C["bg"], fg=C["accent"]).pack(
                side="left", anchor="n", padx=(0, px(12)), pady=(px(2), 0))
        text = tk.Frame(head, bg=C["bg"])
        text.pack(side="left", fill="x", expand=True)
        tk.Label(text, text=t("Dobro došao u File Converter"), font=(ui.FONT_TITLE, 14), bg=C["bg"],
                 fg=C["text"], anchor="w").pack(fill="x")
        tk.Label(text, text=t("Za korišćenje aplikacije upiši svoje ime i e-mail adresu. Čuvaju se samo da bi "
                              "autor znao ko koristi aplikaciju; ne dele se i ne koriste za reklame."),
                 font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"], anchor="w", justify="left",
                 wraplength=px(380)).pack(fill="x", pady=(px(4), 0))

        self.name_var = tk.StringVar(value=account.name())
        self.name_entry = self._field(wrap, t("Ime i prezime"), self.name_var)
        self.var = tk.StringVar(value=account.email())
        self.entry = self._field(wrap, t("E-mail adresa"), self.var)

        self.agree = tk.BooleanVar(value=False)
        row = tk.Frame(wrap, bg=C["bg"])
        row.pack(fill="x", pady=(px(10), 0))
        tk.Checkbutton(row, text=t("Slažem se da se moj e-mail čuva kako je opisano u"), variable=self.agree,
                       font=(ui.FONT, 9), bg=C["bg"], fg=C["text"], activebackground=C["bg"],
                       selectcolor=C["card"], cursor="hand2", anchor="w").pack(side="left")
        link = tk.Label(row, text=t("obaveštenju o privatnosti"), font=(ui.FONT, 9, "underline"), bg=C["bg"],
                        fg=C["accent"], cursor="hand2")
        link.pack(side="left")
        link.bind("<Button-1>", lambda e=None: webbrowser.open(account.PRIVACY_URL))

        self.error = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], anchor="w",
                              justify="left", wraplength=px(390))
        self.error.pack(fill="x", pady=(px(8), 0))

        btns = tk.Frame(wrap, bg=C["bg"])
        btns.pack(fill="x", pady=(px(12), 0))
        self.btn_ok = FlatButton(btns, t("Nastavi"), self._ok, primary=True)
        self.btn_ok.pack(side="right")
        self.btn_quit = FlatButton(btns, t("Izađi"), self._quit)
        self.btn_quit.pack(side="right", padx=(0, px(8)))

        self.bind("<Return>", lambda e=None: self._ok())
        self.bind("<KP_Enter>", lambda e=None: self._ok())
        self.bind("<Escape>", lambda e=None: self._quit())
        self._place()

    @staticmethod
    def _field(wrap, label: str, var) -> tk.Entry:
        tk.Label(wrap, text=label, font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"],
                 anchor="w").pack(fill="x", pady=(px(14), 0))
        box = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"],
                       highlightcolor=C["accent"])
        box.pack(fill="x", pady=(px(4), 0))
        entry = tk.Entry(box, textvariable=var, font=(ui.FONT, 11), relief="flat", bg=C["card"],
                         fg=C["text"], insertbackground=C["text"], width=36)
        entry.pack(fill="x", padx=px(10), pady=px(7))
        entry.bind("<FocusIn>", lambda e=None: box.configure(highlightbackground=C["accent"]))
        entry.bind("<FocusOut>", lambda e=None: box.configure(highlightbackground=C["border"]))
        return entry

    def _place(self):
        self.update_idletasks()
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        x, y = (self.winfo_screenwidth() - w) // 2, (self.winfo_screenheight() - h) // 3
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)
        self.after(300, lambda: self.winfo_exists() and self.attributes("-topmost", False))

    def _ok(self):
        if self.busy:
            return
        full_name, address = self.name_var.get(), self.var.get()
        if not account.valid_name(full_name):
            self._fail(t("Upiši svoje ime i prezime."), self.name_entry)
            return
        if not account.valid_email(address):
            self._fail(t("Upiši ispravnu e-mail adresu (npr. ime@primer.com)."))
            return
        if not self.agree.get():
            self._fail(t("Za nastavak potvrdi saglasnost sa obaveštenjem o privatnosti."))
            return
        self.busy = True
        self.error.configure(text=t("Prijavljujem…"), fg=C["muted"])
        self.btn_ok.set_enabled(False)
        result: dict = {}

        def work():
            try:
                account.register(full_name, address)
            except account.AccountError as e:
                result["error"] = str(e)
            except Exception as e:  # neočekivano: poruka, a ne pad aplikacije
                result["error"] = t("Prijava nije uspela: {e}", e=e)

        th = threading.Thread(target=work, name="prijava", daemon=True)
        th.start()

        def check():
            if th.is_alive():
                self.after(150, check)
                return
            self.busy = False
            self.btn_ok.set_enabled(True)
            if "error" in result:
                self._fail(result["error"])
            else:
                self.ok = True
                self.after_idle(self.destroy)

        check()

    def _fail(self, message: str, field=None):
        self.error.configure(text=message, fg=C["err"])
        (field or self.entry).focus_set()

    def _quit(self):
        if not self.busy:
            self.ok = False
            self.after_idle(self.destroy)

    def run(self) -> bool:
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_force()
        (self.entry if self.name_var.get() else self.name_entry).focus_set()
        self.wait_window()
        return self.ok


def sign_in(root) -> bool:
    """Modalna prijava; True kada je e-mail uspešno upisan."""
    return SignInDialog(root).run()


class AccountSection(tk.Frame):
    """Podešavanja → Nalog: ko je prijavljen i brisanje podataka (GDPR: pravo na brisanje)."""

    def __init__(self, master, settings: dict, quit_app=None):
        super().__init__(master, bg=C["card"])
        self.quit_app = quit_app
        who = account.name(settings)
        address = (f"{who} <{account.email(settings)}>" if who else account.email(settings)) \
            if account.email(settings) else t("(nije prijavljen)")
        tk.Label(self, text=t("Prijavljen"), font=(ui.FONT, 10, "bold"), bg=C["card"], fg=C["text"],
                 anchor="w").pack(fill="x")
        tk.Label(self, text=address, font=(ui.FONT, 10), bg=C["card"], fg=C["text"], anchor="w").pack(
            fill="x", pady=(px(2), 0))
        tk.Label(self, text=t("Ime, e-mail, nasumični broj instalacije, verzija aplikacije, vrsta procesora i "
                              "jezik čuvaju se u autorovoj tabeli korisnika, uz datum prijave i poslednjeg "
                              "korišćenja."),
                 font=(ui.FONT, 9), bg=C["card"], fg=C["muted"], anchor="w", justify="left",
                 wraplength=px(400)).pack(fill="x", pady=(px(8), 0))
        link = tk.Label(self, text=t("Obaveštenje o privatnosti"), font=(ui.FONT, 9, "underline"), bg=C["card"],
                        fg=C["accent"], cursor="hand2", anchor="w")
        link.pack(fill="x", pady=(px(4), 0))
        link.bind("<Button-1>", lambda e=None: webbrowser.open(account.PRIVACY_URL))
        row = tk.Frame(self, bg=C["card"])
        row.pack(fill="x", pady=(px(14), 0))
        self.btn = FlatButton(row, t("Obriši moje podatke"), self._delete)
        self.btn.pack(side="left")
        if not account.email(settings):
            self.btn.set_enabled(False)
        self.status = tk.Label(self, text="", font=(ui.FONT, 9), bg=C["card"], fg=C["muted"], anchor="w",
                               justify="left", wraplength=px(400))
        self.status.pack(fill="x", pady=(px(6), 0))

    def _delete(self):
        from tkinter import messagebox

        if not messagebox.askyesno(
                t("Obriši moje podatke"),
                t("Tvoje ime, e-mail i podaci ove instalacije biće obrisani iz tabele korisnika. Aplikacija se "
                  "zatim zatvara; sledeći put ćeš morati ponovo da se prijaviš. Nastavi?"), parent=self):
            return
        self.btn.set_enabled(False)
        self.status.configure(text=t("Brišem…"), fg=C["muted"])
        result: dict = {}

        def work():
            try:
                account.delete_my_data()
            except account.AccountError as e:
                result["error"] = str(e)
            except Exception as e:
                result["error"] = t("Brisanje nije uspelo: {e}", e=e)

        th = threading.Thread(target=work, name="prijava-brisanje", daemon=True)
        th.start()

        def check():
            if th.is_alive():
                self.after(150, check)
                return
            if "error" in result:
                self.btn.set_enabled(True)
                self.status.configure(text=result["error"], fg=C["err"])
                return
            messagebox.showinfo(t("Obriši moje podatke"), t("Tvoji podaci su obrisani. Aplikacija se sada zatvara."),
                                parent=self)
            if self.quit_app:
                self.winfo_toplevel().after_idle(self.quit_app)

        check()


def section_factory(quit_app=None):
    """Za settings_dialog.register_section(t("Nalog"), account_ui.section_factory(app.quit_app))."""
    return lambda master, settings: AccountSection(master, settings, quit_app)
