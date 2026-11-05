"""Interfejs ažuriranja: dijalog „Dostupna je nova verzija“, provera pri pokretanju i sekcija u podešavanjima.

    import update_ui
    update_ui.start_auto_check(root, quit_app=app._on_close, can_install=app_busy_message)
    settings_dialog.register_section(t("Ažuriranje"), update_ui.section_factory(app._on_close, ...))
    update_ui.check_now(root, quit_app=...)           # npr. iz menija „Pomoć > Proveri ažuriranja“

can_install() -> str | None: poruka zašto instalacija sada ne može (npr. konverzija u toku) ili None.
Mreža radi u pozadinskom thread-u; rezultati stižu u glavni thread preko queue + after().
"""

from __future__ import annotations

import queue
import threading
import time
import tkinter as tk
from tkinter import ttk

import ui_common as ui
import updater
from applog import log
from i18n import t
from ui_common import C, FlatButton, px
from version import __version__

POLL_MS = 100


def _place(win: tk.Toplevel, parent):
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    if parent is not None and parent.winfo_viewable():
        win.transient(parent.winfo_toplevel())
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
    else:
        x, y = (win.winfo_screenwidth() - w) // 2, (win.winfo_screenheight() - h) // 3
    win.geometry(f"+{max(0, x)}+{max(0, y)}")
    win.deiconify()
    win.lift()


def _label(parent, text, bold=False, muted=False, size=10, **kw):
    return tk.Label(parent, text=text, font=(ui.FONT, 9 if muted else size, "bold" if bold else "normal"),
                    bg=parent.cget("bg"), fg=C["muted"] if muted else C["text"], anchor="w", justify="left", **kw)


def _size(n: int) -> str:
    return f"{n / 1048576:.1f} MB" if n >= 1048576 else f"{max(1, n // 1024)} KB"


def run_in_thread(widget: tk.Misc, fn, on_done):
    """fn() u pozadini; on_done(rezultat, greška) u glavnom thread-u (ako widget još postoji)."""
    q: queue.Queue = queue.Queue()

    def work():
        try:
            q.put((fn(), None))
        except Exception as e:  # noqa: BLE001 — prosleđuje se glavnom thread-u
            q.put((None, e))

    def poll():
        try:
            res, err = q.get_nowait()
        except queue.Empty:
            if widget.winfo_exists():
                widget.after(POLL_MS, poll)
            return
        if widget.winfo_exists():
            on_done(res, err)

    threading.Thread(target=work, daemon=True, name="azuriranje").start()
    widget.after(POLL_MS, poll)


class ProgressBar(tk.Canvas):
    def __init__(self, master, width=None, height=None):
        super().__init__(master, width=width or px(380), height=height or px(8), bg=master.cget("bg"),
                         highlightthickness=0, bd=0)
        self.value: float | None = 0.0
        self._phase = 0
        self.bind("<Configure>", lambda e: self._draw())

    def set(self, value: float | None):
        """0–1, ili None za neodređen napredak (pomera se traka)."""
        self.value = value
        if value is None:
            self._phase = (self._phase + 1) % 40
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = max(self.winfo_width(), int(self.cget("width"))), int(self.cget("height"))
        self.create_rectangle(0, 0, w, h, fill=C["border"], width=0)
        if self.value is None:
            seg = w // 4
            x = (self._phase / 40) * (w + seg) - seg
            self.create_rectangle(max(0, x), 0, min(w, x + seg), h, fill=C["accent"], width=0)
        elif self.value > 0:
            self.create_rectangle(0, 0, int(w * min(1.0, self.value)), h, fill=C["accent"], width=0)


class UpdateDialog(tk.Toplevel):
    """„Dostupna je nova verzija X“. result: 'install' | 'later' | 'skip' | None."""

    def __init__(self, parent, info: updater.UpdateInfo, quit_app=None, can_install=None, installer=None):
        super().__init__(parent, bg=C["bg"])
        self.withdraw()
        self.title(t("Ažuriranje"))
        self.resizable(False, False)
        self.info = info
        self.quit_app = quit_app
        self.can_install = can_install
        self.installer = installer or updater.install
        self.result: str | None = None
        self.cancel = threading.Event()
        self.events: queue.Queue = queue.Queue()
        self.downloading = False
        self.protocol("WM_DELETE_WINDOW", self.later)

        wrap = tk.Frame(self, bg=C["bg"], padx=px(22), pady=px(18))
        wrap.pack(fill="both", expand=True)
        tk.Label(wrap, text=t("Dostupna je nova verzija {v}", v=info.version), font=(ui.FONT_TITLE, 15),
                 bg=C["bg"], fg=C["text"], anchor="w").pack(fill="x")
        sub = t("Trenutna verzija: {v}", v=info.current)
        if info.mandatory:
            sub += " · " + t("Ovo ažuriranje je obavezno.")
        _label(wrap, sub, muted=True).pack(fill="x", pady=(px(2), 0))

        card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True, pady=(px(12), 0))
        _label(card, t("Šta je novo"), bold=True).pack(fill="x", padx=px(14), pady=(px(10), 0))
        notes = info.notes or t("Nema beleški uz ovo izdanje.")
        lines = sum(max(1, len(ln) // 60 + 1) for ln in notes.splitlines() or [""])
        box = tk.Frame(card, bg=C["card"])
        box.pack(fill="both", expand=True, padx=px(14), pady=(px(4), px(12)))
        self.notes = tk.Text(box, font=(ui.FONT, 10), wrap="word", relief="flat", bd=0, bg=C["card"],
                             fg=C["text"] if info.notes else C["muted"], width=56, height=min(12, max(3, lines)),
                             highlightthickness=0, cursor="arrow", padx=0, pady=0)
        self.notes.insert("1.0", notes)
        self.notes.configure(state="disabled")
        if lines > 12:
            sb = ttk.Scrollbar(box, orient="vertical", command=self.notes.yview)
            sb.pack(side="right", fill="y")
            self.notes.configure(yscrollcommand=sb.set)
        self.notes.pack(side="left", fill="both", expand=True)

        self.progress_row = tk.Frame(wrap, bg=C["bg"])
        self.bar = ProgressBar(self.progress_row)
        self.bar.pack(fill="x")
        self.status = _label(self.progress_row, "", muted=True)
        self.status.pack(fill="x", pady=(px(4), 0))
        self.error = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], anchor="w",
                              justify="left", wraplength=px(480))
        self.error.pack(fill="x", pady=(px(8), 0))

        btns = tk.Frame(wrap, bg=C["bg"])
        btns.pack(fill="x", pady=(px(4), 0))
        self.btn_install = FlatButton(btns, t("Preuzmi i instaliraj"), self.start, primary=True)
        self.btn_install.pack(side="right")
        self.btn_later = FlatButton(btns, t("Kasnije"), self.later)
        self.btn_later.pack(side="right", padx=(0, px(8)))
        self.btn_skip = None
        if not info.mandatory:
            self.btn_skip = FlatButton(btns, t("Preskoči ovu verziju"), self.skip)
            self.btn_skip.pack(side="left")
        self._btns = btns
        self.bind("<Escape>", lambda e: self.later())
        self.after_idle(lambda: self.winfo_exists() and _place(self, parent))

    # ---------------------------------------------------------------- dugmad

    def later(self):
        if self.downloading:
            self.cancel.set()
            self.status.configure(text=t("Otkazujem…"))
            return
        self.result = self.result or "later"
        self.destroy()

    def skip(self):
        if self.downloading:
            return
        updater.skip_version(self.info.version)
        self.result = "skip"
        self.destroy()

    def start(self):
        if self.downloading:
            return
        msg = self.can_install() if self.can_install else None
        if msg:
            self.error.configure(text=msg)
            return
        self.error.configure(text="")
        self.downloading = True
        self.cancel.clear()
        self.btn_install.set_enabled(False)
        self.btn_later.set_text(t("Otkaži"))
        if self.btn_skip:
            self.btn_skip.set_enabled(False)
        self.progress_row.pack(fill="x", pady=(px(12), 0), before=self.error)
        self.bar.set(0)
        self.status.configure(text=t("Preuzimam…"))
        threading.Thread(target=self._download, daemon=True, name="azuriranje-preuzimanje").start()
        self.after(POLL_MS, self._poll)

    # ---------------------------------------------------------------- preuzimanje

    def _download(self):
        last = [0.0]

        def progress(done, total):
            now = time.monotonic()
            if now - last[0] >= 0.1 or (total and done >= total):
                last[0] = now
                self.events.put(("progress", done, total))

        try:
            path = updater.download(self.info, progress, self.cancel)
            self.events.put(("done", path))
        except updater.UpdateCancelled:
            self.events.put(("cancelled",))
        except updater.UpdateError as e:
            self.events.put(("error", str(e)))
        except Exception as e:  # noqa: BLE001
            log.exception("Preuzimanje ažuriranja")
            self.events.put(("error", t("Preuzimanje nije uspelo: {err}", err=e)))

    def _poll(self):
        if not self.winfo_exists():
            return
        ev = None
        try:
            while True:
                ev = self.events.get_nowait()
                if ev[0] != "progress":
                    break
                self._show_progress(*ev[1:])
                ev = None
        except queue.Empty:
            pass
        if ev is None:
            if self.downloading and self.bar.value is None:
                self.bar.set(None)
            self.after(POLL_MS, self._poll)
            return
        self.downloading = False
        if ev[0] == "done":
            self._install(ev[1])
        else:
            self._reset(t("Preuzimanje je otkazano.") if ev[0] == "cancelled" else ev[1], ev[0] == "error")

    def _show_progress(self, done, total):
        if total:
            self.bar.set(done / total)
            self.status.configure(text=t("Preuzeto {a} od {b}", a=_size(done), b=_size(total)))
        else:
            self.bar.set(None)
            self.status.configure(text=t("Preuzeto {a}", a=_size(done)))

    def _reset(self, message: str, is_error: bool):
        self.btn_install.set_enabled(True)
        self.btn_install.set_text(t("Pokušaj ponovo") if is_error else t("Preuzmi i instaliraj"))
        self.btn_later.set_text(t("Kasnije"))
        if self.btn_skip:
            self.btn_skip.set_enabled(True)
        self.progress_row.pack_forget()
        self.error.configure(text=message, fg=C["err"] if is_error else C["muted"])

    def _install(self, path):
        msg = self.can_install() if self.can_install else None   # možda je u međuvremenu pokrenuta konverzija
        if msg:
            self._reset(msg, True)
            return
        self.bar.set(1)
        self.status.configure(text=t("Pokrećem instalaciju… Aplikacija će se zatvoriti i ponovo otvoriti."))
        self.update_idletasks()
        self.result = "install"
        try:
            self.installer(path, sha256=self.info.sha256, quit_app=self._quit)
        except updater.UpdateError as e:
            self.result = None
            self._reset(str(e), True)

    def _quit(self):
        if self.winfo_exists():
            self.destroy()
        if self.quit_app:
            self.quit_app()

    def run(self) -> str | None:
        prev = self.grab_current()   # npr. otvoren iz modalnog dijaloga „Podešavanja“
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_force()
        try:
            self.wait_window()
            if prev is not None and prev.winfo_exists():
                prev.grab_set()
        except tk.TclError:
            pass   # instalacija ažuriranja je upravo zatvorila aplikaciju (root više ne postoji)
        return self.result


def show_update(parent, info: updater.UpdateInfo, quit_app=None, can_install=None) -> str | None:
    return UpdateDialog(parent, info, quit_app, can_install).run()


def report_failed_install(root: tk.Misc) -> bool:
    """Pri pokretanju: ako poslednja instalacija ažuriranja nije uspela (setup je vratio i
    ponovo pokrenuo staru verziju), korisnik to vidi jednom, sa razlogom."""
    res = updater.last_install_result()
    if not res or res[0] != "GREŠKA":
        return False
    updater.mark_install_result_seen()
    from tkinter import messagebox

    messagebox.showwarning(t("Ažuriranje nije uspelo"),
                           t("Nova verzija nije instalirana; prethodna radi kao i ranije.\n\n{err}", err=res[1]),
                           parent=root)
    return True


def start_auto_check(root: tk.Misc, quit_app=None, can_install=None, delay_ms: int = 4000):
    """Pri pokretanju: ako je uključeno i prošao je dan, proveri u pozadini i ponudi dijalog."""
    if not updater.should_auto_check():
        return

    def go():
        def done(info, err):
            if err:
                log.info("Automatska provera ažuriranja: %s", err)
            elif info and root.winfo_exists():
                show_update(root, info, quit_app, can_install)

        def work():
            updater.cleanup_downloads()
            return updater.auto_check()

        run_in_thread(root, work, done)

    root.after(delay_ms, go)


def check_now(parent, quit_app=None, can_install=None, url: str | None = None, on_result=None):
    """Ručna provera. on_result(info|None, poruka) za prikaz statusa; bez nje se ishod prikazuje porukom."""
    def done(info, err):
        if err:
            text = str(err)
        elif info:
            text = t("Dostupna je verzija {v}.", v=info.version)
        else:
            text = t("Imaš najnoviju verziju ({v}).", v=__version__)
        if on_result:
            on_result(info, text, err is not None)
        elif not info:
            from tkinter import messagebox
            (messagebox.showwarning if err else messagebox.showinfo)(t("Ažuriranje"), text, parent=parent)
        if info and parent.winfo_exists():
            show_update(parent, info, quit_app, can_install)

    run_in_thread(parent, lambda: updater.check(url=url, raise_errors=True), done)


# ---------------------------------------------------------------- sekcija u podešavanjima

class UpdateSection(tk.Frame):
    def __init__(self, master, settings: dict, quit_app=None, can_install=None):
        super().__init__(master, bg=C["card"])
        self.quit_app, self.can_install = quit_app, can_install
        self.checking = False
        _label(self, t("Trenutna verzija: {v}", v=__version__), muted=True).pack(fill="x")

        _label(self, t("Adresa za proveru (manifest)"), bold=True).pack(fill="x", pady=(px(14), 0))
        box = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"],
                       highlightcolor=C["accent"])
        box.pack(fill="x", pady=(px(6), 0))
        self.var_url = tk.StringVar(value=updater.configured_url(settings))
        self.entry = tk.Entry(box, textvariable=self.var_url, font=(ui.FONT, 10), relief="flat", bg=C["card"],
                              fg=C["text"], insertbackground=C["text"], width=44)
        self.entry.pack(fill="x", padx=px(10), pady=px(6))
        self.entry.bind("<FocusIn>", lambda e: box.configure(highlightbackground=C["accent"]))
        self.entry.bind("<FocusOut>", lambda e: box.configure(highlightbackground=C["border"]))
        _label(self, t("Prazno = ažuriranje je isključeno. Dozvoljene su samo https adrese."),
               muted=True, wraplength=px(400)).pack(fill="x", pady=(px(4), 0))

        self.var_auto = tk.BooleanVar(value=updater.auto_enabled(settings))
        tk.Checkbutton(self, text=t("Proveri automatski pri pokretanju (najviše jednom dnevno)"),
                       variable=self.var_auto, font=(ui.FONT, 10), bg=C["card"], fg=C["text"],
                       activebackground=C["card"], selectcolor=C["card"], cursor="hand2",
                       anchor="w").pack(fill="x", pady=(px(12), 0))
        last = settings.get(updater.KEY_LAST)
        if last:
            try:
                when = time.strftime("%d.%m.%Y. %H:%M", time.localtime(float(last)))
                _label(self, t("Poslednja automatska provera: {when}", when=when), muted=True).pack(
                    fill="x", padx=(px(24), 0))
            except (TypeError, ValueError, OSError):
                pass

        row = tk.Frame(self, bg=C["card"])
        row.pack(fill="x", pady=(px(16), 0))
        self.btn_check = FlatButton(row, t("Proveri sada"), self.check_now)
        self.btn_check.pack(side="left")
        self.status = _label(row, "", muted=True, wraplength=px(260))
        self.status.pack(side="left", fill="x", expand=True, padx=(px(12), 0))

    def validate(self) -> str | None:
        url = self.var_url.get().strip()
        if not url:
            return None
        try:
            updater.check_url(url)
        except updater.UpdateError as e:
            return t("Ažuriranje: {err}", err=e)
        return None

    def collect(self, settings: dict):
        settings[updater.KEY_URL] = self.var_url.get().strip()
        settings[updater.KEY_AUTO] = bool(self.var_auto.get())

    def check_now(self):
        if self.checking:
            return
        url = self.var_url.get().strip()
        if not url:
            self._show(t("Prvo upiši adresu za proveru."), True)
            return
        err = self.validate()
        if err:
            self._show(err, True)
            return
        self.checking = True
        self.btn_check.set_enabled(False)
        self._show(t("Proveravam…"), False)

        def done(info, text, is_error):
            self.checking = False
            if self.winfo_exists():
                self.btn_check.set_enabled(True)
                self._show(text, is_error)

        check_now(self, self.quit_app, self.can_install, url=url, on_result=done)

    def _show(self, text, is_error):
        self.status.configure(text=text, fg=C["err"] if is_error else C["muted"])


def section_factory(quit_app=None, can_install=None):
    """Za settings_dialog.register_section(t("Ažuriranje"), section_factory(app._on_close, …))."""
    return lambda master, settings: UpdateSection(master, settings, quit_app, can_install)
