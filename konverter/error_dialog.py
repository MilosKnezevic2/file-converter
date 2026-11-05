"""Dijalog „Došlo je do greške“ i kopiranje detalja greške.

    error_dialog.show_error(root, t("Konverzija nije uspela."), exc=e)
    error_dialog.bind_row_menu(tree, find_item, root, fallback=editor._menu)   # desni klik na red sa greškom

Dijalog ne piše u dnevnik — to radi onaj ko je uhvatio grešku (log.exception) ili
applog.install_excepthooks(). Samo iz glavnog (Tk) thread-a.
"""

from __future__ import annotations

import datetime
import sys
import tkinter as tk
from tkinter import ttk

import applog
import ui_common as ui
from applog import log
from i18n import t
from ui_common import C, FlatButton, px

LOG_TAIL = 50
_ERROR_ICON = ""       # Error u Segoe Fluent Icons / MDL2 Assets


def friendly_message(exc=None) -> str:
    """Kratko objašnjenje za korisnika; tehnički detalji idu u „Detalji“."""
    if isinstance(exc, MemoryError):
        return t("Nema dovoljno memorije. Zatvori druge programe i pokušaj ponovo.")
    if isinstance(exc, PermissionError):
        return t("Pristup fajlu nije dozvoljen. Proveri da fajl nije otvoren u drugom programu "
                 "i da možeš da pišeš u tu fasciklu.")
    if isinstance(exc, FileNotFoundError):
        return t("Fajl ili fascikla ne postoji. Možda je premeštena ili obrisana.")
    if isinstance(exc, OSError) and (exc.errno == 28 or getattr(exc, "winerror", None) == 112):
        return t("Na disku nema dovoljno mesta.")
    return t("Nešto nije u redu u aplikaciji. Greška je zapisana u dnevnik; ako se ponavlja, "
             "kopiraj detalje i pošalji ih autoru.")


def system_info_text(root=None) -> str:
    labels = {"app": t("Aplikacija"), "windows": "Windows", "arch": t("Arhitektura"), "python": "Python",
              "office": "Office", "language": t("Jezik"), "dpi": "DPI"}
    info = applog.system_info(root)
    if not info.get("office"):
        info["office"] = t("nije pronađen")
    return "\n".join(f"{labels.get(k, k)}: {v}" for k, v in info.items())


def build_details(message: str = "", exc=None, trace: str | None = None, root=None,
                  extra: list[tuple[str, str]] | None = None, tail: int = LOG_TAIL) -> str:
    """Tekst za „Detalji“ / clipboard: poruka, traceback, sistem, poslednje linije dnevnika."""
    trace = trace if trace is not None else applog.format_exception(exc)
    parts = [f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}"]
    if message:
        parts.append(t("Poruka: {msg}", msg=message))
    for label, value in extra or ():
        parts.append(f"{label}: {value}")
    if trace:
        parts += ["", "== " + t("Greška") + " ==", trace]
    parts += ["", "== " + t("Sistem") + " ==", system_info_text(root)]
    lines = applog.recent_lines(tail)
    if lines:
        parts += ["", "== " + t("Dnevnik (poslednjih {n} linija)", n=len(lines)) + " ==", *lines]
    return "\n".join(parts)


def copy_to_clipboard(widget, text: str) -> bool:
    """Sistemski clipboard (ostaje i kad se aplikacija zatvori); Tk kao rezerva."""
    try:
        import win32clipboard

        for attempt in range(5):   # drugi program ume nakratko da drži clipboard
            try:
                win32clipboard.OpenClipboard()
                break
            except Exception:
                if attempt == 4:
                    raise
                widget.after(60)
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()
        return True
    except Exception:
        log.info("win32clipboard nije uspeo, koristim Tk clipboard")
    try:
        widget.clipboard_clear()
        widget.clipboard_append(text)
        widget.update()
        return True
    except tk.TclError:
        log.exception("Kopiranje u clipboard nije uspelo")
        return False


def _scroll_styles(widget):
    """K.* klizači kao u glavnom prozoru (theme.py ih prebojava pri promeni teme)."""
    style = ttk.Style(widget)
    if style.theme_use() != "clam":  # glavni prozor već koristi clam
        style.theme_use("clam")
    trough = C.get("trough", "#E3E7F0")
    for orient in ("Vertical", "Horizontal"):
        style.configure(f"K.{orient}.TScrollbar", background=trough, troughcolor=C["card"], bordercolor=C["card"],
                        arrowcolor=C["muted"], lightcolor=trough, darkcolor=trough)


class ErrorDialog(tk.Toplevel):
    def __init__(self, parent, message: str, details: str, title: str | None = None):
        super().__init__(parent, bg=C["bg"])
        self.withdraw()
        self.details = details
        self.title(title or t("Došlo je do greške"))
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        wrap = tk.Frame(self, bg=C["bg"], padx=px(22), pady=px(18))
        wrap.pack(fill="both", expand=True)
        head = tk.Frame(wrap, bg=C["bg"])
        head.pack(fill="x")
        if ui.ICON_FONT:
            tk.Label(head, text=_ERROR_ICON, font=(ui.ICON_FONT, 18), bg=C["bg"], fg=C["err"]).pack(
                side="left", anchor="n", padx=(0, px(12)), pady=(px(2), 0))
        text = tk.Frame(head, bg=C["bg"])
        text.pack(side="left", fill="x", expand=True)
        tk.Label(text, text=title or t("Došlo je do greške"), font=(ui.FONT_TITLE, 13), bg=C["bg"],
                 fg=C["text"], anchor="w").pack(fill="x")
        self.message = tk.Label(text, text=message, font=(ui.FONT, 10), bg=C["bg"], fg=C["text"], anchor="w",
                                justify="left", wraplength=px(400))
        self.message.pack(fill="x", pady=(px(6), 0))

        self.toggle = tk.Label(wrap, text="", font=(ui.FONT, 10), bg=C["bg"], fg=C["accent"], cursor="hand2",
                               anchor="w")
        self.toggle.pack(fill="x", pady=(px(14), 0))
        self.toggle.bind("<Button-1>", lambda e: self.set_expanded(not self.expanded))

        self.box = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        self.text = tk.Text(self.box, width=92, height=16, wrap="none", font=("Consolas", 9), relief="flat",
                            bg=C["card"], fg=C["text"], insertbackground=C["text"], padx=px(8), pady=px(6),
                            highlightthickness=0)
        _scroll_styles(self)
        ys = ttk.Scrollbar(self.box, orient="vertical", command=self.text.yview, style="K.Vertical.TScrollbar")
        xs = ttk.Scrollbar(self.box, orient="horizontal", command=self.text.xview, style="K.Horizontal.TScrollbar")
        self.text.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y")
        xs.pack(side="bottom", fill="x")
        self.text.pack(side="left", fill="both", expand=True)
        self.text.insert("1.0", details)
        self.text.configure(state="disabled")   # samo za čitanje; Ctrl+C i dalje radi

        self.btns = tk.Frame(wrap, bg=C["bg"])
        self.btns.pack(fill="x", pady=(px(16), 0))
        self.btn_close = FlatButton(self.btns, t("Zatvori"), self.destroy, primary=True)
        self.btn_close.pack(side="right")
        self.btn_copy = FlatButton(self.btns, t("Kopiraj detalje"), self.copy)
        self.btn_copy.pack(side="right", padx=(0, px(8)))
        self.btn_folder = FlatButton(self.btns, t("Otvori fasciklu dnevnika"), self.open_folder)
        self.btn_folder.pack(side="left", padx=(0, px(16)))   # razmak i kad širinu određuju dugmad

        self.expanded = False
        self.set_expanded(False)
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self.destroy())
        self.bind("<Control-c>", lambda e: None if self.focus_get() is self.text else self.copy())
        self._place(parent)

    def set_expanded(self, on: bool):
        self.expanded = on
        self.toggle.configure(text=("▾  " if on else "▸  ") + t("Detalji"))
        if on:
            self.box.pack(fill="both", expand=True, pady=(px(6), 0), before=self.btns)
            self.resizable(True, True)
        else:
            self.box.pack_forget()
            self.resizable(False, False)
            self.geometry("")   # vrati prirodnu veličinu posle ručne promene
        # Promena stila prozora (resizable) vraća svetlu naslovnu traku: tamnu treba postaviti ponovo
        theme = sys.modules.get("theme")
        if theme is not None and hasattr(theme, "is_dark") and theme.is_dark():
            self.after_idle(lambda: self.winfo_exists() and theme.set_dark_titlebar(self, True))

    def copy(self):
        if copy_to_clipboard(self, self.details):
            self.btn_copy.set_text(t("Kopirano"))
            self.after(1500, lambda: self.winfo_exists() and self.btn_copy.set_text(t("Kopiraj detalje")))

    def open_folder(self):
        try:
            applog.open_log_folder()
        except OSError:
            log.exception("Fascikla dnevnika ne može da se otvori")

    def _place(self, parent):
        self.update_idletasks()
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        try:
            visible = parent.winfo_viewable()
        except tk.TclError:
            visible = False
        if visible:
            self.transient(parent)
            x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        else:
            x, y = (self.winfo_screenwidth() - w) // 2, (self.winfo_screenheight() - h) // 3
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)
        self.after(300, lambda: self.winfo_exists() and self.attributes("-topmost", False))
        self.btn_close.focus_set()


def show_error(parent, message: str, exc=None, details: str | None = None, title: str | None = None,
               wait: bool = False) -> ErrorDialog:
    """Prikaži grešku. wait=True čeka da se dijalog zatvori (kad mainloop ne radi)."""
    if details is None:
        details = build_details(message, exc, root=parent)
    dlg = ErrorDialog(parent, message, details, title)
    if wait:
        try:
            dlg.grab_set()
        except tk.TclError:
            pass
        dlg.wait_window()
    return dlg


# ---------------------------------------------------------------- red sa greškom u listi

def item_details(item, root=None) -> str:
    """Detalji za red liste (bilo šta sa .path, .target, .message; opciono .trace)."""
    extra = [(t("Fajl"), str(getattr(item, "path", ""))), (t("Cilj"), str(getattr(item, "target", "")))]
    return build_details(getattr(item, "message", "") or "", trace=getattr(item, "trace", "") or "",
                         root=root, extra=extra)


def copy_item_details(widget, item) -> bool:
    return copy_to_clipboard(widget, item_details(item, widget))


def add_error_items(menu: tk.Menu, item, parent) -> bool:
    """Dodaj stavke za grešku u postojeći meni; False ako red nije u grešci."""
    if getattr(item, "status", "") != "error":
        return False
    menu.add_command(label=t("Kopiraj detalje greške"), command=lambda: copy_item_details(parent, item))
    menu.add_command(label=t("Prikaži detalje greške…"),
                     command=lambda: show_error(parent, getattr(item, "message", "") or friendly_message(),
                                                details=item_details(item, parent)))
    return True


def bind_row_menu(tree, find_item, parent=None, fallback=None):
    """Desni klik (i Shift+F10 / taster Menu) na red sa greškom -> „Kopiraj detalje greške“.
    find_item(iid) -> stavka ili None. Za ostale redove se zove fallback(event), ako je dat
    (npr. postojeći meni za strane), pa se ne gube druge opcije desnog klika.
    Vraća funkciju koja otvara meni za red u fokusu (za sopstvene prečice)."""
    parent = parent or tree.winfo_toplevel()

    def popup(event, iid, x, y, other=None):
        it = find_item(iid) if iid else None
        if it is None or getattr(it, "status", "") != "error":
            return other(event) if other else None
        if iid not in tree.selection():
            tree.selection_set(iid)
        tree.focus(iid)
        m = tk.Menu(tree, tearoff=0, font=(ui.FONT, 10))
        add_error_items(m, it, parent)
        try:
            m.tk_popup(x, y)
        finally:
            m.grab_release()
        return "break"

    def on_click(e):
        return popup(e, tree.identify_row(e.y), e.x_root, e.y_root, fallback)

    def on_key(e=None):
        iid = tree.focus()
        box = tree.bbox(iid) if iid else ""
        x, y = (box[0] + px(30), box[1] + box[3]) if box else (px(30), px(30))
        return popup(e, iid, tree.winfo_rootx() + x, tree.winfo_rooty() + y)

    tree.bind("<Button-3>", on_click)
    tree.bind("<Shift-F10>", on_key)
    tree.bind("<App>", on_key)
    return on_key


# ---------------------------------------------------------------- probna greška

TEST_ERROR_KINDS = ("tk", "thread", "glavni")


class ProbnaGreska(RuntimeError):
    """Namerna greška za proveru dnevnika i dijaloga (--probna-greska)."""


def raise_test_error(root, kind: str = "tk"):
    """Izazovi grešku da se proveri ceo put: dnevnik -> excepthook -> dijalog.
    tk = u Tk callback-u, thread = u pozadinskom thread-u, glavni = odmah (u glavnom thread-u)."""
    import threading

    def boom():
        raise ProbnaGreska(f"Probna greška ({kind})")  # i18n: ne (samo za proveru)

    log.info("Probna greška: %s", kind)
    if kind == "thread":
        threading.Thread(target=boom, name="ProbnaGreska", daemon=True).start()
    elif kind == "glavni":
        boom()
    else:
        root.after(10, boom)
