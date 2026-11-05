"""Podešavanja praćenja fascikli i ikonica u system tray-u za režim „--pozadina“.

    settings_dialog.register_section(t("Praćenje fascikli"), WatchSection)
    tray = start_tray(root, on_open=..., on_toggle=..., on_quit=..., is_paused=...)   # None bez pystray-a

WatchSection.collect upisuje „pracenje_pravila“, „pracenje_ukljuceno“ i „pracenje_autostart“;
registar (HKCU\\…\\Run) usklađuje app posle čuvanja: watch_folder.apply_autostart(settings).
"""

from __future__ import annotations

import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

import ui_common as ui
import watch_folder as wf
from applog import log
from i18n import t
from ui_common import C, FlatButton, Segmented, px


def _label(parent, text, bold=False, muted=False, size=10, **kw):
    return tk.Label(parent, text=text, font=(ui.FONT, 9 if muted else size, "bold" if bold else "normal"),
                    bg=parent.cget("bg"), fg=C["muted"] if muted else C["text"], anchor="w", justify="left", **kw)


def _check(parent, text, var, command=None):
    return tk.Checkbutton(parent, text=text, variable=var, command=command, font=(ui.FONT, 10), bg=parent.cget("bg"),
                          fg=C["text"], activebackground=parent.cget("bg"), selectcolor=C["card"], cursor="hand2",
                          anchor="w")


def _entry(parent, var, width=34):
    box = tk.Frame(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["border"],
                   highlightcolor=C["accent"])
    e = tk.Entry(box, textvariable=var, font=(ui.FONT, 10), relief="flat", bg=C["card"], fg=C["text"],
                 insertbackground=C["text"], width=width)
    e.pack(fill="x", padx=px(8), pady=px(5))
    e.bind("<FocusIn>", lambda ev: box.configure(highlightbackground=C["accent"]))
    e.bind("<FocusOut>", lambda ev: box.configure(highlightbackground=C["border"]))
    box.entry = e
    return box


def _short(path: str, n: int = 38) -> str:
    return path if len(path) <= n else "…" + path[-(n - 1):]


def target_labels(keep: str | None = None) -> list[tuple[str, str]]:
    """PNG se nudi tek kad converter zna da pravi slike (#08), ili kad ga pravilo već ima."""
    out = [(wf.cv.WORD, "Word"), (wf.cv.PPT, "PowerPoint"), (wf.cv.EXCEL, "Excel"), (wf.PNG, t("Slike (PNG)")),
           (wf.cv.PDF, "PDF")]
    return [o for o in out if o[0] != wf.PNG or wf.png_supported() or keep == wf.PNG]


def after_labels() -> list[tuple[str, str]]:
    return [(wf.AFTER_KEEP, t("Ostavi")), (wf.AFTER_MOVE, t("Premesti u „Obrađeno“")),
            (wf.AFTER_DELETE, t("Obriši (u Korpu)"))]


def describe(rule: wf.Rule) -> tuple[str, str, str]:
    """(ulaz, konverzija, posle) za red u listi."""
    src = "PDF" if rule.cilj != wf.cv.PDF else "Office"
    conv = f"{src} → {dict(target_labels(rule.cilj))[rule.cilj]}"
    after = dict(after_labels())[rule.posle]
    if rule.izlaz:
        after = after + " · " + t("u {f}", f=Path(rule.izlaz).name or rule.izlaz)
    return _short(rule.ulaz, 26), conv, after


# ---------------------------------------------------------------- dijalog za jedno pravilo

class RuleDialog(tk.Toplevel):
    def __init__(self, parent, rule: wf.Rule | None = None):
        super().__init__(parent, bg=C["bg"])
        self.withdraw()
        self.title(t("Pravilo praćenja") if rule else t("Novo pravilo praćenja"))
        self.resizable(False, False)
        self.result: wf.Rule | None = None
        self.rule = rule or wf.Rule()
        r = self.rule
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        wrap = tk.Frame(self, bg=C["card"], padx=px(22), pady=px(18), highlightthickness=1,
                        highlightbackground=C["border"])
        wrap.pack(fill="both", expand=True, padx=px(14), pady=px(14))

        _label(wrap, t("Fascikla koju pratim"), bold=True).pack(fill="x")
        row = tk.Frame(wrap, bg=C["card"])
        row.pack(fill="x", pady=(px(6), 0))
        self.src = tk.StringVar(value=r.ulaz)
        _entry(row, self.src).pack(side="left", fill="x", expand=True)
        FlatButton(row, t("Izaberi…"), lambda: self._pick(self.src)).pack(side="left", padx=(px(8), 0))
        self.sub = tk.BooleanVar(value=r.podfascikle)
        _check(wrap, t("Prati i podfascikle"), self.sub).pack(fill="x", pady=(px(4), 0))

        _label(wrap, t("Pretvori u"), bold=True).pack(fill="x", pady=(px(14), 0))
        self.target = Segmented(wrap, target_labels(r.cilj), r.cilj, self._on_target)
        self.target.pack(anchor="w", pady=(px(6), 0))
        _label(wrap, t("Samo fajlovi sa ekstenzijom"), muted=True).pack(fill="x", pady=(px(8), 0))
        self.filter = tk.StringVar(value=wf.format_filter(r.filter or wf.default_filter(r.cilj)))
        _entry(wrap, self.filter).pack(fill="x", pady=(px(3), 0))

        _label(wrap, t("Sačuvaj rezultat"), bold=True).pack(fill="x", pady=(px(14), 0))
        self.out_mode = Segmented(wrap, [("pored", t("Pored originala")), ("fascikla", t("U fasciklu"))],
                                  "fascikla" if r.izlaz else "pored", lambda k: self._on_out())  # i18n: ne
        self.out_mode.pack(anchor="w", pady=(px(6), 0))
        self.out_row = tk.Frame(wrap, bg=C["card"])
        self.out = tk.StringVar(value=r.izlaz)
        _entry(self.out_row, self.out).pack(side="left", fill="x", expand=True)
        FlatButton(self.out_row, t("Izaberi…"), lambda: self._pick(self.out)).pack(side="left", padx=(px(8), 0))
        self.out_anchor = tk.Frame(wrap, bg=C["card"])
        self.out_anchor.pack(fill="x")

        _label(wrap, t("Posle konverzije original"), bold=True).pack(fill="x", pady=(px(14), 0))
        self.after_seg = Segmented(wrap, after_labels(), r.posle, lambda k: self._on_after())
        self.after_seg.pack(anchor="w", pady=(px(6), 0))
        self.after_hint = _label(wrap, "", muted=True, wraplength=px(440))
        self.after_hint.pack(fill="x", pady=(px(4), 0))

        self.existing = tk.BooleanVar(value=r.postojece)
        _check(wrap, t("Obradi i fajlove koji su već u fascikli"), self.existing).pack(fill="x", pady=(px(10), 0))
        _label(wrap, t("Inače se obrađuju samo fajlovi koji stignu posle čuvanja pravila."), muted=True,
               wraplength=px(440)).pack(fill="x", padx=(px(24), 0))

        self.error = _label(wrap, "", wraplength=px(440))
        self.error.configure(fg=C["err"])
        self.error.pack(fill="x", pady=(px(8), 0))
        btns = tk.Frame(wrap, bg=C["card"])
        btns.pack(fill="x", pady=(px(6), 0))
        FlatButton(btns, t("Sačuvaj"), self._ok, primary=True).pack(side="right")
        FlatButton(btns, t("Otkaži"), self.destroy).pack(side="right", padx=(0, px(8)))
        self._on_out()
        self._on_after()
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self._ok())
        self.after_idle(lambda: self.winfo_exists() and self._place(parent))

    def _place(self, parent):
        self.update_idletasks()
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        top = parent.winfo_toplevel()
        if top.winfo_viewable():
            self.transient(top)
            x = top.winfo_rootx() + (top.winfo_width() - w) // 2
            y = top.winfo_rooty() + (top.winfo_height() - h) // 3
        else:
            x, y = (self.winfo_screenwidth() - w) // 2, (self.winfo_screenheight() - h) // 3
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.lift()

    def _pick(self, var: tk.StringVar):
        d = filedialog.askdirectory(parent=self, title=t("Izaberi fasciklu"), initialdir=var.get() or str(Path.home()))
        if d:
            var.set(str(Path(d)))

    def _on_target(self, key):
        old = {wf.format_filter(wf.default_filter(k)) for k in wf.TARGETS}
        if self.filter.get().strip() in old or not self.filter.get().strip():
            self.filter.set(wf.format_filter(wf.default_filter(key)))

    def _on_out(self):
        if self.out_mode.value == "fascikla":
            self.out_row.pack(fill="x", pady=(px(6), 0), before=self.out_anchor)
        else:
            self.out_row.pack_forget()

    def _on_after(self):
        hints = {
            wf.AFTER_KEEP: t("Original ostaje gde je; isti fajl se ne konvertuje ponovo."),
            wf.AFTER_MOVE: t("Original ide u podfasciklu „Obrađeno“ pored sebe."),
            wf.AFTER_DELETE: t("Original ide u Korpu. Na disku bez Korpe (mreža, USB) premešta se u „Obrađeno“."),
        }
        self.after_hint.configure(text=hints[self.after_seg.value])

    def build_rule(self) -> wf.Rule:
        r = wf.Rule.from_dict(self.rule.to_dict())
        r.ulaz = self.src.get().strip().strip('"')
        r.podfascikle = bool(self.sub.get())
        r.cilj = self.target.value
        exts = wf.parse_filter(self.filter.get())
        r.filter = [] if exts == wf.default_filter(r.cilj) else exts
        r.izlaz = self.out.get().strip().strip('"') if self.out_mode.value == "fascikla" else ""
        r.posle = self.after_seg.value
        r.postojece = bool(self.existing.get())
        return r

    def _ok(self):
        r = self.build_rule()
        err = wf.validate_rule(r)
        if not err and self.out_mode.value == "fascikla" and not r.izlaz:
            err = t("Izaberi izlaznu fasciklu ili „Pored originala“.")
        if err:
            self.error.configure(text=err)
            return
        self.result = r
        self.destroy()

    def run(self) -> wf.Rule | None:
        prev = self.grab_current()  # dijalog podešavanja je modalan: vrati mu grab posle zatvaranja
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_force()
        self.wait_window()
        if prev is not None and prev.winfo_exists():
            try:
                prev.grab_set()
                prev.focus_force()
            except tk.TclError:
                pass
        return self.result


def edit_rule(parent, rule: wf.Rule | None = None) -> wf.Rule | None:
    return RuleDialog(parent, rule).run()


# ---------------------------------------------------------------- sekcija u podešavanjima

class WatchSection(tk.Frame):
    """frame_factory za settings_dialog: WatchSection(parent, settings)."""

    def __init__(self, master, settings: dict, editor=edit_rule):
        super().__init__(master, bg=C["card"])
        self.editor = editor
        self.rules = wf.rules_from_settings(settings)
        self.on = tk.BooleanVar(value=bool(settings.get(wf.KEY_ON, True)))
        self.autostart = tk.BooleanVar(value=bool(settings.get(wf.KEY_AUTOSTART, False)))

        _label(self, t("Kad u praćenu fasciklu stigne nov fajl, sam se konvertuje (npr. sve što stigne u "
                       "Preuzimanja kao PDF ide u Word)."), muted=True, wraplength=px(440)).pack(fill="x")
        _check(self, t("Prati fascikle dok aplikacija radi"), self.on).pack(fill="x", pady=(px(8), 0))

        card = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="x", pady=(px(8), 0))
        style = ttk.Style(self)
        if not style.lookup("K.Treeview", "rowheight"):
            style.configure("K.Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                            rowheight=px(28), font=(ui.FONT, 10), borderwidth=0)
            style.configure("K.Treeview.Heading", font=(ui.FONT, 8, "bold"), relief="flat")
        self.tree = ttk.Treeview(card, columns=("on", "src", "conv", "after"), show="headings", style="K.Treeview",
                                 selectmode="browse", height=5)
        for col, text, w, stretch in (("on", "", 28, False), ("src", t("FASCIKLA"), 180, True),
                                      ("conv", t("KONVERZIJA"), 110, False), ("after", t("ORIGINAL"), 130, True)):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=px(w), anchor="w", stretch=stretch)
        self.tree.tag_configure("off", foreground=C["muted"])
        self.tree.pack(fill="x", padx=1, pady=1)
        self.tree.bind("<Double-1>", lambda e: self.edit())
        self.tree.bind("<space>", lambda e: self.toggle())
        self.tree.bind("<Delete>", lambda e: self.remove())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._buttons())
        self.empty = tk.Label(card, text=t("Nema pravila. Klikni „Dodaj…“."), font=(ui.FONT, 9), bg=C["card"],
                              fg=C["muted"])

        btns = tk.Frame(self, bg=C["card"])
        btns.pack(fill="x", pady=(px(8), 0))
        self.btn_add = FlatButton(btns, t("Dodaj…"), self.add)
        self.btn_add.pack(side="left")
        self.btn_edit = FlatButton(btns, t("Izmeni…"), self.edit)
        self.btn_edit.pack(side="left", padx=(px(6), 0))
        self.btn_toggle = FlatButton(btns, t("Isključi"), self.toggle)
        self.btn_toggle.pack(side="left", padx=(px(6), 0))
        self.btn_remove = FlatButton(btns, t("Ukloni"), self.remove)
        self.btn_remove.pack(side="left", padx=(px(6), 0))

        _check(self, t("Pokreni sa Windowsom (u pozadini)"), self.autostart).pack(fill="x", pady=(px(14), 0))
        _label(self, t("Aplikacija se pri prijavi pokreće bez prozora i prati fascikle; otvaraš je iz ikonice "
                       "pored sata."), muted=True, wraplength=px(420)).pack(fill="x", padx=(px(24), 0))
        self._fill()

    def _fill(self, select: str | None = None):
        self.tree.delete(*self.tree.get_children())
        for r in self.rules:
            self.tree.insert("", "end", iid=r.id, values=("✓" if r.ukljuceno else "–", *describe(r)),
                             tags=() if r.ukljuceno else ("off",))
        if self.rules:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.6, anchor="center")
        if select and self.tree.exists(select):
            self.tree.selection_set(select)
            self.tree.see(select)
        self._buttons()

    def _selected(self) -> wf.Rule | None:
        sel = self.tree.selection()
        return next((r for r in self.rules if sel and r.id == sel[0]), None)

    def _buttons(self):
        r = self._selected()
        for b in (self.btn_edit, self.btn_toggle, self.btn_remove):
            b.set_enabled(r is not None)
        self.btn_toggle.set_text(t("Uključi") if r is not None and not r.ukljuceno else t("Isključi"))

    def add(self):
        r = self.editor(self, None)
        if r is not None:
            self.rules.append(r)
            self._fill(r.id)

    def edit(self):
        old = self._selected()
        if old is None:
            return
        r = self.editor(self, old)
        if r is not None:
            self.rules[self.rules.index(old)] = r
            self._fill(r.id)

    def toggle(self):
        r = self._selected()
        if r is not None:
            r.ukljuceno = not r.ukljuceno
            self._fill(r.id)

    def remove(self):
        r = self._selected()
        if r is not None:
            i = self.rules.index(r)
            self.rules.remove(r)
            nxt = self.rules[min(i, len(self.rules) - 1)].id if self.rules else None
            self._fill(nxt)

    def validate(self) -> str | None:
        err = wf.validate_rules(self.rules)
        return t("Praćenje fascikli: {err}", err=err) if err else None

    def collect(self, settings: dict):
        wf.rules_to_settings(self.rules, settings)
        settings[wf.KEY_ON] = bool(self.on.get())
        settings[wf.KEY_AUTOSTART] = bool(self.autostart.get())


# ---------------------------------------------------------------- ikonica u system tray-u

def tray_available() -> bool:
    try:
        import pystray  # noqa: F401
        return True
    except Exception:
        return False


class TrayIcon:
    """pystray ikonica u svom thread-u (na Windows-u prozor ikonice mora da živi u thread-u koji ga je
    napravio). Klikovi iz menija idu kroz queue u Tk (root.after), pa povratni pozivi rade u glavnom thread-u."""

    def __init__(self, root: tk.Misc, on_open, on_quit, on_toggle=None, is_paused=None, icon_path=None,
                 title: str = "Konverter fajlova"):
        import pystray
        from PIL import Image

        self.root = root
        self.calls: queue.Queue = queue.Queue()
        self.is_paused = is_paused or (lambda: False)
        try:
            image = Image.open(icon_path) if icon_path and Path(icon_path).exists() else None
        except Exception:
            image = None
        image = image or Image.new("RGB", (64, 64), C["accent"])

        post = self.calls.put
        items = [pystray.MenuItem(t("Otvori"), lambda: post(on_open), default=True)]
        if on_toggle is not None:
            items.append(pystray.MenuItem(t("Pauziraj praćenje"), lambda: post(on_toggle),
                                          checked=lambda item: bool(self.is_paused())))
        items += [pystray.Menu.SEPARATOR, pystray.MenuItem(t("Izađi"), lambda: post(on_quit))]
        self.icon = None
        ready = threading.Event()

        def run():
            self.icon = pystray.Icon("KonverterFajlova", image, title, menu=pystray.Menu(*items))
            ready.set()
            self.icon.run()

        self.thread = threading.Thread(target=run, name="tray", daemon=True)
        self.thread.start()
        ready.wait(5)
        self._job = root.after(200, self._pump)

    def _pump(self):
        try:
            while True:
                fn = self.calls.get_nowait()
                try:
                    fn()
                except Exception:
                    log.exception("Tray: greška u komandi")
        except queue.Empty:
            pass
        if self.icon is not None:
            self._job = self.root.after(200, self._pump)

    def notify(self, text: str, title: str = ""):
        try:
            self.icon.notify(text, title)
        except Exception:
            pass

    def stop(self):
        icon, self.icon = self.icon, None
        if icon is not None:
            try:
                icon.stop()
            except Exception:
                pass
        try:
            self.root.after_cancel(self._job)
        except Exception:
            pass


def start_tray(root, on_open, on_quit, on_toggle=None, is_paused=None, icon_path=None) -> TrayIcon | None:
    """Ikonica pored sata ili None (nema pystray-a) — tada pozivalac samo minimizuje prozor."""
    if not tray_available():
        return None
    try:
        return TrayIcon(root, on_open, on_quit, on_toggle, is_paused, icon_path)
    except Exception:
        log.exception("Ikonica u system tray-u nije napravljena")
        return None
