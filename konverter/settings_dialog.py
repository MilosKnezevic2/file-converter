"""Dijalog „Podešavanja“ i pitanje „Fajl već postoji“.

    open_settings(root, on_saved=lambda s: ...)          # modalni dijalog, glavni thread

Sekcije levo, sadržaj desno. Druge funkcije dodaju svoje sekcije:

    settings_dialog.register_section(t("Tema"), make_theme_frame)   # za svaki budući dijalog
    dlg.add_section(t("Jezik"), make_language_frame)                 # samo za ovaj dijalog

frame_factory(parent, settings: dict) -> tk.Widget. Vraćeni widget može da ima:
    collect(settings: dict)    upiše svoje vrednosti (ključevi sa svojim prefiksom)
    validate() -> str | None   poruka o grešci; dijalog tada ne čuva ništa
„Sačuvaj“ učita podesavanja.json, doda ono što su sekcije upisale i sačuva, pa
ključevi koje dijalog ne poznaje ostaju netaknuti.
"""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path

import ui_common as ui
from i18n import t
from output_options import OutputOptions, PRESETS, fields_help, localize_template, render_name, validate_template
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings

_registered: list[tuple[str, object]] = []


def register_section(title: str, frame_factory):
    """Sekcija koja se pojavljuje u svakom dijalogu otvorenom posle ovog poziva.
    Isti naslov drugi put zamenjuje fabriku, a mesto u spisku ostaje."""
    for i, (t_, _) in enumerate(_registered):
        if t_ == title:
            _registered[i] = (title, frame_factory)
            return
    _registered.append((title, frame_factory))


def _place(win: tk.Toplevel, parent):
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    if parent.winfo_viewable():
        win.transient(parent)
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


def _check(parent, text, var):
    return tk.Checkbutton(parent, text=text, variable=var, font=(ui.FONT, 10), bg=parent.cget("bg"), fg=C["text"],
                          activebackground=parent.cget("bg"), selectcolor=C["card"], cursor="hand2", anchor="w")


# ---------------------------------------------------------------- ugrađene sekcije

class OutputSection(tk.Frame):
    """Izlaz: šablon imena i šta kad fajl već postoji."""

    def __init__(self, master, settings: dict):
        super().__init__(master, bg=C["card"])
        self.opts = OutputOptions.from_settings(settings)
        self.sample = Path(t("Izveštaj") + ".docx")   # primer na jeziku interfejsa, kao i savet ispod

        _label(self, t("Ime izlaznog fajla"), bold=True).pack(fill="x")
        box = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"],
                       highlightcolor=C["accent"])
        box.pack(fill="x", pady=(px(6), 0))
        self.var = tk.StringVar(value=localize_template(self.opts.name_template))   # {name}… na engleskom
        self.entry = tk.Entry(box, textvariable=self.var, font=(ui.FONT, 11), relief="flat", bg=C["card"],
                              fg=C["text"], insertbackground=C["text"], width=36)
        self.entry.pack(fill="x", padx=px(10), pady=px(6))
        self.entry.bind("<FocusIn>", lambda e: box.configure(highlightbackground=C["accent"]))
        self.entry.bind("<FocusOut>", lambda e: box.configure(highlightbackground=C["border"]))

        chips = tk.Frame(self, bg=C["card"])
        chips.pack(fill="x", pady=(px(6), 0))
        for p in map(localize_template, PRESETS):
            chip = tk.Label(chips, text=p, font=(ui.FONT, 9), bg=C["accent_soft"], fg=C["accent"],
                            padx=px(8), pady=px(2), cursor="hand2")
            chip.pack(side="left", padx=(0, px(6)))
            chip.bind("<Button-1>", lambda e, p=p: (self.var.set(p), self.entry.icursor("end")))

        _label(self, fields_help(),
               muted=True, wraplength=px(400)).pack(fill="x", pady=(px(6), 0))
        self.preview = _label(self, "", size=9, wraplength=px(400))
        self.preview.pack(fill="x", pady=(px(4), 0))
        self.var.trace_add("write", lambda *a: self._update_preview())
        self._update_preview()

        _label(self, t("Ako fajl sa tim imenom već postoji"), bold=True).pack(fill="x", pady=(px(18), 0))
        self.conflict = Segmented(self, [("broj", t("Dodaj broj")), ("prepisi", t("Prepiši")),
                                         ("preskoci", t("Preskoči")), ("pitaj", t("Pitaj"))],
                                  self.opts.conflict, lambda k: self._update_conflict_hint())
        self.conflict.pack(anchor="w", pady=(px(6), 0))
        self.conflict_hint = _label(self, "", muted=True, wraplength=px(400))
        self.conflict_hint.pack(fill="x", pady=(px(6), 0))
        self._update_conflict_hint()

    def _update_preview(self):
        err = validate_template(self.var.get())
        if err:
            self.preview.configure(text=err, fg=C["err"])
        else:
            o = OutputOptions(name_template=self.var.get())
            self.preview.configure(text=t("Primer: {a} → {b}", a=self.sample.name,
                                          b=render_name(self.sample, "pdf", o, n=7)), fg=C["ok"])

    def _update_conflict_hint(self):
        hints = {
            "broj": t("Novi fajl dobija broj: „Izveštaj (1).pdf“. Postojeći ostaje."),
            "prepisi": t("Postojeći fajl se zamenjuje novim tek kad je novi uspešno napravljen."),
            "preskoci": t("Fajl se ne konvertuje i u listi piše „Preskočeno“."),
            "pitaj": t("Za svaki takav fajl pita šta da radi."),
        }
        self.conflict_hint.configure(text=hints[self.conflict.value])

    def validate(self) -> str | None:
        err = validate_template(self.var.get())
        return t("Ime izlaznog fajla: {err}", err=err) if err else None

    def collect(self, settings: dict):
        self.opts.name_template = self.var.get().strip()
        self.opts.conflict = self.conflict.value
        s = self.opts.to_settings()
        settings.update({k: s[k] for k in ("izlaz_sablon", "izlaz_sukob")})


class PdfSection(tk.Frame):
    def __init__(self, master, settings: dict):
        super().__init__(master, bg=C["card"])
        opts = OutputOptions.from_settings(settings)
        _label(self, t("Važi kad Word, PowerPoint ili Excel fajl pretvaraš u PDF."), muted=True,
               wraplength=px(400)).pack(fill="x")

        _label(self, t("Kvalitet"), bold=True).pack(fill="x", pady=(px(14), 0))
        self.quality = Segmented(self, [("stampa", t("Za štampu")), ("velicina", t("Manja veličina"))],
                                 opts.pdf_quality, lambda k: self._update_hint())
        self.quality.pack(anchor="w", pady=(px(6), 0))
        self.hint = _label(self, "", muted=True, wraplength=px(400))
        self.hint.pack(fill="x", pady=(px(6), 0))
        self._update_hint()

        _label(self, t("Arhiviranje"), bold=True).pack(fill="x", pady=(px(18), 0))
        self.pdf_a = tk.BooleanVar(value=opts.pdf_a)
        _check(self, t("Pravi PDF/A (za dugoročno čuvanje)"), self.pdf_a).pack(fill="x", pady=(px(4), 0))
        _label(self, t("PDF/A ugrađuje sve fontove i boje, pa fajl izgleda isto i za mnogo godina; "
                       "obično je nešto veći. Word i PowerPoint prave PDF/A sami, a za Excel se oznaka "
                       "dodaje posle izvoza (ako neki font ne može da se ugradi, ostaje običan PDF)."),
               muted=True, wraplength=px(400)).pack(fill="x", pady=(px(2), 0))

    def _update_hint(self):
        self.hint.configure(text=t("Slike u punoj rezoluciji, najbolje za štampu.") if self.quality.value == "stampa"
                            else t("Slike se smanjuju, pa je fajl mnogo manji: zgodno za slanje mejlom."))

    def collect(self, settings: dict):
        settings["izlaz_pdf_kvalitet"] = self.quality.value
        settings["izlaz_pdf_a"] = bool(self.pdf_a.get())


class AfterSection(tk.Frame):
    def __init__(self, master, settings: dict):
        super().__init__(master, bg=C["card"])
        opts = OutputOptions.from_settings(settings)
        self.vars = {}
        rows = (
            ("izlaz_otvori_rezultat", opts.open_result, t("Otvori konvertovani fajl"),
             t("Kad je u seriji više od 5 fajlova, umesto njih se otvara fascikla.")),
            ("izlaz_otvori_fasciklu", opts.open_folder_after, t("Otvori fasciklu sa rezultatima"),
             t("Explorer se otvara sa označenim poslednjim fajlom.")),
            ("izlaz_zadrzi_datume", opts.keep_dates, t("Zadrži datum originala"),
             t("Novi fajl dobija datum izmene i nastanka originalnog fajla, pa se sortira kao on.")),
        )
        for i, (key, val, text, note) in enumerate(rows):
            self.vars[key] = tk.BooleanVar(value=val)
            _check(self, text, self.vars[key]).pack(fill="x", pady=(px(12) if i else 0, 0))
            _label(self, note, muted=True, wraplength=px(400)).pack(fill="x", padx=(px(24), 0))

    def collect(self, settings: dict):
        settings.update({k: bool(v.get()) for k, v in self.vars.items()})


# ---------------------------------------------------------------- dijalog

class SettingsDialog(tk.Toplevel):
    def __init__(self, parent, on_saved=None, settings: dict | None = None):
        super().__init__(parent, bg=C["bg"])
        self.withdraw()
        self.title(t("Podešavanja"))
        self.resizable(False, False)
        self.on_saved = on_saved
        self.saved: dict | None = None
        self.settings = dict(load_settings() if settings is None else settings)
        self.sections: list[tuple[str, tk.Widget, tk.Label]] = []
        self.current: str | None = None
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        wrap = tk.Frame(self, bg=C["bg"], padx=px(20), pady=px(18))
        wrap.pack(fill="both", expand=True)
        tk.Label(wrap, text=t("Podešavanja"), font=(ui.FONT_TITLE, 15), bg=C["bg"], fg=C["text"],
                 anchor="w").pack(fill="x")
        body = tk.Frame(wrap, bg=C["bg"])
        body.pack(fill="both", expand=True, pady=(px(12), 0))
        self.nav = tk.Frame(body, bg=C["bg"], width=px(170))
        self.nav.pack(side="left", fill="y", padx=(0, px(14)))
        card = tk.Frame(body, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(side="left", fill="both", expand=True)
        self.content = tk.Frame(card, bg=C["card"], padx=px(20), pady=px(16))
        self.content.pack(fill="both", expand=True)

        self.error = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], anchor="w",
                              justify="left", wraplength=px(560))
        self.error.pack(fill="x", pady=(px(8), 0))
        btns = tk.Frame(wrap, bg=C["bg"])
        btns.pack(fill="x", pady=(px(6), 0))
        self.btn_save = FlatButton(btns, t("Sačuvaj"), self.save, primary=True)
        self.btn_save.pack(side="right")
        FlatButton(btns, t("Otkaži"), self.destroy).pack(side="right", padx=(0, px(8)))

        for title, factory in ((t("Izlaz"), OutputSection), (t("PDF"), PdfSection),
                               (t("Posle konverzije"), AfterSection), *_registered):
            self.add_section(title, factory)
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", self._on_return)
        self.bind("<KP_Enter>", self._on_return)
        self.bind("<Control-Tab>", lambda e: self._next_section(1))
        self.bind("<Control-Next>", lambda e: self._next_section(1))
        self.bind("<Control-Prior>", lambda e: self._next_section(-1))
        self.after_idle(lambda: self.winfo_exists() and _place(self, parent))

    def _on_return(self, e):
        """Enter čuva (kao klik na „Sačuvaj“), osim u višerednom polju."""
        if e.widget.winfo_class() not in ("Text",):
            self.save()
        return "break"

    def _next_section(self, step: int):
        names = [n for n, _, _ in self.sections]
        if names:
            i = names.index(self.current) if self.current in names else 0
            self.show(names[(i + step) % len(names)])
        return "break"

    def add_section(self, title: str, frame_factory) -> tk.Widget:
        frame = frame_factory(self.content, self.settings)
        item = tk.Label(self.nav, text=title, font=(ui.FONT, 10), anchor="w", padx=px(12), pady=px(7),
                        cursor="hand2")
        item.pack(fill="x", pady=(0, px(2)))
        item.bind("<Button-1>", lambda e: self.show(title))
        self.sections.append((title, frame, item))
        self._fit()
        self.show(self.current or title)
        return frame

    def _fit(self):
        """Isti okvir za sve sekcije: prelazak ne menja veličinu prozora."""
        import tkinter.font as tkfont

        bold = tkfont.Font(self, font=(ui.FONT, 10, "bold"))
        self.nav.configure(width=max(bold.measure(n) for n, _, _ in self.sections) + 2 * px(12) + px(4))
        self.nav.pack_propagate(False)   # podebljana stavka ne sme da pomera sadržaj
        self.update_idletasks()
        w = max(f.winfo_reqwidth() for _, f, _ in self.sections)
        h = max(f.winfo_reqheight() for _, f, _ in self.sections)
        self.content.configure(width=w + 2 * px(20), height=h + 2 * px(16))
        self.content.pack_propagate(False)

    def show(self, title: str):
        self.current = title
        for name, frame, item in self.sections:
            on = name == title
            if on:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()
            item.configure(bg=C["accent_soft"] if on else C["bg"], fg=C["accent"] if on else C["text"],
                           font=(ui.FONT, 10, "bold" if on else "normal"))

    def save(self):
        for name, frame, _ in self.sections:
            err = frame.validate() if hasattr(frame, "validate") else None
            if err:
                self.show(name)
                self.error.configure(text=err)
                return
        merged = load_settings()
        for _, frame, _ in self.sections:
            if hasattr(frame, "collect"):
                frame.collect(merged)
        save_settings(merged)
        self.saved = merged
        self.destroy()
        if self.on_saved:
            self.on_saved(merged)

    def run(self) -> dict | None:
        """Modalno: čeka zatvaranje; vraća sačuvana podešavanja ili None (Otkaži)."""
        try:
            self.wait_visibility()
            self.grab_set()
            self.focus_force()
            self.wait_window()
        except tk.TclError:
            pass   # aplikacija je zatvorena dok je prozor bio otvoren (npr. nadogradnja iz „Ažuriranja“)
        return self.saved


def open_settings(parent, on_saved=None) -> dict | None:
    return SettingsDialog(parent, on_saved).run()


# ---------------------------------------------------------------- „Fajl već postoji“

class ConflictDialog(tk.Toplevel):
    def __init__(self, parent, path: str | Path, apply_all: bool = False):
        super().__init__(parent, bg=C["bg"])
        self.withdraw()
        self.result: tuple[str | None, bool] = (None, apply_all)
        self.title(t("Fajl već postoji"))
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", lambda: self._answer(None))

        path = Path(path)
        wrap = tk.Frame(self, bg=C["bg"], padx=px(22), pady=px(18))
        wrap.pack(fill="both", expand=True)
        tk.Label(wrap, text=t("Fajl već postoji"), font=(ui.FONT_TITLE, 13), bg=C["bg"], fg=C["text"],
                 anchor="w").pack(fill="x")
        name = path.name if len(path.name) <= 70 else path.name[:42] + "…" + path.name[-26:]
        _label(wrap, name, bold=True, wraplength=px(380)).pack(fill="x", pady=(px(4), 0))
        folder = str(path.parent)
        _label(wrap, t("u fascikli {f}", f=folder if len(folder) < 60 else "…" + folder[-57:]),
               muted=True, wraplength=px(380)).pack(fill="x", pady=(px(2), 0))
        self.all_var = tk.BooleanVar(value=apply_all)
        _check(wrap, t("Primeni na sve preostale fajlove"), self.all_var).pack(fill="x", pady=(px(12), 0))

        btns = tk.Frame(wrap, bg=C["bg"])
        btns.pack(fill="x", pady=(px(16), 0))
        FlatButton(btns, t("Dodaj broj"), lambda: self._answer("broj"), primary=True).pack(side="right")
        FlatButton(btns, t("Prepiši"), lambda: self._answer("prepisi")).pack(side="right", padx=(0, px(8)))
        FlatButton(btns, t("Preskoči"), lambda: self._answer("preskoci")).pack(side="right", padx=(0, px(8)))
        self.bind("<Return>", lambda e: self._answer("broj"))
        self.bind("<Escape>", lambda e: self._answer("preskoci"))
        _place(self, parent)
        self.attributes("-topmost", True)  # konverzija radi u pozadini, pa prozor ume da ostane iza
        self.after(300, lambda: self.winfo_exists() and self.attributes("-topmost", False))

    def _answer(self, choice):
        self.result = (choice, self.all_var.get())
        self.destroy()

    def run(self) -> tuple[str | None, bool]:
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_force()
        self.wait_window()
        return self.result


def ask_conflict(parent, path, apply_all: bool = False) -> tuple[str | None, bool]:
    """Glavni thread. ('broj'|'prepisi'|'preskoci' ili None, primeni na sve)."""
    return ConflictDialog(parent, path, apply_all).run()


class ConflictRequest:
    """Pitanje pozadinskog thread-a; glavni thread (App._poll) zove req.show(root)."""

    def __init__(self, path):
        self.path = Path(path)
        self.answer: tuple[str | None, bool] = (None, False)
        self._done = threading.Event()

    def show(self, parent):
        try:
            self.answer = ask_conflict(parent, self.path)
        finally:
            self._done.set()

    def cancel(self):
        self._done.set()

    def wait(self, cancelled=None, step: float = 0.2) -> tuple[str | None, bool]:
        while not self._done.wait(step):
            if cancelled and cancelled():
                return None, False
        return self.answer


def ask_conflict_from_thread(post, path, cancelled=None) -> tuple[str | None, bool]:
    """Iz pozadinskog thread-a: post(("izlaz_sukob", req)) pa čeka odgovor."""
    req = ConflictRequest(path)
    post(("izlaz_sukob", req))
    return req.wait(cancelled)
