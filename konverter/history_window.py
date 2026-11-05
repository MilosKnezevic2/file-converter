"""Prozor „Istorija“: pregled ranijih konverzija.

    import history_window
    history_window.open_history(root, on_reconvert=app._reconvert_from_history)

on_reconvert(records: list[dict]) -> int | None dobija zapise čiji izvor još
postoji i vraća koliko je fajlova dodato u listu za konverziju. Prozor se sam
osvežava kad se istorija promeni (npr. dok konverzija radi u pozadini).
"""

from __future__ import annotations

import os
import subprocess
import tkinter as tk
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import messagebox, ttk

import history as hist
import ui_common as ui
from applog import log
from i18n import t
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings

WATCH_MS = 1500
_SEARCH_ICON = ""  # Search u Segoe Fluent Icons / MDL2 Assets
_KIND_LABELS = {"docx": "Word", "pptx": "PowerPoint", "xlsx": "Excel", "pdf": "PDF"}
_open_windows: dict[str, "HistoryWindow"] = {}


# ---------------------------------------------------------------------- formatiranje

def fmt_time(ts: float, now: float | None = None) -> str:
    d = datetime.fromtimestamp(ts)
    today = datetime.fromtimestamp(now if now is not None else datetime.now().timestamp()).date()
    if d.date() == today:
        return t("danas {hm}", hm=d.strftime("%H:%M"))
    if d.date() == today - timedelta(days=1):
        return t("juče {hm}", hm=d.strftime("%H:%M"))
    return d.strftime("%d.%m.%Y. %H:%M")


def fmt_duration(sec) -> str:
    if sec is None:
        return "—"
    sec = float(sec)
    if sec < 10:
        return f"{sec:.1f} s".replace(".", ",")
    if sec < 60:
        return f"{round(sec)} s"
    if sec < 3600:
        m, s = divmod(round(sec), 60)
        return f"{m} min {s:02d} s"
    h, m = divmod(round(sec) // 60, 60)
    return f"{h} h {m:02d} min"


def fmt_size(n) -> str:
    if n is None:
        return ""
    n = float(n)
    if n < 1024:
        return f"{int(n)} B"
    for unit in ("KB", "MB", "GB"):
        n /= 1024
        if n < 1024 or unit == "GB":
            return (f"{n:.1f} {unit}" if n < 10 else f"{n:.0f} {unit}").replace(".", ",")


def _label(kind) -> str:
    try:
        import converter
        labels = converter.TARGET_LABELS
    except Exception:
        labels = _KIND_LABELS
    return t(labels.get(kind, _KIND_LABELS.get(kind, str(kind or "?").upper())))


def conv_label(rec: dict) -> str:
    text = f"{_label(rec.get('source_kind'))}  →  {_label(rec.get('target'))}"
    if rec.get("target") == "pptx" and rec.get("mode") == "images":
        text += "  " + t("(slike)")
    elif rec.get("target") == "pptx" and rec.get("mode") == "exact":
        text += "  " + t("(verni izgled)")
    return text


def open_path(rec: dict) -> str | None:
    """Fajl koji „Otvori“ otvara: rezultat uspešne konverzije, inače izvor."""
    return rec.get("result") if rec.get("status") == hist.DONE else rec.get("source")


def _startfile(path: str):
    os.startfile(path)


def _reveal(path: str):
    if hist.exists(path):
        subprocess.Popen(["explorer", "/select,", str(path)])
    elif hist.exists(Path(path).parent):
        os.startfile(str(Path(path).parent))
    else:
        raise FileNotFoundError(path)


# ---------------------------------------------------------------------- prozor

class HistoryWindow(tk.Toplevel):
    def __init__(self, parent, history: hist.History | None = None, on_reconvert=None):
        super().__init__(parent, bg=C["bg"])
        self.withdraw()
        self.history = history or hist.default()
        self.on_reconvert = on_reconvert
        self.confirm = lambda title, text: messagebox.askyesno(title, text, parent=self, icon="warning")
        self.records: dict[str, dict] = {}
        self.missing: set[str] = set()
        self.total = 0
        self._sig = None
        self._search_job = None
        self._flash_job = None

        s = load_settings()
        self.status_filter = s.get("istorija_status", hist.STATUS_ALL)
        self.period_filter = s.get("istorija_period", hist.PERIOD_ALL)
        self.title(t("Istorija konverzija"))
        self.minsize(px(640), px(420))
        self.protocol("WM_DELETE_WINDOW", self.close)
        self._build()
        self._bind_keys()
        self.refresh()
        self._place(parent, s.get("istorija_prozor"))
        self._watch_job = self.after(WATCH_MS, self._watch)

    # ------------------------------------------------------------------ UI

    def _build(self):
        wrap = tk.Frame(self, bg=C["bg"], padx=px(20), pady=px(16))
        wrap.pack(fill="both", expand=True)
        tk.Label(wrap, text=t("Istorija"), font=(ui.FONT_TITLE, 15), bg=C["bg"], fg=C["text"],
                 anchor="w").pack(fill="x")
        tk.Label(wrap, text=t("Ranije konverzije. Dvoklik otvara fajl, desni klik nudi još opcija."),
                 font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w").pack(fill="x", pady=(px(2), 0))

        # Pretraga
        box = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        box.pack(fill="x", pady=(px(12), 0))
        if ui.ICON_FONT:
            tk.Label(box, text=_SEARCH_ICON, font=(ui.ICON_FONT, 10), bg=C["card"], fg=C["muted"]).pack(
                side="left", padx=(px(10), 0))
        self.search_var = tk.StringVar()
        self.search = tk.Entry(box, textvariable=self.search_var, font=(ui.FONT, 10), relief="flat",
                               bg=C["card"], fg=C["text"], insertbackground=C["text"])
        self.search.pack(side="left", fill="x", expand=True, padx=px(8), pady=px(6))
        self.placeholder = tk.Label(box, text=t("Pretraži po imenu fajla, fascikli ili grešci…"),
                                    font=(ui.FONT, 10), bg=C["card"], fg="#A8AFBD", cursor="xterm")
        self.placeholder.bind("<Button-1>", lambda e: self.search.focus_set())
        self.search.bind("<FocusIn>", lambda e: box.configure(highlightbackground=C["accent"]))
        self.search.bind("<FocusOut>", lambda e: box.configure(highlightbackground=C["border"]))
        self.search.bind("<Escape>", self._on_escape)
        self.search_var.trace_add("write", lambda *_: self._on_search())
        self.after_idle(self._update_placeholder)

        # Filteri
        filters = tk.Frame(wrap, bg=C["bg"])
        filters.pack(fill="x", pady=(px(10), 0))
        tk.Label(filters, text=t("Prikaži:"), font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        self.seg_status = Segmented(filters, [(hist.STATUS_ALL, t("Sve")), (hist.STATUS_OK, t("Uspešne")),
                                              (hist.STATUS_ERROR, t("Greške"))],
                                    self.status_filter, self._on_status)
        self.seg_status.pack(side="left", padx=(px(10), 0))
        self.seg_period = Segmented(filters, [(hist.PERIOD_TODAY, t("Danas")), (hist.PERIOD_WEEK, t("7 dana")),
                                              (hist.PERIOD_ALL, t("Sve"))],
                                    self.period_filter, self._on_period)
        self.seg_period.pack(side="right")
        tk.Label(filters, text=t("Period:"), font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(
            side="right", padx=(0, px(10)))

        # Tabela
        card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True, pady=(px(12), 0))
        style = ttk.Style(self)
        if style.theme_use() != "clam":  # glavni prozor već koristi clam; ovo je samo za samostalno pokretanje
            style.theme_use("clam")
        style.configure("H.Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                        rowheight=px(28), font=(ui.FONT, 10), borderwidth=0)
        style.configure("H.Treeview.Heading", background="#F0F2F7", foreground=C["muted"],
                        font=(ui.FONT, 8, "bold"), relief="flat", padding=(px(8), px(5)))
        style.map("H.Treeview", background=[("selected", C["accent_soft"])], foreground=[("selected", C["text"])])
        style.map("H.Treeview.Heading", background=[("active", "#E6E9F1")])
        style.layout("H.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.configure("H.Vertical.TScrollbar", background="#E3E7F0", troughcolor=C["card"], bordercolor=C["card"],
                        arrowcolor=C["muted"], lightcolor="#E3E7F0", darkcolor="#E3E7F0")

        cols = (("time", t("VREME"), 130, False, "w"), ("file", t("FAJL"), 260, True, "w"),
                ("conv", t("KONVERZIJA"), 170, False, "w"), ("status", t("STATUS"), 220, True, "w"),
                ("duration", t("TRAJANJE"), 90, False, "e"))
        self.tree = ttk.Treeview(card, columns=[c[0] for c in cols], show="headings", style="H.Treeview",
                                 selectmode="extended", height=8)
        for key, title, width, stretch, anchor in cols:
            self.tree.heading(key, text=title, anchor=anchor)
            self.tree.column(key, width=px(width), stretch=stretch, anchor=anchor, minwidth=px(60))
        self.tree.tag_configure(hist.DONE, foreground=C["ok"])
        self.tree.tag_configure(hist.ERROR, foreground=C["err"])
        self.tree.tag_configure(hist.CANCELLED, foreground=C["muted"])
        self.tree.tag_configure("missing", foreground="#9AA1B0")
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview, style="H.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")   # pre liste: na uskom prozoru klizač ne sme da nestane
        self.tree.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
        self.empty = tk.Label(card, text="", font=(ui.FONT, 10), bg=C["card"], fg=C["muted"])
        self.tree.bind("<Double-1>", self._on_double)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._show_detail())

        self.detail = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], justify="left",
                               anchor="w")
        self.detail_err = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], justify="left",
                                   anchor="w")
        for lbl in (self.detail, self.detail_err):
            lbl.bind("<Configure>", lambda e: e.widget.configure(wraplength=e.width))

        # Dno i detalji se pakuju pre tabele (side=bottom): na malom prozoru skuplja se tabela, ne dugmad
        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(side="bottom", fill="x", pady=(px(10), 0), before=card)
        self.detail_err.pack(side="bottom", fill="x", before=card)
        self.detail.pack(side="bottom", fill="x", pady=(px(6), 0), before=card)
        self.info = tk.Label(bottom, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w")
        self.info.pack(side="left", fill="x", expand=True)
        self.btn_close = FlatButton(bottom, t("Zatvori"), self.close, primary=True)
        self.btn_close.pack(side="right")
        self.btn_clear = FlatButton(bottom, t("Obriši istoriju"), self.clear_all)
        self.btn_clear.pack(side="right", padx=(0, px(8)))

        self.menu = tk.Menu(self, tearoff=0, font=(ui.FONT, 10))
        self.menu.add_command(label=t("Otvori"), command=self.open_selected)
        self.menu.add_command(label=t("Prikaži u fascikli"), command=self.reveal_selected)
        self.menu.add_command(label=t("Konvertuj ponovo"), command=self.reconvert_selected)
        self.menu.add_separator()
        self.menu.add_command(label=t("Ukloni iz istorije"), command=self.remove_selected)
        self.menu_index = {"open": 0, "reveal": 1, "reconvert": 2, "remove": 4}

    def _bind_keys(self):
        self.tree.bind("<Return>", lambda e: self.open_selected())
        self.tree.bind("<Delete>", lambda e: self.remove_selected())
        self.tree.bind("<Shift-F10>", self._menu_from_keyboard)
        self.tree.bind("<App>", self._menu_from_keyboard)
        self.bind("<Control-f>", lambda e: (self.search.focus_set(), self.search.select_range(0, "end")))
        self.bind("<Escape>", lambda e: self.close())

    def _place(self, parent, geometry: str | None):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(px(920), int(sw * 0.9)), min(px(600), int(sh * 0.85))
        try:
            gw, gh = (int(v) for v in (geometry or "").split("x")[:2])
            w, h = min(max(gw, px(640)), sw), min(max(gh, px(420)), sh)
        except ValueError:
            pass
        if parent.winfo_viewable():
            self.transient(parent)
            x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        else:
            x, y = (sw - w) // 2, (sh - h) // 3
        self.geometry(f"{w}x{h}+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.lift()
        self.focus_force()

    # ------------------------------------------------------------------ podaci

    def refresh(self):
        sel, top = set(self.tree.selection()), self.tree.yview()[0]
        self._sig = self.history.signature()
        try:
            recs = self.history.load(status=self.status_filter, period=self.period_filter,
                                     text=self.search_var.get())
            self.total = self.history.count(cached=True)
        except OSError as e:
            log.exception("Istorija ne može da se pročita")
            recs, self.total = [], 0
            self._flash(t("Istorija ne može da se pročita: {err}", err=e), error=True)
        self.tree.delete(*self.tree.get_children())
        self.records = {r["id"]: r for r in recs}
        self.missing.clear()
        exists_cache: dict[str, bool] = {}
        for rec in recs:
            path = open_path(rec)
            if path not in exists_cache:
                exists_cache[path] = hist.exists(path)
            if not exists_cache[path]:
                self.missing.add(rec["id"])
            try:
                self.tree.insert("", "end", iid=rec["id"], values=self._row(rec), tags=(self._tag(rec),))
            except (tk.TclError, ValueError, TypeError, OSError, OverflowError):
                log.exception("Zapis istorije se ne može prikazati: %r", rec)  # jedan loš zapis ne sme da zatvori prozor
                self.records.pop(rec["id"], None)
        keep = [i for i in sel if i in self.records]
        if keep:
            self.tree.selection_set(keep)
        self.tree.yview_moveto(top)
        if recs:
            self.empty.place_forget()
        else:
            self.empty.configure(text=t("Istorija je prazna. Ovde će se pojaviti fajlovi koje konvertuješ.")
                                 if not self.total else t("Nema konverzija za izabrani filter."))
            self.empty.place(relx=0.5, rely=0.5, anchor="center")
        self.btn_clear.set_enabled(self.total > 0)
        if not self._flash_job:
            self._update_info()
        self._show_detail()

    def _tag(self, rec: dict) -> str:
        if rec["id"] in self.missing and rec["status"] == hist.DONE:
            return "missing"
        return rec["status"] if rec["status"] in (hist.DONE, hist.ERROR, hist.CANCELLED) else hist.CANCELLED

    def _row(self, rec: dict):
        name = Path(rec.get("source") or "?").name
        status = rec.get("status")
        if status == hist.DONE:
            text = t("Fajl više ne postoji") if rec["id"] in self.missing else "✓ " + t("Gotovo")
        elif status == hist.ERROR:
            err = (rec.get("error") or t("Greška")).splitlines()[0]
            text = "✕ " + (err if len(err) <= 90 else err[:89] + "…")
        else:
            text = t("Otkazano")
        return fmt_time(rec.get("ts", 0)), name, conv_label(rec), text, fmt_duration(rec.get("duration"))

    def _update_info(self):
        shown = len(self.records)
        if shown == self.total:
            text = t("Zapisa: {n}", n=self.total)
        else:
            text = t("Prikazano {shown} od {n} zapisa", shown=shown, n=self.total)
        self.info.configure(text=text, fg=C["muted"])

    def _flash(self, text: str, error: bool = False):
        if self._flash_job:
            self.after_cancel(self._flash_job)
        self.info.configure(text=text, fg=C["err"] if error else C["ok"])

        def done():
            self._flash_job = None
            self._update_info()
        self._flash_job = self.after(5000, done)

    def _watch(self):
        try:
            if self.history.signature() != self._sig:
                self.refresh()
        except Exception:
            log.exception("Osvežavanje istorije nije uspelo")
        self._watch_job = self.after(WATCH_MS, self._watch)

    def selected(self) -> list[dict]:
        return [self.records[i] for i in self.tree.selection() if i in self.records]

    def _show_detail(self):
        recs = self.selected()
        if not recs:
            self.detail.configure(text="")
            self.detail_err.configure(text="")
            return
        if len(recs) > 1:
            self.detail.configure(text=t("Izabrano: {n}", n=len(recs)))
            self.detail_err.configure(text="")
            return
        rec = recs[0]
        lines, errs = [], []
        for key, size_key, label in (("source", "source_size", t("Izvor")), ("result", "result_size", t("Rezultat"))):
            path = rec.get(key)
            if not path:
                continue
            size = fmt_size(rec.get(size_key))
            line = f"{label}: {path}" + (f"   ({size})" if size else "")
            if hist.exists(path):
                lines.append(line)
            else:
                errs.append(t("{label} više ne postoji: {path}", label=label, path=path))
        if rec.get("status") == hist.ERROR and rec.get("error"):
            errs.append(t("Greška: {err}", err=rec["error"]))
        lines.append(t("Konvertovano: {time}   ·   trajanje: {d}",
                       time=datetime.fromtimestamp(rec.get("ts", 0)).strftime("%d.%m.%Y. %H:%M:%S"),
                       d=fmt_duration(rec.get("duration"))))
        self.detail.configure(text="\n".join(lines))
        self.detail_err.configure(text="\n".join(errs))

    # ------------------------------------------------------------------ pretraga i filteri

    def _update_placeholder(self):
        if self.search_var.get():
            self.placeholder.place_forget()
        else:
            self.placeholder.place(in_=self.search, x=0, rely=0.5, anchor="w")

    def _on_search(self):
        self._update_placeholder()
        if self._search_job:
            self.after_cancel(self._search_job)
        self._search_job = self.after(250, self._run_search)

    def _run_search(self):
        self._search_job = None
        self.refresh()

    def _on_escape(self, _e):
        if self.search_var.get():
            self.search_var.set("")
            return "break"
        return None

    def _on_status(self, key):
        self.status_filter = key
        self.refresh()

    def _on_period(self, key):
        self.period_filter = key
        self.refresh()

    # ------------------------------------------------------------------ akcije

    def _on_double(self, event):
        if self.tree.identify_region(event.x, event.y) == "heading":
            return
        self.open_selected()

    def _on_right_click(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        self.tree.focus(iid)
        self._popup(event.x_root, event.y_root)

    def _menu_from_keyboard(self, _e=None):
        sel = self.tree.selection()
        if not sel:
            return
        bbox = self.tree.bbox(sel[0]) or (0, 0, 0, 0)
        self._popup(self.tree.winfo_rootx() + px(40), self.tree.winfo_rooty() + bbox[1] + bbox[3])

    def menu_states(self) -> dict[str, bool]:
        recs = self.selected()
        first = recs[0] if recs else None
        can_open = bool(first and first["id"] not in self.missing and open_path(first))
        target = open_path(first) if first else None
        can_reveal = bool(target and (hist.exists(target) or hist.exists(Path(target).parent)))
        can_redo = bool(self.on_reconvert and any(hist.exists(r.get("source")) for r in recs))
        return {"open": can_open, "reveal": can_reveal, "reconvert": can_redo, "remove": bool(recs)}

    def _popup(self, x, y):
        for key, on in self.menu_states().items():
            self.menu.entryconfigure(self.menu_index[key], state="normal" if on else "disabled")
        try:
            self.menu.tk_popup(x, y)
        finally:
            self.menu.grab_release()

    def open_selected(self):
        recs = self.selected()
        if not recs:
            return
        rec = recs[0]
        path = open_path(rec)
        if not path or not hist.exists(path):
            self.bell()
            self._flash(t("Fajl više ne postoji: {name}", name=Path(path or "?").name), error=True)
            return
        try:
            _startfile(path)
        except OSError as e:
            self._flash(t("Fajl ne može da se otvori: {err}", err=e), error=True)

    def reveal_selected(self):
        recs = self.selected()
        if not recs:
            return
        path = open_path(recs[0]) or recs[0].get("source")
        try:
            _reveal(path)
        except OSError:
            self.bell()
            self._flash(t("Ni fajl ni njegova fascikla više ne postoje."), error=True)

    def reconvert_selected(self):
        if not self.on_reconvert:
            return
        recs = [r for r in self.selected() if hist.exists(r.get("source"))]
        if not recs:
            self.bell()
            self._flash(t("Originalni fajl više ne postoji, pa ne može ponovo da se konvertuje."), error=True)
            return
        try:
            added = self.on_reconvert(recs)
        except Exception as e:
            log.exception("Ponovna konverzija iz istorije nije uspela")
            self._flash(t("Fajlovi ne mogu da se dodaju: {err}", err=e), error=True)
            return
        if added:
            self._flash(t("Dodato u listu za konverziju: {n}", n=added))
        elif added is not None:
            self._flash(t("Ništa nije dodato: fajlovi su već na listi ili konverzija još traje."), error=True)

    def remove_selected(self):
        recs = self.selected()
        if not recs:
            return
        try:
            n = self.history.remove(r["id"] for r in recs)
        except OSError as e:
            self._flash(t("Istorija ne može da se izmeni: {err}", err=e), error=True)
            return
        self.refresh()
        self._flash(t("Uklonjeno iz istorije: {n}", n=n))

    def clear_all(self):
        n = self.history.count()
        if not n:
            return
        if not self.confirm(t("Obriši istoriju"),
                            t("Obrisati celu istoriju? Broj zapisa: {n}.\n\nKonvertovani fajlovi ostaju gde jesu; "
                              "briše se samo spisak.", n=n)):
            return
        try:
            self.history.clear()
        except OSError as e:
            self._flash(t("Istorija ne može da se obriše: {err}", err=e), error=True)
            return
        self.refresh()
        self._flash(t("Istorija je obrisana."))

    def close(self):
        try:
            s = load_settings()  # ceo fajl, da ne pregazimo podešavanja glavnog prozora
            s.update({"istorija_status": self.status_filter, "istorija_period": self.period_filter,
                      "istorija_prozor": f"{self.winfo_width()}x{self.winfo_height()}"})
            save_settings(s)
        except Exception:
            log.exception("Podešavanja istorije nisu sačuvana")
        for job in (self._watch_job, self._search_job, self._flash_job):
            if job:
                try:
                    self.after_cancel(job)
                except tk.TclError:
                    pass
        for key, win in list(_open_windows.items()):
            if win is self:
                del _open_windows[key]
        self.destroy()


def open_history(parent, on_reconvert=None, history: hist.History | None = None) -> HistoryWindow:
    """Otvori prozor „Istorija“ ili, ako je već otvoren, samo ga podigni i osveži."""
    key = str(parent)
    win = _open_windows.get(key)
    if win is not None and win.winfo_exists():
        win.on_reconvert = on_reconvert or win.on_reconvert
        win.deiconify()
        win.lift()
        win.focus_force()
        win.refresh()
        return win
    win = HistoryWindow(parent, history, on_reconvert)
    _open_windows[key] = win
    return win
