"""Kartice „Vodeni žig“, „Brojevi strana“ i „Zaštita“ za prozor PDF alata (#07).

    import stamp_ui
    stamp_ui.register()                 # pre tools_window.open_tools(...)
    stamp_ui.add_to(win)                # ili na već otvoren prozor

Svaka kartica ima listu fajlova, opcije i mali pregled prve strane uživo. Novi
fajl dobija nastavak („_žig“, „_numerisano“, „_zaštićeno“, „_otključano“) i čuva
se pored originala. Opcija „Primeni i posle konverzije u PDF“ upisuje zig_posle_*
u podešavanja; glavni prozor tada posle Office → PDF zove
pdf_stamp.apply_after_convert(pdf). AfterConvertBadge je mali red za glavni prozor
koji pokazuje šta je uključeno.
"""

from __future__ import annotations

import base64
import sys
import tkinter as tk
from pathlib import Path
from tkinter import colorchooser, filedialog, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pdf_stamp as ps  # noqa: E402
import pdf_tools as pt  # noqa: E402
import tools_window as tw  # noqa: E402
import ui_common as ui  # noqa: E402
from applog import log  # noqa: E402
from i18n import t  # noqa: E402
from ui_common import C, FlatButton, Segmented, px  # noqa: E402

ICONS = {"zig": "", "brojevi": "", "zastita": ""}
COLORS = (("#808080", "Siva"), ("#C62F2F", "Crvena"), ("#3157D5", "Plava"), ("#1E2430", "Crna"))
_ROWS = ("gore", "centar", "dole")
_COLS = ("levo", "centar", "desno")


def register():
    """Kartice za svaki prozor PDF alata otvoren posle ovog poziva."""
    tw.register_tool("zig", t("Vodeni žig"), VodeniZig, ICONS["zig"])
    tw.register_tool("brojevi", t("Brojevi strana"), BrojeviStrana, ICONS["brojevi"])
    tw.register_tool("zastita", t("Zaštita"), Zastita, ICONS["zastita"])


def add_to(win: tw.ToolsWindow):
    win.add_tool("zig", t("Vodeni žig"), VodeniZig, ICONS["zig"])
    win.add_tool("brojevi", t("Brojevi strana"), BrojeviStrana, ICONS["brojevi"])
    win.add_tool("zastita", t("Zaštita"), Zastita, ICONS["zastita"])


# ====================================================================== sitni delovi

def _label(parent, text, bold=True):
    return tk.Label(parent, text=text, font=(ui.FONT, 10, "bold" if bold else "normal"), bg=C["bg"], fg=C["text"],
                    anchor="w")


def _entry(parent, var, width=28, show=None):
    return tk.Entry(parent, textvariable=var, font=(ui.FONT, 10), relief="solid", bd=1, width=width,
                    show=show or "")


def _check(parent, text, var, command):
    return tk.Checkbutton(parent, text=text, variable=var, font=(ui.FONT, 10), bg=C["bg"], fg=C["text"],
                          activebackground=C["bg"], selectcolor=C["card"], cursor="hand2", command=command,
                          anchor="w")


class Slider(tk.Frame):
    """Klizač sa vrednošću desno; fmt(v) -> tekst."""

    def __init__(self, parent, from_, to, value, on_change, fmt=str, length=150):
        super().__init__(parent, bg=C["bg"])
        self.on_change, self.fmt = on_change, fmt
        self.var = tk.IntVar(value=int(value))
        self.scale = tk.Scale(self, from_=from_, to=to, orient="horizontal", showvalue=False, variable=self.var,
                              length=px(length), bg=C["accent"], troughcolor="#E3E7F0",
                              activebackground=C["accent_hover"],
                              highlightthickness=0, bd=0, sliderrelief="flat", sliderlength=px(16),
                              width=px(10), command=lambda v: self._changed())
        self.scale.pack(side="left")
        self.value = tk.Label(self, font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], width=11, anchor="w")
        self.value.pack(side="left", padx=(px(6), 0))
        self.value.configure(text=fmt(self.var.get()))

    def _changed(self):
        self.value.configure(text=self.fmt(self.var.get()))
        self.on_change(self.var.get())

    def get(self) -> int:
        return self.var.get()

    def set(self, v):
        self.var.set(int(v))
        self.value.configure(text=self.fmt(self.var.get()))


class PositionGrid(tk.Canvas):
    """Mala strana sa tačkama 3 × 3; klik bira položaj („gore-levo“, „centar“…).
    allowed = dozvoljeni ključevi; ostale tačke se ne crtaju."""

    def __init__(self, parent, value: str, allowed, on_change, cell=22):
        self.cell = px(cell)
        super().__init__(parent, width=self.cell * 3 + px(8), height=self.cell * 3 + px(8), bg=C["bg"],
                         highlightthickness=0, cursor="hand2")
        self.allowed, self.value, self.on_change = tuple(allowed), value, on_change
        self.enabled = True
        self.bind("<Button-1>", self._click)
        self._draw()

    @staticmethod
    def key(r: str, c: str) -> str:
        return "centar" if r == c == "centar" else f"{r}-{c}"

    def _draw(self):
        self.delete("all")
        o, s = px(4), self.cell
        self.create_rectangle(o, o, o + 3 * s, o + 3 * s, fill=C["card"], outline=C["border"])
        for i, r in enumerate(_ROWS):
            for j, c in enumerate(_COLS):
                k = self.key(r, c)
                if k not in self.allowed:
                    continue
                x, y, rad = o + s * j + s / 2, o + s * i + s / 2, px(4 if k == self.value else 3)
                on = k == self.value and self.enabled
                self.create_oval(x - rad, y - rad, x + rad, y + rad, outline="",
                                 fill=C["accent"] if on else ("#B8C2D8" if self.enabled else "#E3E7F0"))

    def _click(self, e):
        if not self.enabled:
            return
        o, s = px(4), self.cell
        i, j = int((e.y - o) // s), int((e.x - o) // s)
        if 0 <= i < 3 and 0 <= j < 3:
            k = self.key(_ROWS[i], _COLS[j])
            if k in self.allowed and k != self.value:
                self.value = k
                self._draw()
                self.on_change(k)

    def set_enabled(self, on: bool):
        self.enabled = on
        self.configure(cursor="hand2" if on else "arrow")
        self._draw()


# ====================================================================== zajednička osnova

class _StampTool(tk.Frame):
    TITLE = SUB = SUFFIX = ""
    KEY = ""            # zig | brojevi | zastita (i deo ključa zig_posle_*)
    OP = ""             # vrsta pregleda za pdf_stamp.preview_png
    GO = ""

    def __init__(self, parent, win: tw.ToolsWindow):
        super().__init__(parent, bg=C["bg"])
        self.win = win
        self.files: dict[str, Path] = {}
        self.results: dict[str, Path] = {}
        self._pending: dict = {}
        self._job = None
        self._src: tuple[Path, bytes | None, int, str] | None = None   # (putanja, mali PDF, strana, greška)
        self._photo = None
        self.s = {k: win.setting(k, v) for k, v in ps.DEFAULTS.items()}

        tw.heading(self, t(self.TITLE), t(self.SUB))
        tw.DropZone(self, win, t("Prevuci PDF-ove ovde"), self.add_files, height=56).pack(fill="x")
        mid = tk.Frame(self, bg=C["bg"])
        mid.pack(fill="both", expand=True, pady=(px(10), 0))
        prev = tk.Frame(mid, bg=C["card"], highlightthickness=1, highlightbackground=C["border"], width=px(150))
        prev.pack(side="right", fill="y", padx=(px(10), 0))
        prev.pack_propagate(False)
        tk.Label(prev, text=t("PREGLED"), font=(ui.FONT, 8, "bold"), bg=C["card"], fg=C["muted"],
                 anchor="w").pack(fill="x", padx=px(8), pady=(px(5), 0))
        self.canvas = tk.Canvas(prev, bg=C["card"], highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", lambda e: self.schedule_preview())
        card, self.tree = tw.file_tree(mid, win, [("file", t("FAJL"), 230, True), ("pages", t("STRANA"), 60, False),
                                                  ("result", t("REZULTAT"), 190, True)], self.add_files)
        card.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Delete>", lambda e: self._remove())
        self.tree.bind("<Double-1>", self._reveal_row)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.schedule_preview())

        self.opts = tk.Frame(self, bg=C["bg"])
        self.opts.pack(fill="x", pady=(px(10), 0))
        self.build_options(self.opts)

        bar = tw.option_row(self)
        self.after_var = tk.BooleanVar(value=bool(self.s.get(f"zig_posle_{self.KEY}")))
        self.after_check = _check(bar, t("Primeni i posle konverzije u PDF"), self.after_var, self._on_after)
        self.after_check.pack(side="left")
        self.btn_go = FlatButton(bar, t(self.GO), self._go, primary=True)
        self.btn_go.pack(side="right")
        FlatButton(bar, t("Ukloni"), self._remove).pack(side="right", padx=(0, px(8)))
        self._refresh()

    # ------------------------------------------------------------ za podklase

    def build_options(self, parent):
        raise NotImplementedError

    def params(self) -> dict:
        """Parametri za posao; baca ToolError kad unos ne valja."""
        raise NotImplementedError

    def preview_params(self) -> tuple[str, dict]:
        return self.OP, self.params()

    def process(self, src: Path, dst: Path, params: dict, progress) -> Path:
        raise NotImplementedError

    def suffix(self) -> str:
        return t(self.SUFFIX)

    def decorate(self, x0, y0, x1, y1):
        """Crtanje preko sličice (npr. katanac)."""

    def reserve(self) -> int:
        """Prostor ispod sličice za opis (px)."""
        return 0

    # ------------------------------------------------------------ podešavanja

    def set(self, key: str, value):
        """Zapamti opciju (upis u fajl ide odloženo) i osveži pregled."""
        self.s[key] = value
        self._pending[key] = value
        self.schedule_preview()

    def flush(self):
        if self._pending:
            s = ui.load_settings()
            s.update(self._pending)
            ui.save_settings(s)
            self._pending.clear()

    def _on_after(self):
        on = self.after_var.get()
        if on:
            try:
                self.params()
            except pt.ToolError as e:
                self.after_var.set(False)
                self.win.set_status(str(e), "err")
                return
        self.set(f"zig_posle_{self.KEY}", on)
        self.flush()
        self.win.set_status(t("Uključeno: posle svake konverzije u PDF.") if on else
                            t("Isključeno za konverziju u PDF."), "ok" if on else "muted")

    # ------------------------------------------------------------ fajlovi

    def add_files(self, paths: list[Path]):
        known = set(self.files.values())
        for p in paths:
            p = p.resolve()
            if p in known:
                continue
            try:
                pages, tag = str(self.count_pages(p)), ()
            except pt.ToolError as e:
                pages, tag = "—", ("error",)
                self.win.set_status(str(e), "err")
            iid = self.tree.insert("", "end", values=(p.name, pages, ""), tags=tag)
            self.files[iid] = p
            known.add(p)
        self._refresh()
        self.schedule_preview()

    def count_pages(self, p: Path) -> int:
        return pt.page_count(p)

    def _remove(self):
        if self.win.busy():
            return
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.files.pop(iid, None)
        self._refresh()
        self.schedule_preview()

    def _reveal_row(self, _=None):
        sel = self.tree.selection()
        if sel:
            self.win.reveal(self.results.get(sel[0]) or self.files.get(sel[0]))

    def _refresh(self):
        self.btn_go.set_enabled(bool(self.files))

    def _set_result(self, iid: str, text: str, tag: str, path: Path | None = None):
        if self.tree.exists(iid):
            self.tree.set(iid, "result", text)
            self.tree.item(iid, tags=(tag,) if tag else ())
        if path:
            self.results[iid] = path

    def preview_file(self) -> Path | None:
        sel = [i for i in self.tree.selection() if i in self.files]
        kids = self.tree.get_children()
        return self.files[sel[0]] if sel else (self.files[kids[0]] if kids else None)

    # ------------------------------------------------------------ pregled

    def schedule_preview(self, delay: int = 200):
        if self._job:
            self.after_cancel(self._job)
        self._job = self.after(delay, self.render_preview)

    def render_preview(self):
        self._job = None
        if not self.winfo_exists():
            return
        if self.win.busy():  # PyMuPDF iz dva thread-a istovremeno nije bezbedan
            self.schedule_preview(500)
            return
        self.flush()
        cv = self.canvas
        cv.delete("all")
        w, h = cv.winfo_width(), cv.winfo_height()
        if w < 20 or h < 20:
            return
        path = self.preview_file()
        if path is None:
            self._note(t("Dodaj PDF da vidiš pregled."))
            return
        if self._src is None or self._src[0] != path:
            try:
                data, count = ps.preview_source(path)
                self._src = (path, data, count, "")
            except pt.ToolError as e:
                self._src = (path, None, 0, str(e))
        _, data, count, err = self._src
        if data is None:
            self._note(err, locked=True)
            return
        err, box = "", (w - px(16), h - px(16) - self.reserve())
        try:
            op, params = self.preview_params()
            png = ps.preview_png(data, op, params, box, count)
        except pt.ToolError as e:
            err = str(e)
            png = ps.preview_png(data, "", {}, box, count)
        except Exception:
            log.exception("Pregled nije uspeo")
            self._note(t("Pregled nije dostupan."))
            return
        self._photo = tk.PhotoImage(master=cv, data=base64.b64encode(png).decode("ascii"))
        pw, ph = self._photo.width(), self._photo.height()
        x0, y0 = (w - pw) // 2, (h - self.reserve() - ph) // 2
        cv.create_rectangle(x0 - 1, y0 - 1, x0 + pw, y0 + ph, outline=C["border"])
        cv.create_image(x0, y0, image=self._photo, anchor="nw")
        self.decorate(x0, y0, x0 + pw, y0 + ph)
        if err:
            cv.create_rectangle(px(4), y0 + ph // 2 - px(18), w - px(4), y0 + ph // 2 + px(18), fill=C["card"],
                                outline=C["err"])
            cv.create_text(w / 2, y0 + ph / 2, text=err, width=w - px(16), justify="center", font=(ui.FONT, 8),
                           fill=C["err"])

    def _note(self, text: str, locked: bool = False):
        cv = self.canvas
        w, h = cv.winfo_width(), cv.winfo_height()
        if locked and ui.ICON_FONT:
            cv.create_text(w / 2, h / 2 - px(22), text=ICONS["zastita"], font=(ui.ICON_FONT, 20), fill=C["muted"])
        cv.create_text(w / 2, h / 2 + (px(8) if locked else 0), text=text, width=w - px(16), justify="center",
                       font=(ui.FONT, 9), fill=C["muted"])

    # ------------------------------------------------------------ posao

    def _go(self):
        if not self.files or self.win.busy():
            return
        try:
            params = self.params()
        except pt.ToolError as e:
            self.win.set_status(str(e), "err")
            return
        self.flush()
        todo = [(iid, self.files[iid]) for iid in self.tree.get_children()]
        suffix = self.suffix()
        for iid, _ in todo:
            self._set_result(iid, t("Čeka"), "")

        def work(job: tw.Job):
            ok, last = 0, None
            total = len(todo) * 100
            for k, (iid, src) in enumerate(todo):
                text = t("Obrađujem {d} od {n}: {name}", d=k + 1, n=len(todo), name=src.name)
                job.progress(k * 100, total, text)
                job.ui(self._set_result, iid, t("Radim…"), "")
                try:
                    dst = pt.unique_path(src.with_name(f"{src.stem}_{suffix}.pdf"))
                    self.process(src, dst, params,
                                 lambda d, n: job.progress(k * 100 + 100 * d // max(n, 1), total))
                except pt.Cancelled:
                    raise
                except Exception as e:
                    if not isinstance(e, pt.ToolError):
                        log.exception("Obrada nije uspela: %s", src)
                    job.ui(self._set_result, iid, f"✕ {e}", "error")
                    continue
                ok += 1
                last = dst
                job.ui(self._set_result, iid, f"✓ {dst.name}", "done", dst)
            job.progress(total, total)
            return ok, last

        def done(res):
            ok, last = res
            if ok == len(todo):
                self.win.set_status(t("Gotovo! Novi fajlovi su pored originala. Dvoklik na red otvara fasciklu."),
                                    "ok", reveal=last)
            else:
                self.win.set_status(t("Završeno: {ok} od {n}. Za greške vidi kolonu REZULTAT.", ok=ok, n=len(todo)),
                                    "err" if not ok else "ok", reveal=last)

        self.win.run(work, done, t("Radim…"))


# ====================================================================== Vodeni žig

class VodeniZig(_StampTool):
    TITLE, KEY, GO, SUFFIX = "Vodeni žig", "zig", "Dodaj žig", "žig"  # i18n: ne
    SUB = "Tekst ili slika preko svake strane. Novi fajl dobija nastavak „_žig“; original se ne menja."  # i18n: ne

    def build_options(self, o):
        s = self.s
        o.columnconfigure(1, weight=1)
        _label(o, t("Vrsta:")).grid(row=0, column=0, sticky="w")
        self.kind_seg = Segmented(o, [("tekst", t("Tekst")), ("slika", t("Slika"))], s["zig_vrsta"], self._on_kind)
        self.kind_seg.grid(row=0, column=1, sticky="w", padx=(px(10), 0))

        # tekst / slika: isti red, menja se sadržaj
        self.text_row = tk.Frame(o, bg=C["bg"])
        self.text_var = tk.StringVar(value=s["zig_tekst"])
        self.text_var.trace_add("write", lambda *a: self.set("zig_tekst", self.text_var.get()))
        _entry(self.text_row, self.text_var, 18).pack(side="left", fill="x", expand=True)
        self.swatches = tk.Canvas(self.text_row, height=px(22), width=px(26) * (len(COLORS) + 1), bg=C["bg"],
                                  highlightthickness=0, cursor="hand2")
        self.swatches.pack(side="left", padx=(px(10), 0))
        self.swatches.on_theme_change = self._paint_swatches   # boje žiga su prave boje, ne boje teme
        self.swatches.bind("<Button-1>", self._pick_color)
        self.image_row = tk.Frame(o, bg=C["bg"])
        FlatButton(self.image_row, t("Izaberi sliku…"), self._pick_image).pack(side="left")
        self.image_label = tk.Label(self.image_row, font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w")
        self.image_label.pack(side="left", padx=(px(8), 0), fill="x", expand=True)
        self.content_label = _label(o, "")
        self.content_label.grid(row=1, column=0, sticky="w", pady=(px(8), 0))

        _label(o, t("Veličina:")).grid(row=2, column=0, sticky="w", pady=(px(8), 0))
        self.size = Slider(o, 0, 150, 0, self._on_size)
        self.size.grid(row=2, column=1, sticky="w", padx=(px(10), 0), pady=(px(8), 0))
        _label(o, t("Providnost:")).grid(row=3, column=0, sticky="w", pady=(px(8), 0))
        Slider(o, 0, 95, s["zig_providnost"], lambda v: self.set("zig_providnost", v), lambda v: f"{v} %"
               ).grid(row=3, column=1, sticky="w", padx=(px(10), 0), pady=(px(8), 0))

        # desno: položaj
        right = tk.Frame(o, bg=C["bg"])
        right.grid(row=0, column=2, rowspan=4, sticky="ne", padx=(px(16), 0))
        _label(right, t("Položaj:")).pack(anchor="w")
        self.text_pos = Segmented(right, [("centar", t("Centar")), ("dijagonalno", t("Dijagonalno")),
                                          ("ponovljeno", t("Ponovljeno"))], s["zig_pozicija"],
                                  lambda v: self.set("zig_pozicija", v))
        self.image_pos = tk.Frame(right, bg=C["bg"])
        img_pos = s["zig_slika_pozicija"]
        self.grid_pos = PositionGrid(self.image_pos, img_pos if img_pos != "ponovljeno" else "centar",
                                     [p for p in ps.IMAGE_POSITIONS if p != "ponovljeno"], self._on_grid)
        self.grid_pos.pack(side="left")
        self.tile_var = tk.BooleanVar(value=img_pos == "ponovljeno")
        _check(self.image_pos, t("Ponovi po celoj strani"), self.tile_var, self._on_tile
               ).pack(side="left", padx=(px(8), 0), anchor="n")
        self.behind_var = tk.BooleanVar(value=bool(s["zig_iza"]))
        _check(right, t("Iza sadržaja strane"), self.behind_var, lambda: self.set("zig_iza", self.behind_var.get())
               ).pack(anchor="w", side="bottom")
        self._paint_swatches()
        self._on_kind(s["zig_vrsta"], save=False)
        self._on_tile(save=False)

    def _on_kind(self, kind, save=True):
        if save:
            self.set("zig_vrsta", kind)
        img = kind == "slika"
        (self.text_row if img else self.image_row).grid_forget()
        (self.image_row if img else self.text_row).grid(row=1, column=1, sticky="we", padx=(px(10), 0),
                                                        pady=(px(8), 0))
        self.content_label.configure(text=t("Slika:") if img else t("Tekst:"))
        (self.text_pos if img else self.image_pos).pack_forget()
        (self.image_pos if img else self.text_pos).pack(anchor="w", pady=(px(4), px(8)))
        if img:
            self.size.scale.configure(from_=5, to=100)
            self.size.fmt = lambda v: f"{v} %"
            self.size.set(self.s["zig_slika_velicina"])
            path = self.s["zig_slika"]
            self.image_label.configure(text=Path(path).name if path else t("Slika nije izabrana."))
        else:
            self.size.scale.configure(from_=0, to=150)
            self.size.fmt = lambda v: t("automatski") if not v else f"{v} pt"
            self.size.set(self.s["zig_velicina"] or 0)

    def _on_size(self, v):
        self.set("zig_slika_velicina" if self.s["zig_vrsta"] == "slika" else "zig_velicina", v)

    def _on_grid(self, pos):
        self.set("zig_slika_pozicija", pos)

    def _on_tile(self, save=True):
        tile = self.tile_var.get()
        self.grid_pos.set_enabled(not tile)
        if save:
            self.set("zig_slika_pozicija", "ponovljeno" if tile else self.grid_pos.value)

    def _paint_swatches(self):
        cv, d = self.swatches, px(26)
        cv.delete("all")
        cur = str(self.s["zig_boja"]).upper()
        known = [c for c, _ in COLORS]
        for i, color in enumerate(known + [cur if cur not in known else None]):
            x, y, r = i * d + d / 2, px(11), px(8)
            if color is None:  # dugme za drugu boju
                cv.create_text(x, y, text="…", font=(ui.FONT, 10, "bold"), fill=C["muted"])
                continue
            on = color.upper() == cur
            if on:
                cv.create_oval(x - r - 3, y - r - 3, x + r + 3, y + r + 3, outline=C["accent"], width=2)
            cv.create_oval(x - r, y - r, x + r, y + r, fill=color, outline=C["border"])

    def _pick_color(self, e):
        i = int(e.x // px(26))
        if i < len(COLORS):
            color = COLORS[i][0]
        else:
            color = colorchooser.askcolor(color=self.s["zig_boja"], parent=self.win, title=t("Boja žiga"))[1]
            if not color:
                return
        self.set("zig_boja", color.upper())
        self._paint_swatches()

    def _pick_image(self):
        f = filedialog.askopenfilename(parent=self.win, title=t("Izaberi sliku za žig"),
                                       filetypes=[(t("Slike"), "*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff *.webp")])
        if f:
            self.set("zig_slika", f)
            self.image_label.configure(text=Path(f).name)

    def params(self) -> dict:
        if self.s["zig_vrsta"] == "slika":
            p = ps.image_params(self.s)
            if not p["image"] or not Path(p["image"]).is_file():
                raise pt.ToolError(t("Izaberi sliku za žig."))
            return p
        p = ps.text_params(self.s)
        if not p["text"].strip():
            raise pt.ToolError(t("Upiši tekst vodenog žiga."))
        return p

    def preview_params(self):
        p = self.params()
        if self.s["zig_vrsta"] == "slika":
            p = {**p, "image": self._image_bytes(p["image"])}
            return "slika", p
        return "tekst", p

    def _image_bytes(self, path: str) -> bytes:
        cache = getattr(self, "_img_cache", None)
        if not cache or cache[0] != path:
            self._img_cache = cache = (path, Path(path).read_bytes())
        return cache[1]

    def process(self, src, dst, params, progress):
        if "image" in params:
            return ps.add_image_watermark(src, dst, progress=progress, **params)
        return ps.add_text_watermark(src, dst, progress=progress, **params)


# ====================================================================== Brojevi strana

class BrojeviStrana(_StampTool):
    TITLE, KEY, GO, SUFFIX, OP = "Brojevi strana", "brojevi", "Numeriši", "numerisano", "brojevi"  # i18n: ne
    SUB = "Broj na svakoj strani; {n} je broj strane, {N} ukupan broj. Novi fajl dobija nastavak „_numerisano“."  # i18n: ne

    def build_options(self, o):
        s = self.s
        _label(o, t("Format:")).grid(row=0, column=0, sticky="w")
        fmt = s["zig_brojevi_format"]
        self.fmt_var = tk.StringVar(value=t(fmt) if fmt == ps.DEFAULT_FORMAT else fmt)
        self.fmt_var.trace_add("write", lambda *a: self.set("zig_brojevi_format", self.fmt_var.get()))
        ttk.Combobox(o, textvariable=self.fmt_var, values=[t(f) for f in ps.NUMBER_FORMATS], width=24,
                     font=(ui.FONT, 10)).grid(row=0, column=1, sticky="w", padx=(px(10), 0))

        _label(o, t("Počni od:")).grid(row=1, column=0, sticky="w", pady=(px(8), 0))
        row = tk.Frame(o, bg=C["bg"])
        row.grid(row=1, column=1, sticky="w", padx=(px(10), 0), pady=(px(8), 0))
        self.start_var = tk.StringVar(value=str(s["zig_brojevi_od"]))
        self.start_var.trace_add("write", lambda *a: self.set("zig_brojevi_od", self.start_var.get().strip()))
        tk.Spinbox(row, from_=0, to=99999, width=6, textvariable=self.start_var, font=(ui.FONT, 10),
                   relief="solid", bd=1).pack(side="left")
        self.skip_var = tk.BooleanVar(value=bool(s["zig_brojevi_bez_prve"]))
        _check(row, t("Bez broja na prvoj strani"), self.skip_var,
               lambda: self.set("zig_brojevi_bez_prve", self.skip_var.get())).pack(side="left", padx=(px(12), 0))

        _label(o, t("Veličina:")).grid(row=2, column=0, sticky="w", pady=(px(8), 0))
        Slider(o, 6, 28, s["zig_brojevi_velicina"], lambda v: self.set("zig_brojevi_velicina", v),
               lambda v: f"{v} pt").grid(row=2, column=1, sticky="w", padx=(px(10), 0), pady=(px(8), 0))

        right = tk.Frame(o, bg=C["bg"])
        right.grid(row=0, column=2, rowspan=3, sticky="ne", padx=(px(24), 0))
        _label(right, t("Položaj:")).pack(anchor="w")
        PositionGrid(right, s["zig_brojevi_pozicija"], ps.NUMBER_POSITIONS,
                     lambda v: self.set("zig_brojevi_pozicija", v)).pack(anchor="w", pady=(px(4), 0))

    def params(self) -> dict:
        p = ps.number_params(self.s)
        try:
            p["start"] = int(str(p["start"]).strip())
        except ValueError:
            raise pt.ToolError(t("Početni broj mora biti ceo broj.")) from None
        ps.page_labels(2, p["fmt"], p["start"], p["skip_first"])  # provera formata
        return p

    def process(self, src, dst, params, progress):
        return ps.add_page_numbers(src, dst, progress=progress, **params)


# ====================================================================== Zaštita

class Zastita(_StampTool):
    TITLE, KEY, OP = "Zaštita lozinkom", "zastita", ""  # i18n: ne
    SUB = "AES-256. Lozinka vlasnika služi za kasniju promenu dozvola ili uklanjanje zaštite."  # i18n: ne

    def __init__(self, parent, win):
        self.mode = "zastiti"
        self.GO = "Zaštiti"  # i18n: ne
        super().__init__(parent, win)

    def build_options(self, o):
        s = self.s
        _label(o, t("Radnja:")).grid(row=0, column=0, sticky="w")
        self.mode_seg = Segmented(o, [("zastiti", t("Zaštiti lozinkom")), ("ukloni", t("Ukloni zaštitu"))], self.mode,
                                  self._on_mode)
        self.mode_seg.grid(row=0, column=1, columnspan=2, sticky="w", padx=(px(10), 0))
        self.user_var, self.owner_var, self.pw_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
        for v in (self.user_var, self.owner_var, self.pw_var):
            v.trace_add("write", lambda *a: self._on_password())

        self.protect_box = tk.Frame(o, bg=C["bg"])
        b = self.protect_box
        _label(b, t("Lozinka za otvaranje:")).grid(row=0, column=0, sticky="w")
        self.e_user = _entry(b, self.user_var, 22, "•")
        self.e_user.grid(row=0, column=1, sticky="w", padx=(px(10), 0))
        tk.Label(b, text=t("opciono"), font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"]).grid(row=0, column=2, sticky="w",
                                                                                           padx=(px(6), 0))
        _label(b, t("Lozinka vlasnika:")).grid(row=1, column=0, sticky="w", pady=(px(8), 0))
        self.e_owner = _entry(b, self.owner_var, 22, "•")
        self.e_owner.grid(row=1, column=1, sticky="w", padx=(px(10), 0), pady=(px(8), 0))
        self.show_var = tk.BooleanVar(value=False)
        _check(b, t("Prikaži"), self.show_var, self._on_show).grid(row=1, column=2, sticky="w", padx=(px(6), 0),
                                                                   pady=(px(8), 0))
        perms = tk.Frame(b, bg=C["bg"])
        perms.grid(row=2, column=0, columnspan=3, sticky="w", pady=(px(8), 0))
        self.perm_vars = {}
        for key, text in (("zig_zastita_stampa", t("Dozvoli štampu")),
                          ("zig_zastita_kopiranje", t("Dozvoli kopiranje teksta")),
                          ("zig_zastita_izmene", t("Dozvoli izmene"))):
            var = self.perm_vars[key] = tk.BooleanVar(value=bool(s[key]))
            _check(perms, text, var, lambda k=key, v=var: self._on_perm(k, v.get())).pack(side="left",
                                                                                          padx=(0, px(14)))

        self.unprotect_box = tk.Frame(o, bg=C["bg"])
        u = self.unprotect_box
        _label(u, t("Lozinka:")).grid(row=0, column=0, sticky="w")
        self.e_pw = _entry(u, self.pw_var, 22, "•")
        self.e_pw.grid(row=0, column=1, sticky="w", padx=(px(10), 0))
        tk.Label(u, text=t("Ako PDF ima ograničenja (štampa, kopiranje), upiši lozinku vlasnika."),
                 font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w", justify="left"
                 ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(px(6), 0))
        self._on_mode(self.mode, initial=True)

    def _on_mode(self, mode, initial=False):
        self.mode = mode
        prot = mode == "zastiti"
        (self.unprotect_box if prot else self.protect_box).grid_forget()
        (self.protect_box if prot else self.unprotect_box).grid(row=1, column=0, columnspan=3, sticky="w",
                                                                pady=(px(10), 0))
        if not initial:
            self.btn_go.set_text(t("Zaštiti") if prot else t("Ukloni zaštitu"))
            if prot:
                self.after_check.pack(side="left")
            else:
                self.after_check.pack_forget()
            self.schedule_preview()

    def _on_show(self):
        for e in (self.e_user, self.e_owner, self.e_pw):
            e.configure(show="" if self.show_var.get() else "•")

    def _on_perm(self, key, value):
        self.set(key, value)
        self._reseal()

    def _on_password(self):
        self._reseal()
        self.schedule_preview()

    def _reseal(self):
        """Dok je uključena primena posle konverzije, sačuvane lozinke prate unos."""
        if self.after_var.get() and self.mode == "zastiti":
            try:
                self.params()
            except pt.ToolError:
                return
            self.set("zig_posle_lozinke", ps.seal({"user": self.user_var.get(), "owner": self.owner_var.get()}))

    def _on_after(self):
        super()._on_after()
        if self.after_var.get():
            self.set("zig_posle_lozinke", ps.seal({"user": self.user_var.get(), "owner": self.owner_var.get()}))
            self.win.set_status(t("Uključeno: posle svake konverzije u PDF. Lozinke su sačuvane šifrovane "
                                  "za tvoj Windows nalog."), "ok")
        else:
            self.set("zig_posle_lozinke", "")
        self.flush()

    def count_pages(self, p: Path):
        info = ps.protection_info(p)
        return "🔒" if info["needs_pass"] else info["pages"]

    def suffix(self) -> str:
        return t("zaštićeno") if self.mode == "zastiti" else t("otključano")

    def params(self) -> dict:
        if self.mode == "ukloni":
            if not self.pw_var.get():
                raise pt.ToolError(t("Upiši lozinku."))
            return {"password": self.pw_var.get()}
        user, owner = self.user_var.get(), self.owner_var.get()
        if not owner:
            raise pt.ToolError(t("Upiši lozinku vlasnika (za dozvole)."))
        if user and user == owner:
            raise pt.ToolError(t("Lozinka za otvaranje i lozinka vlasnika moraju biti različite."))
        return {"user_pw": user or None, "owner_pw": owner,
                "allow_print": self.perm_vars["zig_zastita_stampa"].get(),
                "allow_copy": self.perm_vars["zig_zastita_kopiranje"].get(),
                "allow_edit": self.perm_vars["zig_zastita_izmene"].get()}

    def preview_params(self):
        return "", {}

    def process(self, src, dst, params, progress):
        if "password" in params:
            return ps.unprotect(src, dst, progress=progress, **params)
        return ps.protect(src, dst, progress=progress, **params)

    def decorate(self, x0, y0, x1, y1):
        cv = self.canvas
        if self.mode == "zastiti":
            yes = lambda k: t("da") if self.perm_vars[k].get() else t("ne")  # noqa: E731
            lines = [t("Otvaranje: {v}", v=t("lozinka") if self.user_var.get() else t("slobodno")),
                     t("Štampa: {v}", v=yes("zig_zastita_stampa")),
                     t("Kopiranje: {v}", v=yes("zig_zastita_kopiranje")),
                     t("Izmene: {v}", v=yes("zig_zastita_izmene"))]
        else:
            info = ps.protection_info(self._src[0]) if self._src else {"encrypted": False}
            lines = [t("Zaštićen") if info["encrypted"] else t("Nije zaštićen")]
            if info["encrypted"]:
                lines += [t("Štampa: {v}", v=t("da") if info["print"] else t("ne")),
                          t("Kopiranje: {v}", v=t("da") if info["copy"] else t("ne")),
                          t("Izmene: {v}", v=t("da") if info["edit"] else t("ne"))]
        r = px(14)
        cx, cy = x1 - r - px(4), y0 + r + px(4)
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, fill=C["accent"] if self.mode == "zastiti" else C["muted"],
                       outline="")
        cv.create_text(cx, cy, text=ICONS["zastita"] if ui.ICON_FONT else "🔒",
                       font=(ui.ICON_FONT or ui.FONT, 11), fill="#FFFFFF")
        for i, s in enumerate(lines):
            cv.create_text(px(8), y1 + px(6) + px(15) * i, text=s, anchor="nw", font=(ui.FONT, 8), fill=C["text"])

    def reserve(self) -> int:
        return px(15) * 4 + px(8)


# ====================================================================== red za glavni prozor

class AfterConvertBadge(tk.Frame):
    """„Posle konverzije u PDF: vodeni žig, brojevi strana · Podesi“. Sakriven kad ništa nije uključeno;
    refresh() posle zatvaranja prozora alata."""

    def __init__(self, parent, open_settings, bg=None):
        super().__init__(parent, bg=bg or C["bg"])
        self.label = tk.Label(self, font=(ui.FONT, 9), bg=bg or C["bg"], fg=C["muted"], anchor="w")
        self.label.pack(side="left")
        link = tk.Label(self, text=t("Podesi"), font=(ui.FONT, 9, "underline"), bg=bg or C["bg"], fg=C["accent"],
                        cursor="hand2")
        link.pack(side="left", padx=(px(6), 0))
        link.bind("<Button-1>", lambda e: open_settings())
        self.refresh()

    def refresh(self) -> bool:
        text = ps.after_convert_summary(ui.load_settings())
        self.label.configure(text=t("Posle konverzije u PDF: {steps}", steps=text) if text else "")
        return bool(text)
