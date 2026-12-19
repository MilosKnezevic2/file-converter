"""Prozor „Rasporedi na papiru“: pregled papira u razmeri, slike se pomeraju mišem.

    import layout_dialog
    raspored = layout_dialog.arrange(root, images.probe(fajlovi), saved=zapamceni)
    if raspored is not None:
        images.layout_to_pdf(raspored, cilj)

Model je paper_layout.PaperLayout (sve u mm); prozor ga samo prikazuje i menja.
Sličice pravi pozadinska nit (PIL), a glavna nit od njih pravi ImageTk kroz `after`.
"""

from __future__ import annotations

import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

import i18n
import paper_layout as pl
import ui_common as ui
from applog import log
from i18n import t
from paper_layout import LANDSCAPE, PORTRAIT, PaperLayout
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings

ALT_MASK = 0x20000 if sys.platform == "win32" else 0x0008   # Alt u event.state (Windows / X11)
THUMB_PX = 800          # najveća strana sličice za pregled, u pikselima
ROW_THUMB = 56          # sličica u listi (pre skaliranja ekrana)
LIST_W = 380            # najmanja širina liste (pre skaliranja ekrana)
MARGIN = 24             # prostor oko papira na platnu
PAPER = "#FFFFFF"       # papir je beo i u tamnoj temi
# Sve što se crta NA papiru ima stalne boje (svetla paleta), jer je papir beo i u tamnoj temi.
# Vodilice, okviri i tekst imaju kontrast ≥ 3:1 prema beloj; „outline“ i „tile“ su samo podloga/ivica slike.
ON_PAPER = {"accent": "#3157D5", "err": "#C62F2F", "muted": "#6B7385", "safe": "#878FA0",
            "outline": "#CBD2DF", "tile": "#EEF1F6", "control": "#9AA3B5"}
DRAG_START = 3          # pikseli pre nego što klik postane prevlačenje
SIZE_STEP = 0.5         # strelice u poljima mera, mm

_FALLBACK = {"canvas": "#E8EBF1", "shadow": "#D2D8E3", "outline": "#CBD2DF", "dash": "#B8C2D8",
             "tile": "#EEF1F6", "trough": "#E3E7F0", "control": "#9AA3B5"}


def _c(key: str) -> str:
    return C.get(key, _FALLBACK[key])


def _fmt(v: float) -> str:
    """Mera za polje: jedna decimala (bez ,0); decimalni zarez osim na engleskom."""
    s = f"{v:.1f}"
    s = s[:-2] if s.endswith(".0") else s
    return s if i18n.language() == i18n.EN else s.replace(".", ",")


def _parse(text: str) -> float | None:
    try:
        v = float(str(text).strip().replace(",", "."))
    except ValueError:
        return None
    return v if v == v and abs(v) != float("inf") else None


def _short(name: str, n: int = 34) -> str:
    return name if len(name) <= n else name[:n - 13] + "…" + name[-12:]


def _turn_image(im, turned: int):
    """Okretanje u smeru kazaljke (kao „Okreni 90°“)."""
    from PIL import Image

    rot = {90: Image.Transpose.ROTATE_270, 180: Image.Transpose.ROTATE_180, 270: Image.Transpose.ROTATE_90}
    return im.transpose(rot[turned]) if turned in rot else im


def _open_draft(path: Path):
    """Slika za sličicu: JPEG se dekodira umanjen (draft), pa velika slika sa telefona ne ide u punoj veličini."""
    import io

    from PIL import Image

    import images

    if path.suffix.lower() in images.HEIF_EXT:
        images.heif_available()          # registruje pillow-heif ako postoji
    img = Image.open(io.BytesIO(Path(images._long(path)).read_bytes()))
    if (img.format or "").upper() in ("JPEG", "MPO"):
        img.draft("RGB" if img.mode == "RGB" else None, (THUMB_PX, THUMB_PX))
    img.load()
    return img


def _thumb_worker(sources, out: queue.Queue, stop: threading.Event):
    """Pozadinska nit: PIL sličica po slici, sa već primenjenim EXIF okretanjem."""
    from PIL import Image, ImageOps

    import images

    done: dict[tuple[str, int], object] = {}
    for pic, src in enumerate(sources):
        if stop.is_set():
            return
        key = (str(src.path), src.frame)
        try:
            if key not in done:
                img = _open_draft(Path(src.path))
                try:
                    if src.frame:
                        img.seek(src.frame)
                    im = images._flatten(ImageOps.exif_transpose(img))
                    if im.mode not in ("RGB", "L"):
                        im = im.convert("L" if im.mode == "1" else "RGB")
                    im.thumbnail((THUMB_PX, THUMB_PX), Image.Resampling.BILINEAR)
                    done[key] = im.copy()
                finally:
                    img.close()
            out.put((pic, done[key]))
        except Exception:
            log.exception("Sličica: %s", src.path)
            out.put((pic, None))


def arrange(parent: tk.Misc, sources, saved: PaperLayout | None = None,
            settings: dict | None = None) -> PaperLayout | None:
    """Modalno; vraća raspored („Napravi PDF“) ili None („Otkaži“)."""
    if not sources:
        return None
    dlg = LayoutDialog(parent, sources, saved, settings)
    return dlg.run()


class _Row:
    """Red u listi: sličica, ime, širina × visina, brza mera, kopije, Okreni 90°, napomena."""

    def __init__(self, dlg: LayoutDialog, pic: int, master: tk.Misc):
        self.dlg, self.pic = dlg, pic
        self.selected = False
        self.photo = None
        src = dlg.layout.pictures[pic].source
        name = Path(src.path).name
        if src.frame or sum(p.source.path == src.path for p in dlg.layout.pictures) > 1:
            name = f"{name} · {t('strana {p}', p=src.frame + 1)}"

        bg = C["card"]
        self.frame = tk.Frame(master, bg=bg, cursor="hand2")
        self.bar = tk.Frame(self.frame, bg=bg, width=px(3))
        self.bar.pack(side="left", fill="y")
        body = self.body = tk.Frame(self.frame, bg=bg, padx=px(10), pady=px(10))
        body.pack(side="left", fill="x", expand=True)

        size = px(ROW_THUMB)
        self.thumb = tk.Canvas(body, width=size, height=size, bg=_c("tile"), highlightthickness=0)
        self.thumb.grid(row=0, column=0, rowspan=5, sticky="nw", padx=(0, px(10)))
        self.name = tk.Label(body, text=_short(name), font=(ui.FONT, 10, "bold"), bg=bg, fg=C["text"], anchor="w")
        self.name.grid(row=0, column=1, sticky="w")

        spin = dict(font=(ui.FONT, 10), relief="flat", bg=C["card"], fg=C["text"], insertbackground=C["text"],
                    buttonbackground=_c("tile"), highlightthickness=1, highlightbackground=C["border"],
                    highlightcolor=C["accent"], justify="right")
        pw, ph = dlg.layout.page_size()
        row1 = tk.Frame(body, bg=bg)
        row1.grid(row=1, column=1, sticky="w", pady=(px(6), 0))
        self.w_var, self.h_var = tk.StringVar(), tk.StringVar()
        # Tk strelice računaju samo sa decimalnom tačkom („42,5“ čitaju kao 42): korak se zato računa ovde,
        # od teksta pre klika (pamte se poslednja dva upisa u polje)
        self.typed = {"w": ["", ""], "h": ["", ""]}
        for k, var in (("w", self.w_var), ("h", self.h_var)):
            var.trace_add("write", lambda *_a, k=k, var=var: self.typed.__setitem__(k, [self.typed[k][1], var.get()]))
        self._lbl(row1, t("Širina")).pack(side="left", padx=(0, px(4)))
        self.w_entry = tk.Spinbox(row1, textvariable=self.w_var, from_=pl.MIN_MM, to=max(pw, ph),
                                  increment=SIZE_STEP, width=6,
                                  command=(body.register(lambda d: dlg._step_size(pic, "w", d)), "%d"), **spin)
        self.w_entry.pack(side="left")
        self._lbl(row1, "×").pack(side="left", padx=px(5))
        self._lbl(row1, t("Visina")).pack(side="left", padx=(0, px(4)))
        self.h_entry = tk.Spinbox(row1, textvariable=self.h_var, from_=pl.MIN_MM, to=max(pw, ph),
                                  increment=SIZE_STEP, width=6,
                                  command=(body.register(lambda d: dlg._step_size(pic, "h", d)), "%d"), **spin)
        self.h_entry.pack(side="left")
        self._lbl(row1, "mm").pack(side="left", padx=(px(4), 0))  # i18n: ne

        row2 = tk.Frame(body, bg=bg)
        row2.grid(row=2, column=1, sticky="w", pady=(px(6), 0))
        self._lbl(row2, t("Mera:")).pack(side="left", padx=(0, px(6)))
        names = [t(n) for _k, n, _mm in pl.PRESETS]
        self.preset = ttk.Combobox(row2, state="readonly", values=names, font=(ui.FONT, 10),
                                   width=max(len(n) for n in [*names, t("Po meri")]) + 1)
        self.preset.pack(side="left")
        self.preset.bind("<<ComboboxSelected>>", lambda e: dlg._choose_preset(pic))
        self.preset.bind("<MouseWheel>", dlg._wheel)   # točkić pomera listu, ne menja meru
        self.btn_all = FlatButton(row2, t("Primeni na sve"), lambda: dlg._apply_all(pic))
        self.btn_all.configure(padx=px(10), pady=px(3), font=(ui.FONT, 9))
        if len(dlg.layout.pictures) > 1:
            self.btn_all.pack(side="left", padx=(px(8), 0))

        row3 = tk.Frame(body, bg=bg)
        row3.grid(row=3, column=1, sticky="w", pady=(px(6), 0))
        self._lbl(row3, t("Kopije:")).pack(side="left", padx=(0, px(6)))
        self.copies_var = tk.StringVar()
        self.copies_entry = tk.Spinbox(row3, textvariable=self.copies_var, from_=1, to=pl.MAX_COPIES, increment=1,
                                       width=3, command=lambda: dlg._commit_copies(pic), **spin)
        self.copies_entry.pack(side="left")
        self.btn_turn = FlatButton(row3, t("Okreni 90°"), lambda: dlg._turn(pic))
        self.btn_turn.configure(padx=px(10), pady=px(3), font=(ui.FONT, 9))
        self.btn_turn.pack(side="left", padx=(px(12), 0))

        self.warn = tk.Label(body, text="⚠ " + t("uvećano, može biti mutno"), font=(ui.FONT, 9), bg=bg,
                             fg=C["err"], anchor="w")
        self.warn.grid(row=4, column=1, sticky="w", pady=(px(6), 0))

        self._bg_widgets = [self.frame, body, self.name, row1, row2, row3, self.warn,
                            *[w for f in (row1, row2, row3) for w in f.winfo_children() if w.winfo_class() == "Label"]]
        for w in (self.frame, body, self.name, self.thumb, row1, row2, row3, self.warn):
            w.bind("<Button-1>", lambda e: dlg.select_picture(pic))
        for w in (self.w_entry, self.h_entry):
            w.bind("<Return>", lambda e, k="w" if w is self.w_entry else "h": dlg._commit_size(pic, k) or "break")
            w.bind("<KP_Enter>", lambda e, k="w" if w is self.w_entry else "h": dlg._commit_size(pic, k) or "break")
            w.bind("<FocusOut>", lambda e, k="w" if w is self.w_entry else "h": dlg._commit_size(pic, k))
        for key in ("<Return>", "<KP_Enter>"):
            self.copies_entry.bind(key, lambda e: dlg._commit_copies(pic) or "break")
        self.copies_entry.bind("<FocusOut>", lambda e: dlg._commit_copies(pic))
        for w in (self.w_entry, self.h_entry, self.preset, self.btn_all, self.copies_entry, self.btn_turn):
            w.bind("<FocusIn>", lambda e: dlg._row_focus(pic, e.widget), add="+")
        self.refresh()

    def release(self):
        """Pri zatvaranju: bez praćenja polja (Tcl bi inače čuvao red i njegove StringVar-e) i bez veze sa prozorom."""
        for var in (self.w_var, self.h_var):
            for mode, name in var.trace_info():
                var.trace_remove(mode, name)
        self.dlg = None

    @staticmethod
    def _lbl(master, text):
        return tk.Label(master, text=text, font=(ui.FONT, 9), bg=C["card"], fg=C["muted"])

    def refresh(self):
        lay = self.dlg.layout
        p = lay.pictures[self.pic]
        w, h = p.size_mm
        self.w_var.set(_fmt(w))
        self.h_var.set(_fmt(h))
        self.copies_var.set(str(p.copies))
        key = self.dlg._preset_of(self.pic)
        self.preset.set(t(next(n for k, n, _ in pl.PRESETS if k == key)) if key else t("Po meri"))
        top = max(lay.page_size())
        for e in (self.w_entry, self.h_entry):
            e.configure(to=top)
        if p.enlarged:
            self.warn.grid()
        else:
            self.warn.grid_remove()
        self.draw_thumb()

    def draw_thumb(self):
        from PIL import ImageTk

        cv, size = self.thumb, px(ROW_THUMB)
        cv.delete("all")
        im = self.dlg._pil.get(self.pic)
        if im is None:
            return
        im = _turn_image(im, self.dlg.layout.pictures[self.pic].turned).copy()
        im.thumbnail((size, size))
        self.photo = ImageTk.PhotoImage(im, master=cv)
        cv.create_image(size // 2, size // 2, image=self.photo, tags="thumb")

    def set_selected(self, on: bool):
        self.selected = on
        bg = C["accent_soft"] if on else C["card"]
        for w in self._bg_widgets:
            w.configure(bg=bg)
        self.bar.configure(bg=C["accent"] if on else C["card"])


class LayoutDialog:
    def __init__(self, parent: tk.Misc, sources, saved: PaperLayout | None = None, settings: dict | None = None):
        s = settings if settings is not None else load_settings()
        paper, orient, preset = pl.settings_defaults(s)
        self._last_preset = preset
        self.layout = self._initial(list(sources), saved, paper, orient, preset)
        self.result: PaperLayout | None = None
        self.closed = False
        self.page = 0
        self.selected: int | None = None
        self._ask = messagebox.askyesno          # kuka za testove
        self._drag: dict | None = None
        self._guides: list[tuple[str, float]] = []
        self._hover_btn: FlatButton | None = None
        self._pil: dict[int, object] = {}         # slika -> PIL sličica (EXIF primenjen)
        self._photos: dict[tuple, object] = {}    # (slika, w, h, okret) -> ImageTk
        self._after_ids: dict[str, str] = {}
        self._thumbs: queue.Queue = queue.Queue()
        self._stop = threading.Event()

        top = self.top = tk.Toplevel(parent)
        top.withdraw()
        top.title(t("Rasporedi na papiru"))
        top.configure(bg=C["bg"])
        if parent.winfo_viewable():
            top.transient(parent)
        top.protocol("WM_DELETE_WINDOW", self.cancel)
        top.bind("<Escape>", lambda e: self.cancel())
        top.bind("<Return>", lambda e: self.ok())
        top.bind("<KP_Enter>", lambda e: self.ok())
        top.bind("<MouseWheel>", self._wheel)
        self._build()
        self._theme = sys.modules.get("theme")
        if self._theme is not None and hasattr(self._theme, "add_listener"):
            self._theme.add_listener(self._on_theme_change)

        on_first = [i for i, p in enumerate(self.layout.placements) if p.page == 0]
        self.select(on_first[0] if on_first else None, scroll=False)
        self._thread = threading.Thread(target=_thumb_worker, daemon=True, name="raspored-slicice",
                                        args=([p.source for p in self.layout.pictures], self._thumbs, self._stop))
        self._thread.start()
        self._after("poll", 40, self._poll)
        self._place(parent)

    @staticmethod
    def _initial(sources, saved, paper, orient, preset) -> PaperLayout:
        if saved is not None:
            try:   # kopija: „Otkaži“ ne sme da promeni zapamćeni raspored
                return PaperLayout.from_dict(saved.to_dict(), sources)
            except (ValueError, KeyError, TypeError):
                log.exception("Zapamćeni raspored ne odgovara slikama")
        return PaperLayout.create(sources, paper, orient, preset)

    # ------------------------------------------------------------------ izgled

    def _build(self):
        top = self.top
        wrap = tk.Frame(top, bg=C["bg"], padx=px(20), pady=px(16))
        wrap.pack(fill="both", expand=True)

        head = tk.Frame(wrap, bg=C["bg"])
        head.pack(fill="x")
        tk.Label(head, text=t("Rasporedi na papiru"), font=(ui.FONT_TITLE, 14), bg=C["bg"], fg=C["text"],
                 anchor="w").pack(fill="x")
        sub = tk.Label(head, text=t("Prevuci slike mišem po papiru. Strelice pomeraju izabranu sliku za 1 mm "
                                    "(sa Shift za 10 mm), a Alt dok vučeš isključuje lepljenje."),
                       font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w", justify="left")
        sub.pack(fill="x", pady=(px(2), 0))
        head.bind("<Configure>", lambda e: sub.configure(wraplength=max(px(200), e.width)))

        tools = tk.Frame(wrap, bg=C["bg"])
        tools.pack(fill="x", pady=(px(12), px(12)))
        tk.Label(tools, text=t("Papir:"), font=(ui.FONT, 10), bg=C["bg"], fg=C["text"]).pack(
            side="left", padx=(0, px(8)))
        lay = self.layout
        self.paper_seg = Segmented(tools, [("A4", "A4"), ("Letter", "Letter")], lay.paper,  # i18n: ne
                                   lambda k: self._change_paper(k, self.layout.orientation, self.paper_seg))
        self.paper_seg.pack(side="left")
        self.orient_seg = Segmented(tools, [(PORTRAIT, t("Uspravno")), (LANDSCAPE, t("Položeno"))], lay.orientation,
                                    lambda k: self._change_paper(self.layout.paper, k, self.orient_seg))
        self.orient_seg.pack(side="left", padx=(px(10), 0))
        self.btn_repack = FlatButton(tools, t("Složi ponovo"), self.repack)
        self.btn_repack.pack(side="right")

        body = tk.Frame(wrap, bg=C["bg"])
        body.pack(fill="both", expand=True)

        # Lista slika (levo)
        left = self.left = tk.Frame(body, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        left.pack(side="left", fill="y")
        tk.Label(left, text=t("Slike"), font=(ui.FONT, 10, "bold"), bg=C["card"], fg=C["text"], anchor="w",
                 padx=px(13), pady=px(8)).pack(fill="x")
        tk.Frame(left, bg=C["border"], height=1).pack(fill="x")
        self.list_canvas = tk.Canvas(left, bg=C["card"], highlightthickness=0, width=px(LIST_W))
        self.list_sb = ttk.Scrollbar(left, orient="vertical", command=self.list_canvas.yview,
                                     style="K.Vertical.TScrollbar")
        self.list_canvas.configure(yscrollcommand=self.list_sb.set)
        self.list_canvas.pack(side="left", fill="both", expand=True)
        self.list_inner = tk.Frame(self.list_canvas, bg=C["card"])
        win = self.list_canvas.create_window(0, 0, window=self.list_inner, anchor="nw")
        self.list_inner.bind("<Configure>", lambda e: self._list_layout())
        self.list_canvas.bind("<Configure>", lambda e: (self.list_canvas.itemconfigure(win, width=e.width),
                                                        self._list_layout()))
        self.rows: list[_Row] = []
        for pic in range(len(lay.pictures)):
            if pic:
                tk.Frame(self.list_inner, bg=C["border"], height=1).pack(fill="x")
            row = _Row(self, pic, self.list_inner)
            row.frame.pack(fill="x")
            self.rows.append(row)

        # Pregled (desno)
        right = tk.Frame(body, bg=C["bg"])
        right.pack(side="left", fill="both", expand=True, padx=(px(16), 0))
        self.canvas = tk.Canvas(right, bg=_c("canvas"), width=px(520), height=px(480), takefocus=1)
        ui.focus_ring(self.canvas, _c("canvas"), px(2))
        self.canvas.pack(fill="both", expand=True)
        cv = self.canvas
        cv.bind("<Configure>", lambda e: self._after("draw", 30, self.redraw))
        cv.bind("<ButtonPress-1>", self._press)
        cv.bind("<B1-Motion>", self._motion)
        cv.bind("<ButtonRelease-1>", self._release)
        cv.bind("<Motion>", self._hover)
        cv.bind("<Button-3>", self._context)
        for key in ("<App>", "<Shift-F10>"):
            try:
                cv.bind(key, self._context)
            except tk.TclError:
                pass
        for key, dx, dy in (("Left", -1, 0), ("Right", 1, 0), ("Up", 0, -1), ("Down", 0, 1)):
            cv.bind(f"<{key}>", lambda e, dx=dx, dy=dy: self._nudge(dx, dy))
            cv.bind(f"<Shift-{key}>", lambda e, dx=dx, dy=dy: self._nudge(dx * 10, dy * 10))
        cv.bind("<Tab>", lambda e: self._tab(1))
        for key in ("<Shift-Tab>", "<ISO_Left_Tab>"):
            try:
                cv.bind(key, lambda e: self._tab(-1))
            except tk.TclError:
                pass
        cv.bind("<Delete>", lambda e: self.delete_selected() or "break")
        cv.bind("<Prior>", lambda e: self.go(self.page - 1) or "break")
        cv.bind("<Next>", lambda e: self.go(self.page + 1) or "break")

        nav = tk.Frame(right, bg=C["bg"])
        nav.pack(fill="x", pady=(px(10), 0))
        self.btn_prev = self._icon_button(nav, "\ue76b", "◀", lambda: self.go(self.page - 1))
        self.btn_prev.pack(side="left")
        self.info = tk.Label(nav, text="", font=(ui.FONT, 10), bg=C["bg"], fg=C["text"])
        self.info.pack(side="left", padx=px(10))
        self.btn_next = self._icon_button(nav, "\ue76c", "▶", lambda: self.go(self.page + 1))
        self.btn_next.pack(side="left")
        self.btn_add = FlatButton(nav, "+  " + t("Dodaj stranu"), self.add_page)
        self.btn_add.pack(side="right")

        self.overlap_label = tk.Label(right, text="", font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["err"],
                                      anchor="w", justify="left")
        self.note = tk.Label(right, text=t("Za tačnu veličinu štampaj na 100 % (isključi ‘Prilagodi papiru’)."),
                             font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w", justify="left")
        self.note.pack(fill="x", pady=(px(6), 0))
        right.bind("<Configure>", lambda e: [w.configure(wraplength=max(px(200), e.width))
                                             for w in (self.note, self.overlap_label)])

        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(side="bottom", fill="x", pady=(px(14), 0), before=body)   # dugmad ostaju vidljiva
        self.btn_ok = FlatButton(bottom, t("Napravi PDF"), self.ok, primary=True)
        self.btn_ok.pack(side="right")
        self.btn_cancel = FlatButton(bottom, t("Otkaži"), self.cancel)
        self.btn_cancel.pack(side="right", padx=(0, px(8)))

        self.bars = [tools, nav, bottom]     # zaglavlje se prelama po širini prozora
        self._nav = nav
        self._tools = tools
        self._bottom = bottom

    def _icon_button(self, master, glyph: str, fallback: str, command) -> FlatButton:
        b = FlatButton(master, glyph if ui.ICON_FONT else fallback, command)
        b.configure(padx=px(10), font=(ui.ICON_FONT, 10) if ui.ICON_FONT else (ui.FONT, 11, "bold"))
        return b

    def _place(self, parent):
        top = self.top
        top.update_idletasks()
        inner_w = self.list_inner.winfo_reqwidth()
        self.list_canvas.configure(width=max(px(LIST_W), inner_w))   # lista nikad ne seče svoje redove
        top.update_idletasks()
        side = self.left.winfo_reqwidth() + self.list_sb.winfo_reqwidth() + px(16)   # i kad se pojavi klizač
        min_w = max(self._tools.winfo_reqwidth(), self._bottom.winfo_reqwidth(),
                    side + max(self._nav.winfo_reqwidth() + px(40), px(400))) + 2 * px(20)   # +40: „strana 10 od 12“
        min_h = min(px(520), top.winfo_screenheight() - px(60))
        top.minsize(min_w, min_h)
        sw, sh = top.winfo_screenwidth(), top.winfo_screenheight()
        w = max(min_w, min(px(1180), int(sw * 0.92)))
        h = max(min_h, min(px(820), int(sh * 0.88)))
        if parent.winfo_viewable():
            x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        else:
            x, y = (sw - w) // 2, (sh - h) // 3
        x = min(max(0, x), max(0, sw - w))
        y = min(max(0, y), max(0, sh - h - px(40)))
        top.geometry(f"{w}x{h}+{x}+{y}")
        top.deiconify()
        top.lift()
        top.update_idletasks()
        self.redraw()
        self.canvas.focus_set()

    def run(self) -> PaperLayout | None:
        """Modalno: čeka „Napravi PDF“ ili „Otkaži“."""
        try:
            self.top.wait_visibility()
            self.top.grab_set()
        except tk.TclError:
            pass
        self.top.focus_force()
        self.canvas.focus_set()
        self.top.wait_window()
        return self.result

    def _on_theme_change(self, _effective=None):
        if self.closed:
            return
        self.canvas.configure(bg=_c("canvas"))
        ui.focus_ring(self.canvas, _c("canvas"), px(2))
        for row in self.rows:
            row.thumb.configure(bg=_c("tile"))
            row.set_selected(row.selected)
        self.redraw()

    # ------------------------------------------------------------------ lista

    def _list_layout(self):
        cv = self.list_canvas
        cv.configure(scrollregion=cv.bbox("all"))
        need = self.list_inner.winfo_reqheight() > cv.winfo_height() + 1
        if need and not self.list_sb.winfo_manager():
            self.list_sb.pack(side="right", fill="y", before=cv)
        elif not need and self.list_sb.winfo_manager():
            self.list_sb.pack_forget()

    def _wheel(self, e):
        w = self.top.winfo_containing(e.x_root, e.y_root)
        while w is not None and w is not self.left:
            w = w.master
        if w is self.left and self.list_inner.winfo_reqheight() > self.list_canvas.winfo_height() + 1:
            self.list_canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")
        return "break"

    def _scroll_to_row(self, pic: int):
        cv, inner = self.list_canvas, self.list_inner
        total = inner.winfo_height()
        if total <= 1 or total <= cv.winfo_height():
            return
        frame = self.rows[pic].frame
        y0, y1 = frame.winfo_y(), frame.winfo_y() + frame.winfo_height()
        top, bottom = (f * total for f in cv.yview())
        if y0 < top:
            cv.yview_moveto(y0 / total)
        elif y1 > bottom:
            cv.yview_moveto((y1 - cv.winfo_height()) / total)

    def _row_focus(self, pic: int, widget: tk.Misc):
        """Tab u polje reda: izaberi sliku i pomeri listu da se polje (po mogućstvu ceo red) vidi."""
        if self.closed:
            return
        self.select_picture(pic, from_list=True)
        cv, inner = self.list_canvas, self.list_inner
        total, view = inner.winfo_height(), cv.winfo_height()
        if total <= view or total <= 1:
            return
        frame = self.rows[pic].frame
        r0, r1 = frame.winfo_y(), frame.winfo_y() + frame.winfo_height()
        w0 = widget.winfo_rooty() - inner.winfo_rooty()
        w1 = w0 + widget.winfo_height()
        a, b = (r0, r1) if r1 - r0 <= view else (w0, w1)
        top = cv.yview()[0] * total
        if a < top:
            cv.yview_moveto(a / total)
        elif b > top + view:
            cv.yview_moveto((b - view) / total)

    def _preset_of(self, pic: int) -> str:
        """Brza mera koja daje tačno ovu veličinu, ili "" (po meri)."""
        p = self.layout.pictures[pic]
        tmp = PaperLayout(self.layout.paper, self.layout.orientation)
        tmp.pictures = [pl.Picture(p.source, 1.0, p.turned)]
        for key, _name, _mm in pl.PRESETS:
            tmp.apply_preset(0, key)
            if abs(tmp.pictures[0].width_mm - p.width_mm) < 1e-6:
                return key
        return ""

    def _changed(self, pics=None):
        """Posle promene modela: polja u listi, pregled i natpisi."""
        for pic in range(len(self.rows)) if pics is None else pics:
            self.rows[pic].refresh()
        self.page = min(self.page, self.layout.page_count - 1)
        self.redraw()

    def _commit_size(self, pic: int, which: str):
        if self.closed:
            return
        row = self.rows[pic]
        var = row.w_var if which == "w" else row.h_var
        cur = self.layout.pictures[pic].size_mm[0 if which == "w" else 1]
        text = var.get().strip()
        v = _parse(text)
        if v is None or text == _fmt(cur):
            row.refresh()
            return
        (self.layout.set_width if which == "w" else self.layout.set_height)(pic, v)
        self._reflow([pic])

    def _step_size(self, pic: int, which: str, direction: str):
        """Strelica u polju mere: ±SIZE_STEP od onoga što je pisalo pre klika (i nepotvrđen upis), inače od mere."""
        if self.closed:
            return
        before = _parse(self.rows[pic].typed[which][0])
        if before is None:
            before = self.layout.pictures[pic].size_mm[0 if which == "w" else 1]
        v = before + (SIZE_STEP if direction == "up" else -SIZE_STEP)
        (self.layout.set_width if which == "w" else self.layout.set_height)(pic, v)
        self._reflow([pic])

    def _reflow(self, pics=None):
        """Posle promene mere, okretanja ili kopija: ako ništa nije pomereno rukom, sve se ponovo složi
        (kao pri promeni papira); inače položaji ostaju."""
        if self.layout.manually_moved:
            self._changed(pics)
        else:
            self.repack()

    def _commit_copies(self, pic: int):
        if self.closed:
            return
        v = _parse(self.rows[pic].copies_var.get())
        if v is None or int(v) == self.layout.pictures[pic].copies:
            self.rows[pic].refresh()
            return
        self._set_copies(pic, int(v))

    def _set_copies(self, pic: int, n: int):
        key = self._sel_key()
        self.layout.set_copies(pic, n)
        self._restore_sel(key)
        self._reflow([pic])

    def _choose_preset(self, pic: int):
        k = self.rows[pic].preset.current()
        if k < 0:
            return
        key = pl.PRESETS[k][0]
        self._last_preset = key
        self.layout.apply_preset(pic, key)
        self._reflow([pic])
        self.select_picture(pic, from_list=True)

    def _apply_all(self, pic: int):
        """„Primeni na sve“: brza mera ovog reda svim slikama; po meri: ista tačna mera kao okvir."""
        if self.closed:
            return
        self._commit_size(pic, "w")      # i upis u polje koji još nije potvrđen
        self._commit_size(pic, "h")
        key = self._preset_of(pic) or None
        if key:
            self._last_preset = key
        self.layout.apply_to_all(pic, key)
        self._reflow()
        self.select_picture(pic, from_list=True)

    def _turn(self, pic: int):
        whole = self._preset_of(pic) == "cela"
        self.layout.turn(pic)
        if whole:                        # „Cela strana“ ostaje cela strana i posle okretanja
            self.layout.apply_preset(pic, "cela", by_hand=False)
        self._reflow([pic])
        self.select_picture(pic, from_list=True)

    def _commit_all(self):
        for row in self.rows:
            self._commit_size(row.pic, "w")
            self._commit_size(row.pic, "h")
            self._commit_copies(row.pic)

    def _commit_focused(self):
        """Nepotvrđen upis u polje (mera ili kopije) potvrđuje se odmah. Inače bi ga potvrdio tek FocusOut
        posle klika na platno, a ponovno slaganje bi stiglo usred prevlačenja. Samo polje sa fokusom može
        imati nepotvrđen upis (ostala je potvrdio njihov FocusOut), pa se ostali redovi ne osvežavaju."""
        try:
            w = self.top.focus_lastfor()
        except (tk.TclError, KeyError):
            return
        for row in self.rows:
            if w is row.w_entry or w is row.h_entry:
                self._commit_size(row.pic, "w" if w is row.w_entry else "h")
            elif w is row.copies_entry:
                self._commit_copies(row.pic)

    # ------------------------------------------------------------------ izbor

    def selected_picture(self) -> int | None:
        return None if self.selected is None else self.layout.placements[self.selected].picture

    def _on_page(self, page: int | None = None) -> list[int]:
        page = self.page if page is None else page
        return [i for i, p in enumerate(self.layout.placements) if p.page == page]

    def _sel_key(self) -> tuple[int, int] | None:
        """Izbor kao (slika, redni broj među njenim kopijama): indeksi se menjaju sa kopijama."""
        if self.selected is None:
            return None
        pic = self.selected_picture()
        mine = [i for i, p in enumerate(self.layout.placements) if p.picture == pic]
        return pic, mine.index(self.selected)

    def _restore_sel(self, key):
        if key is None:
            self.selected = None
            return
        pic, n = key
        P = self.layout.placements
        mine = [i for i, p in enumerate(P) if p.picture == pic]
        if not mine:
            self.selected = None
            return
        i = mine[min(n, len(mine) - 1)]
        if P[i].page != self.page:      # radije kopija iste slike na prikazanoj strani
            here = [j for j in mine if P[j].page == self.page]
            i = here[-1] if here else i
        self.selected = i
        self.page = P[i].page           # strana prati izbor: okvir izbora se uvek vidi

    def select(self, i: int | None, scroll: bool = True):
        if i is not None and not 0 <= i < len(self.layout.placements):
            i = None
        self.selected = i
        if i is not None and self.layout.placements[i].page != self.page:
            self.page = self.layout.placements[i].page
        pic = self.selected_picture()
        for row in self.rows:
            if row.selected != (row.pic == pic):
                row.set_selected(row.pic == pic)
        if scroll and pic is not None:
            self._scroll_to_row(pic)
        self.redraw()

    def select_picture(self, pic: int, from_list: bool = False):
        """Klik na red: njena kopija na ovoj strani, inače prva (i njena strana)."""
        if self.selected is not None and self.selected_picture() == pic:
            if not from_list:
                self.redraw()
            return
        mine = [i for i, p in enumerate(self.layout.placements) if p.picture == pic]
        here = [i for i in mine if self.layout.placements[i].page == self.page]
        self.select((here or mine or [None])[0], scroll=not from_list)

    # ------------------------------------------------------------------ strane

    def go(self, page: int):
        page = max(0, min(self.layout.page_count - 1, page))
        if page == self.page:
            return
        self.page = page
        if self.selected is not None and self.layout.placements[self.selected].page != page:
            pic = self.selected_picture()
            same = [i for i in self._on_page() if self.layout.placements[i].picture == pic]
            self.selected = same[0] if same else None
            for row in self.rows:
                if row.selected != (row.pic == self.selected_picture()):
                    row.set_selected(row.pic == self.selected_picture())
        self.redraw()

    def add_page(self):
        self.layout.add_page()
        self.go(self.layout.page_count - 1)

    def move_selected_to_page(self, page: int):
        i = self.selected
        if i is None:
            return
        if page >= self.layout.page_count:
            self.layout.add_page()
            page = self.layout.page_count - 1
        self.layout.move_to_page(i, page)
        self.page = page
        self.select(i)

    def repack(self):
        key = self._sel_key()
        self.layout.pack()
        self._restore_sel(key)
        self.page = 0 if self.selected is None else self.layout.placements[self.selected].page
        self._changed()

    def _change_paper(self, paper: str, orient: str, seg: Segmented):
        lay = self.layout
        if (paper, orient) == (lay.paper, lay.orientation):
            return
        if lay.manually_moved and not self._ask(
                t("Promena papira"),
                t("Sve slike će se ponovo složiti, a ručno pomerene slike vratiće se na početna mesta. Nastaviti?"),
                parent=self.top, icon="warning"):
            seg.value = lay.paper if seg is self.paper_seg else lay.orientation
            seg._paint()
            return
        whole = [i for i in range(len(lay.pictures)) if self._preset_of(i) == "cela"]
        key = self._sel_key()
        lay.set_paper(paper, orient)
        if whole:                       # „Cela strana“ prati novi papir
            for i in whole:
                lay.apply_preset(i, "cela", by_hand=False)
            lay.pack()
        self._restore_sel(key)
        self.page = 0 if self.selected is None else lay.placements[self.selected].page
        self._changed()

    # ------------------------------------------------------------------ platno

    def _geom(self) -> tuple[float, float, float]:
        cv = self.canvas
        cw, ch = cv.winfo_width(), cv.winfo_height()
        if cw < 20 or ch < 20:
            cw, ch = int(cv.cget("width")), int(cv.cget("height"))
        pw, ph = self.layout.page_size()
        m = px(MARGIN)
        s = max(0.05, min((cw - 2 * m) / pw, (ch - 2 * m) / ph))
        return s, (cw - pw * s) / 2, (ch - ph * s) / 2

    def to_canvas(self, x_mm: float, y_mm: float) -> tuple[float, float]:
        s, ox, oy = self._geom()
        return ox + x_mm * s, oy + y_mm * s

    def to_mm(self, cx: float, cy: float) -> tuple[float, float]:
        s, ox, oy = self._geom()
        return (cx - ox) / s, (cy - oy) / s

    def _photo(self, pic: int, w: int, h: int, cache: dict):
        from PIL import Image, ImageTk

        im = self._pil.get(pic)
        if im is None or w < 1 or h < 1:
            return None
        turned = self.layout.pictures[pic].turned
        key = (pic, w, h, turned)
        photo = cache.get(key) or self._photos.get(key)
        if photo is None:
            photo = ImageTk.PhotoImage(_turn_image(im, turned).resize((w, h), Image.Resampling.BILINEAR),
                                       master=self.canvas)
        cache[key] = photo
        return photo

    def redraw(self):
        if self.closed:
            return
        cv, lay = self.canvas, self.layout
        cv.delete("all")
        s, ox, oy = self._geom()
        pw, ph = lay.page_size()
        sh = px(4)
        cv.create_rectangle(ox + sh, oy + sh, ox + pw * s + sh, oy + ph * s + sh, fill=_c("shadow"), outline="")
        cv.create_rectangle(ox, oy, ox + pw * s, oy + ph * s, fill=PAPER, outline=_c("outline"))
        a, b = self.to_canvas(pl.SAFE_MM, pl.SAFE_MM), self.to_canvas(pw - pl.SAFE_MM, ph - pl.SAFE_MM)
        cv.create_rectangle(*a, *b, outline=ON_PAPER["safe"], dash=(4, 3), tags="safe")

        over = lay.overlaps()
        here = self._on_page()
        order = [i for i in here if i != self.selected] + ([self.selected] if self.selected in here else [])
        photos: dict[tuple, object] = {}
        for i in order:
            self._draw_placement(i, i in over, photos)
        self._photos = photos            # samo ono što je na platnu; ostalo oslobađa Tk
        if not here:
            msg = t("Prazna strana") if self.page < lay.used_page_count() else t("Prazna strana na kraju ne ide u PDF.")
            cv.create_text(ox + pw * s / 2, oy + ph * s / 2, text=msg, fill=ON_PAPER["muted"], font=(ui.FONT, 10),
                           width=max(px(80), pw * s - px(40)), justify="center", tags="empty")
        for axis, v in self._guides:
            if axis == "x":
                cv.create_line(*self.to_canvas(v, 0), *self.to_canvas(v, ph), fill=ON_PAPER["accent"], dash=(6, 3),
                               tags="guide")
            else:
                cv.create_line(*self.to_canvas(0, v), *self.to_canvas(pw, v), fill=ON_PAPER["accent"], dash=(6, 3),
                               tags="guide")
        self._update_labels(over)

    def _draw_placement(self, i: int, overlap: bool, photos: dict):
        cv, lay = self.canvas, self.layout
        x0, y0, x1, y1 = lay.rect(i)
        (cx0, cy0), (cx1, cy1) = self.to_canvas(x0, y0), self.to_canvas(x1, y1)
        pic = lay.placements[i].picture
        tag = f"pl{i}"
        photo = self._photo(pic, max(1, round(cx1 - cx0)), max(1, round(cy1 - cy0)), photos)
        if photo is not None:
            cv.create_image(round(cx0), round(cy0), image=photo, anchor="nw", tags=("body", "thumb", tag))
            cv.create_rectangle(cx0, cy0, cx1, cy1, outline=ON_PAPER["outline"], tags=(tag,))
        else:
            cv.create_rectangle(cx0, cy0, cx1, cy1, fill=ON_PAPER["tile"], outline=ON_PAPER["control"],
                                tags=("body", tag))
            if cx1 - cx0 > px(40) and cy1 - cy0 > px(16):
                cv.create_text((cx0 + cx1) / 2, (cy0 + cy1) / 2, text=Path(lay.pictures[pic].source.path).name,
                               fill=ON_PAPER["muted"], font=(ui.FONT, 8), width=cx1 - cx0 - px(8), tags=(tag,))
        if overlap:
            cv.create_rectangle(cx0, cy0, cx1, cy1, outline=ON_PAPER["err"], width=px(2), tags=("overlap", tag))
        if i == self.selected:
            d = px(3)
            cv.create_rectangle(cx0 - d, cy0 - d, cx1 + d, cy1 + d, outline=ON_PAPER["accent"], width=px(2),
                                tags=("selection",))

    def _update_labels(self, over: set[int]):
        lay = self.layout
        orient = t("uspravno") if lay.orientation == PORTRAIT else t("položeno")
        self.info.configure(text=t("{paper} {orientation} · strana {n} od {total}", paper=lay.paper,
                                   orientation=orient, n=self.page + 1, total=lay.page_count))
        self.btn_prev.set_enabled(self.page > 0)
        self.btn_next.set_enabled(self.page < lay.page_count - 1)
        pages = sorted({lay.placements[i].page + 1 for i in over})
        if self.page + 1 in pages:
            text = t("Slike se preklapaju")
        elif pages:
            text = t("Slike se preklapaju na strani {pages}", pages=", ".join(map(str, pages)))
        else:
            text = ""
        self.overlap_label.configure(text=text)
        if text and not self.overlap_label.winfo_manager():
            self.overlap_label.pack(fill="x", pady=(px(6), 0), before=self.note)
        elif not text and self.overlap_label.winfo_manager():
            self.overlap_label.pack_forget()

    def _hit(self, x: float, y: float) -> int | None:
        here = self._on_page()
        order = ([self.selected] if self.selected in here else []) + [i for i in reversed(here) if i != self.selected]
        for i in order:
            x0, y0, x1, y1 = self.layout.rect(i)
            if x0 <= x <= x1 and y0 <= y <= y1:
                return i
        return None

    # ------------------------------------------------------------------ miš

    def _hover(self, e):
        hit = self._hit(*self.to_mm(e.x, e.y))
        self.canvas.configure(cursor="fleur" if hit is not None else "")

    def _press(self, e):
        self._commit_focused()           # pre pogotka: klik hvata sliku koja je posle upisa ispod miša
        self.canvas.focus_set()
        x, y = self.to_mm(e.x, e.y)
        i = self._hit(x, y)
        self.select(i)
        self._drag = None
        if i is not None:
            p = self.layout.placements[i]
            self._drag = {"i": i, "dx": x - p.x, "dy": y - p.y, "start": (p.x, p.y), "at": (e.x, e.y),
                          "moving": False}

    def _nav_target(self, e) -> FlatButton | None:
        try:
            w = self.top.winfo_containing(e.x_root, e.y_root)
        except (tk.TclError, KeyError):
            return None
        for b in (self.btn_prev, self.btn_next):
            if w is b:
                return b
        return None

    def _motion(self, e):
        d = self._drag
        if d is None:
            return
        if not d["moving"] and abs(e.x - d["at"][0]) + abs(e.y - d["at"][1]) < px(DRAG_START):
            return
        d["moving"] = True
        x, y = self.to_mm(e.x, e.y)
        self._guides = self.layout.move(d["i"], x - d["dx"], y - d["dy"], snap=not (e.state & ALT_MASK))
        target = self._nav_target(e)
        if target is not self._hover_btn:
            if self._hover_btn is not None:
                self._hover_btn._paint(False)
            if target is not None:
                target._paint(True)
            self._hover_btn = target
        self.redraw()

    def _release(self, e):
        d, self._drag = self._drag, None
        self._guides = []
        if self._hover_btn is not None:
            self._hover_btn._paint(False)
            self._hover_btn = None
        if d is not None and d["moving"]:
            target = self._nav_target(e)
            if target is not None:          # prevučeno na ◀ ili ▶: ista mesto na drugoj strani
                p = self.layout.placements[d["i"]]
                p.x, p.y = d["start"]
                if target is self.btn_prev and self.page > 0:
                    self.move_selected_to_page(self.page - 1)
                elif target is self.btn_next:
                    self.move_selected_to_page(self.page + 1)
        self.redraw()

    def _context(self, e):
        if e.type == tk.EventType.ButtonPress:
            i = self._hit(*self.to_mm(e.x, e.y))
            if i is None:
                return
            self.select(i)
            x, y = e.x_root, e.y_root
        else:
            if self.selected is None:
                return "break"
            x0, y0, x1, y1 = self.layout.rect(self.selected)
            cx, cy = self.to_canvas((x0 + x1) / 2, (y0 + y1) / 2)
            x, y = self.canvas.winfo_rootx() + int(cx), self.canvas.winfo_rooty() + int(cy)
        i = self.selected
        pic = self.layout.pictures[self.layout.placements[i].picture]
        menu = tk.Menu(self.top, tearoff=0)
        pages = tk.Menu(menu, tearoff=0)
        for n in range(self.layout.page_count):
            pages.add_command(label=t("Strana {n}", n=n + 1), state="disabled" if n == self.page else "normal",
                              command=lambda n=n: self.move_selected_to_page(n))
        pages.add_separator()
        pages.add_command(label=t("Nova strana"), command=lambda: self.move_selected_to_page(self.layout.page_count))
        menu.add_cascade(label=t("Premesti na stranu"), menu=pages)
        menu.add_command(label=t("Okreni 90°"), command=lambda: self._turn(self.layout.placements[i].picture))
        menu.add_command(label=t("Ukloni ovu kopiju"), command=self.delete_selected,
                         state="normal" if pic.copies > 1 else "disabled")
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()
        return "break"

    # ------------------------------------------------------------------ tastatura

    def _nudge(self, dx: float, dy: float):
        if self.selected is None or self.selected not in self._on_page():
            here = self._on_page()
            self.select(here[0] if here else None)
            return "break"
        self.layout.nudge(self.selected, dx, dy)
        self.redraw()
        return "break"

    def _tab(self, step: int):
        here = self._on_page()
        if not here:
            return None
        if self.selected not in here:
            self.select(here[0] if step > 0 else here[-1])
            return "break"
        k = here.index(self.selected) + step
        if 0 <= k < len(here):
            self.select(here[k])
            return "break"
        return None                     # posle poslednje slike Tab ide dalje kroz prozor

    def delete_selected(self):
        """Delete: ukloni izabranu kopiju (broj kopija −1); poslednja kopija ostaje."""
        i = self.selected
        if i is None:
            return
        lay = self.layout
        pic = lay.placements[i].picture
        mine = [j for j, p in enumerate(lay.placements) if p.picture == pic]
        if len(mine) <= 1:
            self.top.bell()
            return
        last = mine[-1]                 # set_copies uklanja poslednje dodate: izabrana ide na kraj
        lay.placements[i], lay.placements[last] = lay.placements[last], lay.placements[i]
        lay.set_copies(pic, len(mine) - 1)
        mine = [j for j, p in enumerate(lay.placements) if p.picture == pic]
        here = [j for j in mine if lay.placements[j].page == self.page]
        self.selected = (here or mine)[-1]
        self._reflow([pic])

    # ------------------------------------------------------------------ kraj

    def _after(self, name: str, ms: int, fn):
        old = self._after_ids.pop(name, None)
        if old:
            self.top.after_cancel(old)

        def run():
            self._after_ids.pop(name, None)
            if not self.closed:
                fn()
        self._after_ids[name] = self.top.after(ms, run)

    def _poll(self):
        got = []
        try:
            while True:
                got.append(self._thumbs.get_nowait())
        except queue.Empty:
            pass
        for pic, im in got:
            if im is not None:
                self._pil[pic] = im
                self.rows[pic].draw_thumb()
        if any(im is not None for _, im in got):
            self.redraw()
        if self._thread.is_alive() or not self._thumbs.empty():
            self._after("poll", 40, self._poll)

    def ok(self):
        if self.closed:
            return
        self._commit_all()
        lay = self.layout
        save_settings({**load_settings(), "raspored_papir": lay.paper, "raspored_orijentacija": lay.orientation,
                       "raspored_mera": self._last_preset})
        self.result = lay
        self._close()

    def cancel(self):
        if self.closed:
            return
        self.result = None
        self._close()

    def _close(self):
        self.closed = True
        self._stop.set()
        for aid in self._after_ids.values():
            try:
                self.top.after_cancel(aid)
            except tk.TclError:
                pass
        self._after_ids.clear()
        if self._theme is not None and hasattr(self._theme, "remove_listener"):
            self._theme.remove_listener(self._on_theme_change)
        try:
            self.top.grab_release()
            self.top.destroy()
        except tk.TclError:
            pass
        self._photos.clear()
        # Prekid kruga dijalog ↔ redovi: inače bi StringVar-e oslobodio GC u nekoj drugoj niti (Tk to ne dozvoljava)
        for row in self.rows:
            row.release()
        self.rows = []
