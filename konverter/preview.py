"""Prozor „Pregled“: original levo, rezultat desno, sa sinhronizovanim stranama.

    import preview
    preview.open_preview(root, src_path, result_path)   # result_path može biti None
    preview.close_all()                                  # pri zatvaranju aplikacije

PDF crta pypdfium2 u jednom pozadinskom thread-u (pdfium nije thread-safe), pa se
UI nikad ne zamrzava. Word/PowerPoint/Excel fajl se prvo pretvara u privremeni PDF
preko Office-a, u posebnom thread-u sa sopstvenom OfficeSession.
"""

from __future__ import annotations

import atexit
import heapq
import itertools
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
from collections import OrderedDict
from pathlib import Path
from tkinter import ttk

import converter as cv
import ui_common as ui
from applog import log
from i18n import t
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings

ZOOM_PAGE, ZOOM_WIDTH, ZOOM_100, ZOOM_CUSTOM = "page", "width", "100", "custom"
ZOOM_MIN, ZOOM_MAX, ZOOM_STEP = 0.25, 4.0, 1.15
MAX_PIXELS = 24_000_000          # najveća slika jedne strane (širina × visina)
CACHE_BYTES = 200 * 2**20        # keš iscrtanih strana po prozoru
THUMB_W = 104                    # širina sličice pre skaliranja ekrana
MARGIN = 14
DIALOG_CHECK_AFTER = 8           # sekundi pre provere da li Office čeka na skriveni dijalog
PREP_TIMEOUT = 5 * 60

# Ako converter.py dobije PDFIUM_LOCK, pregled i konverzija ne crtaju pdfium-om istovremeno
PDFIUM_LOCK = getattr(cv, "PDFIUM_LOCK", None) or threading.RLock()

# Boje koje nisu u osnovnoj paleti ui_common.C; tema (#13) ih dodaje u C pod ovim ključevima
_FALLBACK = {"canvas": "#E8EBF1", "shadow": "#D2D8E3", "outline": "#CBD2DF", "trough": "#E3E7F0"}


def _c(key: str) -> str:
    return C.get(key, _FALLBACK[key])


_APP_OF = {cv.WORD: "Word", cv.PPT: "PowerPoint", cv.EXCEL: "Excel"}
_windows: list["PreviewWindow"] = []


# ---------------------------------------------------------------- privremeni PDF-ovi

_office_pdfs: dict[tuple, Path] = {}
_tmp_root: Path | None = None
_tmp_lock = threading.Lock()


def _tmp_dir() -> Path:
    global _tmp_root
    with _tmp_lock:
        if _tmp_root is None or not _tmp_root.exists():
            _tmp_root = Path(tempfile.mkdtemp(prefix="kf_pregled_"))
        return _tmp_root


def _file_key(path: Path) -> tuple:
    st = path.stat()
    return str(path).lower(), st.st_mtime_ns, st.st_size


def cached_office_pdf(path: Path) -> Path | None:
    try:
        hit = _office_pdfs.get(_file_key(path))
    except OSError:
        return None
    return hit if hit and hit.exists() else None


def office_to_pdf(session: cv.OfficeSession, path: Path) -> Path:
    """Privremeni PDF za Word/PowerPoint/Excel fajl; isti fajl se ne pretvara dvaput."""
    hit = cached_office_pdf(path)
    if hit:
        return hit
    key = _file_key(path)
    out = Path(tempfile.mkdtemp(dir=_tmp_dir()))
    pdf = cv.convert(session, path, cv.PDF, out_dir=out)
    short = out / "p.pdf"  # kratko ime: pdfium i MAX_PATH
    os.replace(_long(pdf), short)
    _office_pdfs[key] = short
    return short


def _end_session(session: cv.OfficeSession):
    """PowerPoint ima samo jednu instancu: ako je radio i pre nas (npr. glavna konverzija),
    DispatchEx se zakačio na njega, pa ga ne gasimo — samo otpuštamo vezu."""
    if "PowerPoint" in session._apps and not session._pids.get("PowerPoint"):
        session._apps.pop("PowerPoint")
    session.__exit__(None, None, None)


def _cleanup_tmp():
    if _tmp_root is not None:
        shutil.rmtree(_tmp_root, ignore_errors=True)


atexit.register(_cleanup_tmp)


def _region(cnv: tk.Canvas) -> tuple[float, float, float, float]:
    parts = str(cnv.cget("scrollregion")).split()
    return tuple(float(v) for v in parts) if len(parts) == 4 else (0.0, 0.0, 0.0, 0.0)


def _long(path: Path) -> str:
    s = str(path)
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


# ---------------------------------------------------------------- crtanje strana

class Renderer:
    """Sav rad sa pdfium-om u jednom thread-u. Rezultati idu u `out` kao događaji:
    ("opened", key, [(w, h)…]), ("page", slot, key, strana, scale, PIL slika), ("error", key, poruka).

    Svaki zahtev ima `slot` (npr. glavni prikaz levo); noviji zahtev za isti slot
    poništava stariji, pa brzo listanje ne pravi red čekanja."""

    def __init__(self, out: queue.Queue):
        self.out = out
        self._heap: list = []
        self._latest: dict = {}
        self._ids = itertools.count(1)
        self._cond = threading.Condition()
        self._docs: dict = {}
        self._cache: OrderedDict = OrderedDict()
        self._cache_bytes = 0
        self._cache_lock = threading.Lock()
        self._stopped = False
        self._thread = threading.Thread(target=self._run, name="pregled-crtanje", daemon=True)
        self._thread.start()

    def _push(self, prio: int, slot, task: tuple):
        with self._cond:
            if self._stopped:
                return
            rid = next(self._ids)
            if slot is not None:
                self._latest[slot] = rid
            heapq.heappush(self._heap, (prio, rid, slot, task))
            self._cond.notify()

    def open(self, key, path: Path):
        self._push(0, None, ("open", key, Path(path)))

    def request(self, key, page: int, scale: float, slot, prio: int = 1):
        self._push(prio, slot, ("render", key, page, scale))

    def cached(self, key, page: int, scale: float):
        with self._cache_lock:
            img = self._cache.get((key, page, scale))
            if img is not None:
                self._cache.move_to_end((key, page, scale))
            return img

    def stop(self):
        with self._cond:
            self._stopped = True
            self._heap.clear()
            self._cond.notify()

    def join(self, timeout: float | None = None):
        self._thread.join(timeout)

    def _run(self):
        while True:
            with self._cond:
                while not self._heap and not self._stopped:
                    self._cond.wait()
                if self._stopped:
                    break
                _, rid, slot, task = heapq.heappop(self._heap)
                if slot is not None and self._latest.get(slot) != rid:
                    continue
            try:
                with PDFIUM_LOCK:
                    self._do(slot, task)
            except Exception as e:
                log.exception("Pregled: greška pri crtanju %s", task[:2])
                self.out.put(("error", task[1], str(e) or e.__class__.__name__))
        with PDFIUM_LOCK:
            for doc in self._docs.values():
                try:
                    doc.close()
                except Exception:
                    pass
        self._docs.clear()
        with self._cache_lock:
            self._cache.clear()

    def _do(self, slot, task: tuple):
        import pypdfium2 as pdfium

        if task[0] == "open":
            _, key, path = task
            try:
                s = str(path)
                doc = pdfium.PdfDocument(s if len(s) < 240 else open(_long(path), "rb"), autoclose=True)
            except pdfium.PdfiumError as e:
                msg = t("PDF je zaštićen lozinkom.") if "password" in str(e).lower() \
                    else t("Ne mogu da otvorim PDF: {e}", e=e)
                self.out.put(("error", key, msg))
                return
            self._docs[key] = doc
            self.out.put(("opened", key, [tuple(doc.get_page_size(i)) for i in range(len(doc))]))
            return

        _, key, page, scale = task
        img = self.cached(key, page, scale)
        if img is None:
            doc = self._docs.get(key)
            if doc is None or page >= len(doc):
                return
            p = doc[page]
            try:
                img = p.render(scale=scale, may_draw_forms=False).to_pil()
            finally:
                p.close()
            self._store((key, page, scale), img)
        self.out.put(("page", slot, key, page, scale, img))

    def _store(self, k, img):
        size = lambda im: im.width * im.height * len(im.getbands())  # noqa: E731
        with self._cache_lock:
            self._cache[k] = img
            self._cache_bytes += size(img)
            while self._cache_bytes > CACHE_BYTES and len(self._cache) > 1:
                _, old = self._cache.popitem(last=False)
                self._cache_bytes -= size(old)


# ---------------------------------------------------------------- pomoćne računice

def base_scale() -> float:
    """Piksela po PDF tački za 100% (prava veličina na ekranu, uz skaliranje)."""
    return ui.S * 96 / 72


def fit_scale(mode: str, page_size: tuple[float, float], area: tuple[int, int], zoom: float = 1.0) -> float:
    w, h = page_size
    aw, ah = max(40, area[0]), max(40, area[1])
    if mode == ZOOM_WIDTH:
        s = aw / w
    elif mode == ZOOM_PAGE:
        s = min(aw / w, ah / h)
    else:
        s = base_scale() * zoom
    s = max(0.02, s)
    if w * h * s * s > MAX_PIXELS:
        s = (MAX_PIXELS / (w * h)) ** 0.5
    return round(s, 3)


def thumb_layout(sizes: list[tuple[float, float]], width: int, gap: int, top: int) -> list[tuple[int, int]]:
    """(y, visina) za svaku sličicu jednu ispod druge."""
    out, y = [], top
    for w, h in sizes:
        th = max(8, min(int(width * h / w), width * 3))
        out.append((y, th))
        y += th + gap
    return out


# ---------------------------------------------------------------- prozor

class _Side:
    def __init__(self, role: str, path: Path):
        self.role = role                 # "original" | "result"
        self.path = path
        self.kind = cv.kind_of(path)
        self.state = "loading"           # prep | loading | ready | error
        self.message = ""
        self.sizes: list[tuple[float, float]] = []
        self.photo = None
        self.shown: tuple | None = None  # (strana, scale) na ekranu
        self.pending: tuple | None = None
        self.canvas: tk.Canvas | None = None
        self.vsb = self.hsb = self.info = self.spinner = None
        self.spinning = False


class PreviewWindow:
    def __init__(self, parent: tk.Misc, src: Path, result: Path | None = None):
        self.parent = parent
        self.src = Path(src)
        self.result = Path(result) if result and Path(result).exists() else None
        self.events: queue.Queue = queue.Queue()
        self.renderer = Renderer(self.events)
        self.sides = [_Side("original", self.src)]
        if self.result:
            self.sides.append(_Side("result", self.result))
        self.page = 0
        self.closed = False
        self._session: cv.OfficeSession | None = None
        self._prep_started: float | None = None
        self._prep_t0 = time.time()
        self._prep_shown_secs = -1
        self._dialog_message: str | None = None
        self._last_dialog_check = 0.0
        self._after_ids: dict[str, str] = {}
        self._edge_hits = 0
        self._last_flip = 0.0
        self._scroll_end_page: int | None = None
        self._thumb_rows: list[tuple[int, int]] = []
        self._thumb_photos: dict[int, object] = {}
        self._thumb_want: dict[int, tuple] = {}

        prefs = load_settings()
        z = prefs.get("pregled_zoom", ZOOM_PAGE)
        self.zoom = 1.0
        self.zoom_mode = ZOOM_CUSTOM if z == ZOOM_100 else z if z in (ZOOM_PAGE, ZOOM_WIDTH) else ZOOM_PAGE

        w = self.win = tk.Toplevel(parent)
        w.title(t("Pregled — {name}", name=self.src.name))
        w.configure(bg=C["bg"])
        w.minsize(px(800), px(460))   # traka sa stranama i zumom staje cela (i na engleskom)
        self._place(prefs)
        self._style()
        self._build()
        self._bind_keys()
        w.protocol("WM_DELETE_WINDOW", self.close)
        self._start_loading()
        self._show_page()
        self._after("poll", 30, self._poll)
        self._theme = sys.modules.get("theme")  # tamni režim (#13), ako ga aplikacija koristi
        if self._theme is not None and hasattr(self._theme, "add_listener"):
            self._theme.add_listener(self._on_theme_change)
        w.lift()
        w.focus_force()
        log.info("Pregled: %s | %s", self.src, self.result)

    # ------------------------------------------------------------------ izgled

    def _place(self, prefs: dict):
        w = self.win
        sw, sh = w.winfo_screenwidth(), w.winfo_screenheight()
        m = re.fullmatch(r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", str(prefs.get("pregled_geometry", "")))
        if m and int(m[1]) <= sw and int(m[2]) <= sh and -px(20) < int(m[3]) < sw - px(100) \
                and -px(20) < int(m[4]) < sh - px(100):
            w.geometry(m[0])
        else:
            gw, gh = min(px(1280), int(sw * 0.9)), min(px(860), int(sh * 0.88))
            w.geometry(f"{gw}x{gh}+{(sw - gw) // 2}+{max(0, (sh - gh) // 2 - px(20))}")
        if prefs.get("pregled_maximized"):
            w.state("zoomed")

    def _style(self):
        st = ttk.Style(self.win)
        for orient in ("Vertical", "Horizontal"):
            st.configure(f"Pv.{orient}.TScrollbar", background=_c("trough"), troughcolor=C["card"],
                         bordercolor=C["card"], arrowcolor=C["muted"], lightcolor=_c("trough"), darkcolor=_c("trough"))
        st.configure("Pv.Horizontal.TProgressbar", troughcolor=_c("trough"), background=C["accent"],
                     bordercolor=_c("trough"), lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(4))

    def _on_theme_change(self, _effective=None):
        if self.closed:
            return
        self._style()
        for side in self.sides:
            side.canvas.configure(bg=_c("canvas"))
            side.canvas.master.configure(bg=_c("canvas"))
            side.shown = None  # nacrtaj iznova (slika strane je u kešu)
        self._layout_thumbs()
        self._show_page()

    def _icon_button(self, master, glyph: str, fallback: str, command) -> FlatButton:
        b = FlatButton(master, glyph if ui.ICON_FONT else fallback, command)
        b.configure(padx=px(10), font=(ui.ICON_FONT, 10) if ui.ICON_FONT else (ui.FONT, 11, "bold"))
        return b

    def _build(self):
        w = self.win
        wrap = tk.Frame(w, bg=C["bg"], padx=px(16), pady=px(12))
        wrap.pack(fill="both", expand=True)

        # Gore: naslov, strane, zum
        bar = tk.Frame(wrap, bg=C["bg"])
        bar.pack(fill="x")
        # Zum se pakuje prvi: na uskom prozoru skraćuje se naslov, ne dugmad za zum
        zoom = tk.Frame(bar, bg=C["bg"])
        zoom.pack(side="right")
        tk.Label(bar, text=t("Pregled"), font=(ui.FONT_TITLE, 14), bg=C["bg"], fg=C["text"]).pack(side="left")

        nav = tk.Frame(bar, bg=C["bg"])
        nav.pack(side="left", padx=(px(24), 0))
        self.btn_prev = self._icon_button(nav, "", "‹", lambda: self.go(self.page - 1))
        self.btn_prev.pack(side="left")
        tk.Label(nav, text=t("Strana"), font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"]).pack(side="left", padx=(px(10), px(6)))
        self.page_var = tk.StringVar(value="1")
        self.page_entry = tk.Entry(nav, textvariable=self.page_var, width=4, justify="center", font=(ui.FONT, 10),
                                   relief="flat", bg=C["card"], fg=C["text"], highlightthickness=1,
                                   highlightbackground=C["border"], highlightcolor=C["accent"])
        self.page_entry.pack(side="left", ipady=px(3))
        self.page_entry.bind("<Return>", self._on_page_entry)
        self.page_entry.bind("<KP_Enter>", self._on_page_entry)
        self.page_entry.bind("<FocusOut>", lambda e: self._update_nav())
        self.total_label = tk.Label(nav, text="/ –", font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"])
        self.total_label.pack(side="left", padx=(px(6), px(10)))
        self.btn_next = self._icon_button(nav, "", "›", lambda: self.go(self.page + 1))
        self.btn_next.pack(side="left")

        self.zoom_seg = Segmented(zoom, [(ZOOM_PAGE, t("Cela strana")), (ZOOM_WIDTH, t("Prilagodi širini")),
                                         (ZOOM_100, "100%")], self._seg_value(), self.set_zoom_mode)
        self.zoom_seg.pack(side="right")
        self.btn_zoom_in = self._icon_button(zoom, "", "+", lambda: self.zoom_by(ZOOM_STEP))
        self.btn_zoom_in.pack(side="right", padx=(0, px(12)))
        self.zoom_label = tk.Label(zoom, text="", width=5, font=(ui.FONT, 10), bg=C["bg"], fg=C["text"])
        self.zoom_label.pack(side="right", padx=px(4))
        self.btn_zoom_out = self._icon_button(zoom, "", "−", lambda: self.zoom_by(1 / ZOOM_STEP))
        self.btn_zoom_out.pack(side="right")

        # Dole: prečice i dugmad
        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(side="bottom", fill="x", pady=(px(12), 0))
        self.hint = tk.Label(bottom, text=t("← →  ili  PgUp / PgDn: strane   ·   Ctrl + točkić: zum   ·   Esc: zatvori"),
                             font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w", justify="left")
        self.hint.bind("<Configure>", lambda e: self.hint.configure(wraplength=max(50, e.width)))
        if self.result:
            self.btn_open_result = FlatButton(bottom, t("Otvori rezultat"), lambda: self._open(self.result), primary=True)
            self.btn_open_result.pack(side="right")
        self.btn_open_src = FlatButton(bottom, t("Otvori original"), lambda: self._open(self.src),
                                       primary=not self.result)
        self.btn_open_src.pack(side="right", padx=(0, px(8)))
        self.btn_reveal = FlatButton(bottom, t("Prikaži u fascikli"), self._reveal)
        self.btn_reveal.pack(side="right", padx=(0, px(8)))
        self.hint.pack(side="left", fill="x", expand=True, padx=(0, px(12)))   # posle dugmadi: savet se prelama

        # Sredina: sličice + strane
        body = tk.Frame(wrap, bg=C["bg"])
        body.pack(fill="both", expand=True, pady=(px(12), 0))

        strip = tk.Frame(body, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        strip.pack(side="left", fill="y")
        self.thumbs = tk.Canvas(strip, width=px(THUMB_W + 28), bg=C["card"], highlightthickness=0, cursor="hand2")
        tsb = ttk.Scrollbar(strip, orient="vertical", command=self._thumbs_yview, style="Pv.Vertical.TScrollbar")
        self.thumbs.configure(yscrollcommand=lambda a, b: self._on_thumbs_scrolled(tsb, a, b))
        self.thumbs.pack(side="left", fill="y")
        self.thumbs.bind("<Button-1>", self._on_thumb_click)
        self.thumbs.bind("<MouseWheel>", lambda e: (self.thumbs.yview_scroll(-1 if e.delta > 0 else 1, "units"), "break")[1])
        self.thumbs.configure(yscrollincrement=px(40))

        panes = tk.Frame(body, bg=C["bg"])
        panes.pack(side="left", fill="both", expand=True, padx=(px(12), 0))
        for col, side in enumerate(self.sides):
            panes.columnconfigure(col, weight=1, uniform="pane")
            self._build_pane(panes, side, col)
        panes.rowconfigure(0, weight=1)
        self._update_zoom_ui()
        self._update_nav()

    def _build_pane(self, master, side: _Side, col: int):
        card = tk.Frame(master, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else px(10), 0))
        head = tk.Frame(card, bg=C["card"], padx=px(12), pady=px(7))
        head.pack(fill="x")
        role = t("ORIGINAL") if side.role == "original" else t("REZULTAT")
        tk.Label(head, text=role, font=(ui.FONT, 8, "bold"), bg=C["card"],
                 fg=C["accent"] if side.role == "result" else C["muted"]).pack(side="left")
        side.info = tk.Label(head, text="", font=(ui.FONT, 9), bg=C["card"], fg=C["muted"])
        side.info.pack(side="right")
        tk.Label(head, text=side.path.name, font=(ui.FONT, 10), bg=C["card"], fg=C["text"],
                 anchor="w").pack(side="left", fill="x", expand=True, padx=(px(10), px(10)))
        tk.Frame(card, bg=C["border"], height=1).pack(fill="x")

        area = tk.Frame(card, bg=_c("canvas"))
        area.pack(fill="both", expand=True)
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)
        cnv = side.canvas = tk.Canvas(area, bg=_c("canvas"), highlightthickness=0, yscrollincrement=px(24),
                                      xscrollincrement=px(24))
        cnv.grid(row=0, column=0, sticky="nsew")
        side.vsb = ttk.Scrollbar(area, orient="vertical", command=lambda *a, s=side: self._scroll(s, "y", *a),
                                 style="Pv.Vertical.TScrollbar")
        side.hsb = ttk.Scrollbar(area, orient="horizontal", command=lambda *a, s=side: self._scroll(s, "x", *a),
                                 style="Pv.Horizontal.TScrollbar")
        cnv.configure(yscrollcommand=side.vsb.set, xscrollcommand=side.hsb.set)
        side.spinner = ttk.Progressbar(cnv, style="Pv.Horizontal.TProgressbar", mode="indeterminate", length=px(160))
        cnv.bind("<Configure>", lambda e: self._schedule("resize", 120, self._show_page))
        cnv.bind("<MouseWheel>", lambda e, s=side: self._on_wheel(e, s))
        cnv.bind("<ButtonPress-1>", lambda e: (e.widget.scan_mark(e.x, e.y), self.win.focus_set()))
        cnv.bind("<B1-Motion>", lambda e, s=side: (e.widget.scan_dragto(e.x, e.y, gain=1), self._sync_scroll(s)))

    # ------------------------------------------------------------------ učitavanje

    def _start_loading(self):
        jobs = []
        for i, side in enumerate(self.sides):
            if not side.path.exists():
                side.state, side.message = "error", t("Fajl više ne postoji.")
            elif side.kind == cv.PDF:
                self.renderer.open(i, side.path)
            elif side.kind is None:
                side.state, side.message = "error", t("Pregled ovog formata nije podržan.")
            elif side.kind == getattr(cv, "IMAGE", None):  # slika: privremeni PDF odmah, bez Office-a
                try:
                    self.renderer.open(i, office_to_pdf(None, side.path))
                except Exception as e:
                    log.exception("Pregled: slika %s", side.path)
                    side.state, side.message = "error", str(e) or e.__class__.__name__
            elif (hit := cached_office_pdf(side.path)) is not None:
                self.renderer.open(i, hit)
            else:
                side.state = "prep"
                jobs.append((i, side.path))
            self._update_info(side)
        if jobs:
            self._prep_t0 = time.time()
            threading.Thread(target=self._prepare, args=(jobs,), name="pregled-office", daemon=True).start()

    def _prepare(self, jobs: list[tuple[int, Path]]):
        """Pozadinski thread: Office pravi privremeni PDF. OfficeSession radi CoInitialize u ovom thread-u."""
        session, pending = None, [i for i, _ in jobs]
        try:
            for i, path in jobs:
                if session is None or session.killed:
                    if session is not None:
                        _end_session(session)
                    session = cv.OfficeSession().__enter__()
                    self._session = session
                self._dialog_message = None
                self._prep_started = time.time()
                try:
                    self.events.put(("prepared", i, office_to_pdf(session, path)))
                except Exception as e:
                    log.exception("Pregled: Office nije napravio PDF za %s", path)
                    self.events.put(("prep_error", i, self._dialog_message or str(e) or e.__class__.__name__))
                finally:
                    self._prep_started = None
                    pending.remove(i)
        except Exception as e:
            log.exception("Pregled: ne mogu da pokrenem Office")
            for i in pending:
                self.events.put(("prep_error", i, str(e) or e.__class__.__name__))
        finally:
            if session is not None:
                _end_session(session)
            self._session = None

    def _watchdog(self):
        session, started = self._session, self._prep_started
        if session is None or started is None or session.killed:
            return
        elapsed = time.time() - started
        if elapsed > PREP_TIMEOUT:
            self._dialog_message = t("Priprema pregleda je trajala predugo pa je prekinuta.")
            session.kill_all()
        elif elapsed > DIALOG_CHECK_AFTER and time.time() - self._last_dialog_check > 2:
            self._last_dialog_check = time.time()
            try:
                dialogs = session.blocking_dialogs()
            except Exception:
                dialogs = []
            if dialogs:
                self._dialog_message = cv.explain_dialog(*dialogs[0])
                session.kill_all()

    def _poll(self):
        if self.closed:
            return
        self._watchdog()
        changed = False
        try:
            while True:
                ev = self.events.get_nowait()
                kind = ev[0]
                if kind == "page":
                    self._on_rendered(*ev[1:])
                    continue
                side = self.sides[ev[1]]
                if kind == "opened":
                    side.sizes = ev[2]
                    side.state, side.message = ("ready", "") if side.sizes else ("error", t("Dokument nema nijednu stranu."))
                elif kind == "prepared":
                    side.state = "loading"
                    self.renderer.open(ev[1], ev[2])
                elif kind in ("error", "prep_error"):
                    side.state, side.message = "error", ev[2]
                self._update_info(side)
                changed = True
        except queue.Empty:
            pass
        if changed:
            self.page = min(self.page, max(0, self.page_count() - 1))
            self._layout_thumbs()
            self._show_page()
        secs = int(time.time() - self._prep_t0)
        if secs != self._prep_shown_secs:  # brojač sekundi dok Office radi
            self._prep_shown_secs = secs
            for side in self.sides:
                if side.state == "prep":
                    self._draw(side)
        self._after("poll", 30, self._poll)

    def _update_info(self, side: _Side):
        label = cv.TARGET_LABELS.get(side.kind, side.path.suffix.lstrip(".").upper())
        if side.state == "ready":
            label += "  ·  " + t("{n} str.", n=len(side.sizes))
        side.info.configure(text=label)

    # ------------------------------------------------------------------ strane

    def page_count(self) -> int:
        return max((len(s.sizes) for s in self.sides if s.state == "ready"), default=0)

    def go(self, page: int, from_end: bool = False):
        total = self.page_count()
        if total == 0:
            return
        page = max(0, min(total - 1, page))
        self._scroll_end_page = page if from_end else None
        if page != self.page:
            self.page = page
            self._show_page()
        else:
            self._update_nav()

    def scale_for(self, side: _Side, page: int) -> float:
        # Meri se okvir oko platna (ne platno), jer se platno suzi kad se pojavi traka za pomeranje
        area, m = side.canvas.master, 2 * px(MARGIN)
        aw, ah = area.winfo_width() - m, area.winfo_height() - m
        w, h = side.sizes[page]
        if self.zoom_mode == ZOOM_WIDTH and h * aw / w > ah:
            aw -= side.vsb.winfo_reqwidth()  # strana je viša od prozora: biće i uspravna traka
        return fit_scale(self.zoom_mode, side.sizes[page], (aw, ah), self.zoom)

    def _show_page(self):
        if self.closed:
            return
        for i, side in enumerate(self.sides):
            self._show_side(i, side)
        self._update_nav()
        self._update_zoom_ui()
        self._highlight_thumb()

    def _show_side(self, i: int, side: _Side):
        if side.state != "ready" or self.page >= len(side.sizes) or side.canvas.winfo_width() < 20:
            side.photo, side.shown, side.pending = None, None, None
            self._draw(side)
            return
        scale = self.scale_for(side, self.page)
        want = (self.page, scale)
        if side.shown != want:
            img = self.renderer.cached(i, self.page, scale)
            if img is not None:
                self._set_image(side, want, img)
            else:
                if side.shown and side.shown[0] != self.page:
                    side.photo, side.shown = None, None  # stara strana ne sme da zbunjuje
                side.pending = want
                self.renderer.request(i, self.page, scale, ("main", i), prio=1)
                self._draw(side)
        else:
            self._draw(side)
        for d in (1, -1):  # unapred spremi susedne strane
            p = self.page + d
            if 0 <= p < len(side.sizes):
                s = self.scale_for(side, p)
                if self.renderer.cached(i, p, s) is None:
                    self.renderer.request(i, p, s, ("pre", i, d), prio=3)

    def _on_rendered(self, slot, key, page, scale, img):
        if slot is None or self.closed:
            return
        if slot[0] == "main":
            side = self.sides[key]
            if side.pending == (page, scale):
                self._set_image(side, (page, scale), img)
        elif slot[0] == "thumb":
            i = slot[1]
            if self._thumb_want.get(i) == (key, scale) and i < len(self._thumb_rows):
                from PIL import ImageTk

                photo = ImageTk.PhotoImage(img, master=self.win)
                self._thumb_photos[i] = photo
                y, _ = self._thumb_rows[i]
                self.thumbs.create_image(self._thumb_x(), y, image=photo, anchor="nw", tags=("img",))
                self.thumbs.tag_raise("frame")
                self.thumbs.tag_raise("hl")

    def _set_image(self, side: _Side, want: tuple, img):
        from PIL import ImageTk

        same_page = side.shown is not None and side.shown[0] == want[0]
        keep = (side.canvas.xview()[0], side.canvas.yview()[0]) if same_page else None
        side.photo = ImageTk.PhotoImage(img, master=self.win)
        side.shown, side.pending = want, None
        self._draw(side)
        cnv = side.canvas
        if keep:
            cnv.xview_moveto(keep[0])
            cnv.yview_moveto(keep[1])
        else:  # nova strana: vodoravno na sredinu, uspravno na vrh (ili dno kad se ide unazad)
            tw = _region(cnv)[2]
            cnv.xview_moveto(max(0.0, (tw - cnv.winfo_width()) / 2 / tw) if tw else 0.0)
            cnv.yview_moveto(1.0 if self._scroll_end_page == want[0] else 0.0)
            self._edge_hits = 0

    def _draw(self, side: _Side):
        cnv = side.canvas
        cnv.delete("all")
        W, H = cnv.winfo_width(), cnv.winfo_height()
        m = px(MARGIN)
        if side.photo is not None:
            iw, ih = side.photo.width(), side.photo.height()
            tw, th = max(W, iw + 2 * m), max(H, ih + 2 * m)
            x, y = (tw - iw) // 2, (th - ih) // 2
            cnv.create_rectangle(x + px(2), y + px(2), x + iw + px(2), y + ih + px(2), fill=_c("shadow"), outline="")
            cnv.create_image(x, y, image=side.photo, anchor="nw")
            cnv.create_rectangle(x - 1, y - 1, x + iw, y + ih, outline=_c("outline"))
            cnv.configure(scrollregion=(0, 0, tw, th))
            self._toggle_bars(side, tw > W + 2, th > H + 2)
            side.spinner.stop()
            side.spinning = False
            return
        cnv.configure(scrollregion=(0, 0, W, H))
        self._toggle_bars(side, False, False)
        text, color = self._side_message(side)
        cnv.create_text(W / 2, H / 2 - px(10), text=text, font=(ui.FONT, 10), fill=color,
                        width=max(50, W - 4 * m), justify="center")
        if side.state == "prep":
            cnv.create_window(W / 2, H / 2 + px(34), window=side.spinner)
            if not side.spinning:
                side.spinner.start(15)
                side.spinning = True
        else:
            side.spinner.stop()
            side.spinning = False

    def _side_message(self, side: _Side) -> tuple[str, str]:
        if side.state == "prep":
            app = _APP_OF.get(side.kind, "Office")
            secs = int(time.time() - self._prep_t0)
            detail = t("{app} pravi privremeni PDF ({s} s).", app=app, s=secs) if secs >= 3 \
                else t("{app} pravi privremeni PDF.", app=app)
            return t("Pripremam pregled…") + "\n" + detail, C["text"]
        if side.state == "error":
            return t("Pregled nije moguć.") + "\n" + side.message, C["err"]
        if side.state == "ready" and self.page >= len(side.sizes):
            return t("Ovaj dokument nema stranu {p}.\nUkupno strana: {n}.", p=self.page + 1, n=len(side.sizes)), C["muted"]
        return t("Učitavam…"), C["muted"]

    @staticmethod
    def _toggle_bars(side: _Side, x: bool, y: bool):
        for bar, on, opts in ((side.vsb, y, {"row": 0, "column": 1, "sticky": "ns"}),
                              (side.hsb, x, {"row": 1, "column": 0, "sticky": "ew"})):
            if on and not bar.winfo_ismapped():
                bar.grid(**opts)
            elif not on and bar.winfo_ismapped():
                bar.grid_remove()

    # ------------------------------------------------------------------ pomeranje

    def _scroll(self, side: _Side, axis: str, *args):
        (side.canvas.yview if axis == "y" else side.canvas.xview)(*args)
        self._sync_scroll(side)

    def _sync_scroll(self, src: _Side):
        x, y = src.canvas.xview()[0], src.canvas.yview()[0]
        for side in self.sides:
            if side is not src and side.photo is not None:
                side.canvas.xview_moveto(x)
                side.canvas.yview_moveto(y)

    def _on_wheel(self, e, side: _Side):
        step = -1 if e.delta > 0 else 1
        if e.state & 0x4:  # Ctrl
            self.zoom_by(ZOOM_STEP if step < 0 else 1 / ZOOM_STEP)
            return "break"
        cnv = side.canvas
        if e.state & 0x1:  # Shift: vodoravno
            cnv.xview_scroll(step * 3, "units")
            self._sync_scroll(side)
            return "break"
        top, bottom = cnv.yview()
        fits = top <= 0.001 and bottom >= 0.999
        at_edge = (step > 0 and bottom >= 0.999) or (step < 0 and top <= 0.001)
        if at_edge:
            # Na kraju strane: jedan dodatni zarez točkića prelazi na sledeću (da se ne preskoči slučajno)
            self._edge_hits += 1
            if (fits or self._edge_hits >= 2) and time.time() - self._last_flip > 0.25 \
                    and 0 <= self.page + step < self.page_count():
                self._last_flip = time.time()
                self.go(self.page + step, from_end=step < 0)
            return "break"
        self._edge_hits = 0
        cnv.yview_scroll(step * 3, "units")
        self._sync_scroll(side)
        return "break"

    # ------------------------------------------------------------------ zum

    def _seg_value(self) -> str:
        if self.zoom_mode == ZOOM_CUSTOM:
            return ZOOM_100 if abs(self.zoom - 1) < 1e-3 else ZOOM_CUSTOM
        return self.zoom_mode

    def effective_zoom(self) -> float:
        if self.zoom_mode == ZOOM_CUSTOM:
            return self.zoom
        side = next((s for s in self.sides if s.state == "ready" and self.page < len(s.sizes)), None)
        if side is None or side.canvas.winfo_width() < 20:
            return 1.0
        return self.scale_for(side, self.page) / base_scale()

    def set_zoom_mode(self, mode: str):
        if mode == ZOOM_100:
            self.zoom_mode, self.zoom = ZOOM_CUSTOM, 1.0
        else:
            self.zoom_mode = mode
        self._save_prefs()
        self._show_page()

    def zoom_by(self, factor: float):
        self.zoom = max(ZOOM_MIN, min(ZOOM_MAX, self.effective_zoom() * factor))
        self.zoom_mode = ZOOM_CUSTOM
        self._schedule("zoom", 60, self._show_page)  # Ctrl+točkić šalje mnogo događaja
        self._update_zoom_ui()

    def _update_zoom_ui(self):
        self.zoom_seg.value = self._seg_value()
        self.zoom_seg._paint()
        self.zoom_label.configure(text=f"{round(self.effective_zoom() * 100)}%")
        self.btn_zoom_out.set_enabled(self.effective_zoom() > ZOOM_MIN + 1e-3)
        self.btn_zoom_in.set_enabled(self.effective_zoom() < ZOOM_MAX - 1e-3)

    # ------------------------------------------------------------------ sličice

    def _thumb_x(self) -> int:
        return (int(self.thumbs.cget("width")) - px(THUMB_W)) // 2

    def _thumb_source(self, page: int) -> int | None:
        """Sličica se pravi od originala; strane kojih u originalu nema uzimaju se iz rezultata."""
        for i, side in enumerate(self.sides):
            if side.state == "ready" and page < len(side.sizes):
                return i
        return None

    def _layout_thumbs(self):
        cnv = self.thumbs
        cnv.delete("all")
        self._thumb_photos.clear()
        self._thumb_want.clear()
        n = self.page_count()
        sizes = [self.sides[self._thumb_source(p)].sizes[p] for p in range(n)]
        self._thumb_rows = thumb_layout(sizes, px(THUMB_W), px(32), px(12))
        x, tw = self._thumb_x(), px(THUMB_W)
        for p, (y, th) in enumerate(self._thumb_rows):
            cnv.create_rectangle(x - 1, y - 1, x + tw, y + th, fill="#FFFFFF", outline="")
            cnv.create_rectangle(x - 1, y - 1, x + tw, y + th, outline=_c("outline"), tags=("frame",))
            cnv.create_text(x + tw / 2, y + th + px(12), text=str(p + 1), font=(ui.FONT, 9), fill=C["muted"])
        end = self._thumb_rows[-1][0] + self._thumb_rows[-1][1] + px(32) if self._thumb_rows else 0
        cnv.configure(scrollregion=(0, 0, int(cnv.cget("width")), end))
        self._highlight_thumb()
        self._request_thumbs()

    def _request_thumbs(self):
        if self.closed or not self._thumb_rows:
            return
        cnv = self.thumbs
        top, bottom = cnv.canvasy(0), cnv.canvasy(cnv.winfo_height())
        span = bottom - top
        for p, (y, th) in enumerate(self._thumb_rows):
            if y + th < top - span or y > bottom + span or p in self._thumb_want:
                continue
            i = self._thumb_source(p)
            if i is None:
                continue
            scale = round(px(THUMB_W) / self.sides[i].sizes[p][0], 3)
            self._thumb_want[p] = (i, scale)
            self.renderer.request(i, p, scale, ("thumb", p), prio=5)

    def _highlight_thumb(self):
        cnv = self.thumbs
        cnv.delete("hl")
        if not (0 <= self.page < len(self._thumb_rows)):
            return
        y, th = self._thumb_rows[self.page]
        x, tw, g = self._thumb_x(), px(THUMB_W), px(4)
        cnv.create_rectangle(x - g, y - g, x + tw + g - 1, y + th + g - 1, outline=C["accent"], width=px(2), tags=("hl",))
        cnv.create_text(x + tw / 2, y + th + px(12), text=str(self.page + 1), font=(ui.FONT, 9, "bold"),
                        fill=C["accent"], tags=("hl",))
        # Drži označenu sličicu u vidnom polju
        end = _region(cnv)[3] or 1.0
        top, bottom = cnv.canvasy(0), cnv.canvasy(cnv.winfo_height())
        if y - g < top or y + th + px(24) > bottom:
            cnv.yview_moveto(max(0.0, (y - px(40)) / end))

    def _thumbs_yview(self, *args):
        self.thumbs.yview(*args)

    def _on_thumbs_scrolled(self, bar: ttk.Scrollbar, first, last):
        bar.set(first, last)
        need = float(first) > 0.001 or float(last) < 0.999
        if need and not bar.winfo_ismapped():
            bar.pack(side="right", fill="y")
        elif not need and bar.winfo_ismapped():
            bar.pack_forget()
        self._schedule("thumbs", 60, self._request_thumbs)

    def _on_thumb_click(self, e):
        y = self.thumbs.canvasy(e.y)
        for p, (ty, th) in enumerate(self._thumb_rows):
            if ty - px(6) <= y <= ty + th + px(24):
                self.go(p)
                break

    # ------------------------------------------------------------------ tastatura i dugmad

    def _bind_keys(self):
        w = self.win

        def key(fn, entry_ok=False):
            def handler(e):
                if not entry_ok and w.focus_get() is self.page_entry:
                    return None
                fn()
                return "break"
            return handler

        for seq, fn in (("<Left>", lambda: self.go(self.page - 1)), ("<Right>", lambda: self.go(self.page + 1)),
                        ("<Home>", lambda: self.go(0)), ("<End>", lambda: self.go(self.page_count() - 1)),
                        ("<Up>", lambda: self._key_scroll(-1)), ("<Down>", lambda: self._key_scroll(1)),
                        ("<space>", self.close)):
            w.bind(seq, key(fn))
        for seq, fn in (("<Prior>", lambda: self.go(self.page - 1)), ("<Next>", lambda: self.go(self.page + 1)),
                        ("<Escape>", self.close),
                        ("<Control-plus>", lambda: self.zoom_by(ZOOM_STEP)),
                        ("<Control-equal>", lambda: self.zoom_by(ZOOM_STEP)),
                        ("<Control-KP_Add>", lambda: self.zoom_by(ZOOM_STEP)),
                        ("<Control-minus>", lambda: self.zoom_by(1 / ZOOM_STEP)),
                        ("<Control-KP_Subtract>", lambda: self.zoom_by(1 / ZOOM_STEP)),
                        ("<Control-Key-0>", lambda: self.set_zoom_mode(ZOOM_PAGE)),
                        ("<Control-Key-1>", lambda: self.set_zoom_mode(ZOOM_100))):
            w.bind(seq, key(fn, entry_ok=True))

    def _key_scroll(self, step: int):
        side = next((s for s in self.sides if s.photo is not None), None)
        if side is not None:
            side.canvas.yview_scroll(step * 3, "units")
            self._sync_scroll(side)

    def _on_page_entry(self, _=None):
        try:
            self.go(int(self.page_var.get().strip()) - 1)
        except ValueError:
            pass
        self._update_nav()
        self.win.focus_set()
        return "break"

    def _update_nav(self):
        total = self.page_count()
        if self.win.focus_get() is not self.page_entry or not total:
            self.page_var.set(str(self.page + 1) if total else "–")
        self.total_label.configure(text=f"/ {total}" if total else "/ –")
        self.btn_prev.set_enabled(self.page > 0)
        self.btn_next.set_enabled(self.page < total - 1)

    def _open(self, path: Path | None):
        try:
            os.startfile(path)
        except OSError as e:
            log.exception("Pregled: ne mogu da otvorim %s", path)
            self.hint.configure(text=t("Ne mogu da otvorim fajl: {e}", e=e.strerror or e), fg=C["err"])

    def _reveal(self):
        target = self.result if self.result and self.result.exists() else self.src
        subprocess.Popen(["explorer", "/select,", str(target)])

    # ------------------------------------------------------------------ zatvaranje

    def _after(self, name: str, ms: int, fn):
        self._after_ids[name] = self.win.after(ms, fn)

    def _schedule(self, name: str, ms: int, fn):
        """Odloži poziv i spoji uzastopne (promena veličine, točkić)."""
        if self.closed:
            return
        old = self._after_ids.get(name)
        if old:
            self.win.after_cancel(old)
        self._after_ids[name] = self.win.after(ms, fn)

    def _save_prefs(self):
        s = load_settings()
        s["pregled_zoom"] = ZOOM_100 if self._seg_value() == ZOOM_100 else (
            self.zoom_mode if self.zoom_mode != ZOOM_CUSTOM else s.get("pregled_zoom", ZOOM_PAGE))
        try:
            zoomed = self.win.state() == "zoomed"
            s["pregled_maximized"] = zoomed
            if not zoomed and self.win.state() == "normal":
                s["pregled_geometry"] = self.win.geometry()
        except tk.TclError:
            pass
        save_settings(s)

    def close(self, kill_office: bool = False):
        """Zatvara prozor. Office koji priprema pregled sam završava i zatvara se
        (rezultat ostaje u kešu), osim ako je kill_office=True (izlaz iz aplikacije)."""
        if self.closed:
            return
        self._save_prefs()
        self.closed = True
        if self._theme is not None and hasattr(self._theme, "remove_listener"):
            try:
                self._theme.remove_listener(self._on_theme_change)
            except Exception:
                pass
        if kill_office and self._session is not None:
            self._session.kill_all()
        self.renderer.stop()
        for aid in self._after_ids.values():
            try:
                self.win.after_cancel(aid)
            except tk.TclError:
                pass
        self.win.destroy()
        if self in _windows:
            _windows.remove(self)
        try:
            self.parent.focus_set()
        except tk.TclError:
            pass


def open_preview(parent: tk.Misc, src_path: str | Path, result_path: str | Path | None = None) -> PreviewWindow:
    """Otvara „Pregled“. Ako je isti par već otvoren, samo ga dovodi napred."""
    src = Path(src_path).resolve()
    result = Path(result_path).resolve() if result_path else None
    for w in _windows:
        if w.src == src and w.result == (result if result and result.exists() else None) and not w.closed:
            w.win.deiconify()
            w.win.lift()
            w.win.focus_force()
            return w
    w = PreviewWindow(parent, src, result)
    _windows.append(w)
    return w


def close_all():
    """Za izlaz iz aplikacije: zatvara sve preglede i gasi Office koji su oni pokrenuli."""
    for w in list(_windows):
        w.close(kill_office=True)
    _cleanup_tmp()
