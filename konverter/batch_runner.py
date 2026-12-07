"""Serija konverzija u pozadini (zamena za App._work).

Dve trake rade istovremeno:
- glavna traka (jedan thread u ovom procesu): Office konverzije (Office → PDF, PDF → Word)
  redom kroz JEDNU OfficeSession, kao i Python konverzije kojima se prosleđuje nešto što
  ne može u drugi proces (npr. funkcija koja pita korisnika);
- procesi: ostale čisto-Python konverzije (PDF → PowerPoint/Excel/slike…). pdfplumber je
  čist Python (GIL), a PyMuPDF i pypdfium2 nisu thread-safe, pa thread-ovi nisu brži od
  rada redom; procesi jesu (merenja u integration/15-brzina.md).

    cancel = threading.Event()
    batch_runner.run(items, batch_runner.Options(out_dir=None, ppt_mode="editable"), events.put, cancel)

Događaji (isti kao do sada): ('start', item, n, total), ('page', item, d, total),
('done', item, dst), ('error', item, poruka, traceback), ('skipped', item, ime) kad izlaz
postoji pa je izabrano „Preskoči“, ('cancelled', item), ('finished',), plus
(vrsta, item, *args) za povratne pozive iz Options.event_kwargs. Stavka je bilo šta sa
atributima .path i .target. `emit` se zove iz više thread-ova.

Aplikacija mora na samom početku (pre Tk-a i provere jedne instance) da pozove
multiprocessing.freeze_support(). Zajednički skup procesa ostaje između serija; ako dve
serije rade istovremeno, druga dobija svoje procese.
"""

from __future__ import annotations

import multiprocessing
import os
import pickle
import queue
import threading
import time
import traceback
from collections import deque
from concurrent.futures import BrokenExecutor, Future, ProcessPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

import converter as cv
import output_options as oo
from applog import log
from i18n import t

DIALOG_CHECK_AFTER = 8        # sekundi pre nego što proverimo da li Office čeka na neki dijalog
HARD_TIMEOUT = 15 * 60        # posle ovoliko sekundi jedan Office fajl se prekida
KILL_GRACE = 10               # posle otkazivanja pomoćni procesi dobijaju još ovoliko sekundi
ABORT_GRACE = 3               # pri zatvaranju prozora: vreme da procesi obrišu nedovršene izlaze
MAX_WORKERS = 4               # izmereno: preko 4 procesa skoro da nema dobitka (vidi belešku)

AUTO, PROCESS, THREAD = "auto", "process", "thread"
_OFFICE_KINDS = {cv.WORD, cv.PPT, cv.EXCEL}


@dataclass
class Options:
    out_dir: Path | None = None
    ppt_mode: str = cv.PPT_EDITABLE
    convert_kwargs: dict = field(default_factory=dict)   # dodatno za cv.convert, isto za sve stavke
    item_kwargs: Callable | None = None      # item -> dict za cv.convert; ključ "out_dir" menja fasciklu
    prepare: Callable | None = None          # (item, emit) -> dict | None; glavna traka, pre konverzije
    event_kwargs: dict = field(default_factory=dict)     # {"ocr_progress": "ocr"}: povratni poziv → događaj
    post: Callable | None = None             # post(dst, progress=…) -> Path | None, posle uspešne konverzije
    workers: int = 0                         # 0 = automatski
    mode: str = AUTO                         # auto | process | thread (thread = sve redom, kao ranije)
    needs_office: Callable | None = None     # item -> bool; podrazumevano needs_office()
    quality: bool = False                    # kontrola kvaliteta posle konverzije (quality.py)


# Word dobija „Microsoft Print to PDF“ kao štampač svoje instance u converter.OfficeSession.app()
OfficeSession = cv.OfficeSession
pdf_printer = cv.pdf_printer


def needs_office(item) -> bool:
    """Office → PDF (i Office → bilo šta, preko PDF-a) i PDF → Word rade preko Office-a; ostalo je Python."""
    if item.target == cv.WORD:
        return True
    return cv.kind_of(item.path) in _OFFICE_KINDS


def default_workers(n_items: int = MAX_WORKERS) -> int:
    return max(1, min(n_items, MAX_WORKERS, (os.cpu_count() or 2) - 1))


def run(items, options, emit, cancel_event: threading.Event, *,
        session_factory=None, office_convert=None) -> None:
    """Blokira dok se sve ne završi; poslednji događaj je uvek ('finished',).
    `session_factory`/`office_convert` služe testovima (lažni Office)."""
    if isinstance(options, dict):
        options = Options(**options)
    _Runner(list(items), options, emit, cancel_event,
            session_factory or OfficeSession, office_convert or cv.convert).run()


def warm_up():
    """Pokreće jedan pomoćni proces unapred (uvoz biblioteka traje ~1,2 s), pa prva
    konverzija kreće odmah. Zvati posle pojave prozora, npr. root.after(1500, warm_up)."""
    try:
        _pools.get(default_workers()).ex.submit(_child_warm)
    except Exception:
        log.info("warm_up nije uspeo", exc_info=True)


def abort_all():
    """Za zatvaranje prozora tokom konverzije: odmah gasi Office instance i pomoćne
    procese koje su pokrenule aktivne serije (ništa tuđe)."""
    for r in list(_active):
        r.abort()


def shutdown():
    """Gasi pomoćne procese (pri zatvaranju aplikacije)."""
    _pools.close()


_active: set = set()
_KEY_TIME = datetime(2000, 1, 1)   # isto „vreme“ za sve stavke: {datum}/{vreme} ne razdvajaju imena


class _Cancelled(Exception):
    pass


class _ChildError(Exception):
    """Poruka greške i traceback iz pomoćnog procesa (uvek mogu da se prenesu kroz pickle)."""


class _ChildSkipped(Exception):
    """Izlaz već postoji, a izabrano je „Preskoči“ (oo.Skipped iz pomoćnog procesa)."""


# ---------------------------------------------------------------- skup procesa

class _Pool:
    def __init__(self, workers: int):
        ctx = multiprocessing.get_context("spawn")
        self.workers = workers
        self.q = ctx.Queue()
        self.cancel = ctx.Event()
        self.broken = False
        import i18n

        self.ex = ProcessPoolExecutor(max_workers=workers, mp_context=ctx, initializer=_child_init,
                                      initargs=(self.q, self.cancel, i18n.language()))

    def terminate(self):
        """Gasi samo svoje pomoćne procese; posle toga skup se više ne koristi."""
        self.broken = True
        for p in list((getattr(self.ex, "_processes", None) or {}).values()):
            try:
                p.terminate()
            except Exception:
                pass

    def close(self):
        try:
            self.ex.shutdown(wait=not self.broken, cancel_futures=True)
        except Exception:
            pass
        try:
            self.q.close()
            self.q.join_thread()
        except Exception:
            pass


class _Pools:
    """Jedan zajednički skup procesa ostaje između serija (procesi su već „topli“)."""

    def __init__(self):
        self.lock = threading.Lock()
        self.shared: _Pool | None = None
        self.busy = False

    def get(self, workers: int) -> _Pool:
        with self.lock:
            if self.shared is not None and (self.shared.broken or self.shared.workers != workers):
                if not self.busy:
                    self.shared.close()
                    self.shared = None
            if self.shared is None:
                self.shared = _Pool(workers)
            return self.shared

    def acquire(self, workers: int) -> _Pool:
        pool = self.get(workers)
        with self.lock:
            if self.busy or pool is not self.shared or pool.workers != workers or pool.broken:
                return _Pool(workers)  # druga serija već koristi zajednički skup
            self.busy = True
            pool.cancel.clear()
            return pool

    def release(self, pool: _Pool):
        with self.lock:
            if pool is self.shared:
                self.busy = False
                if not pool.broken:
                    return
                self.shared = None
        pool.close()

    def warm(self) -> bool:
        return self.shared is not None and not self.shared.broken

    def close(self):
        with self.lock:
            pool, self.shared = self.shared, None
        if pool is not None:
            pool.terminate()
            pool.close()


_pools = _Pools()


# ---------------------------------------------------------------- serija

class _Runner:
    def __init__(self, items, opts: Options, emit, cancel: threading.Event, session_factory, office_convert):
        self.items, self.o, self.emit, self.cancel = items, opts, emit, cancel
        self.session_factory, self.office_convert = session_factory, office_convert
        self.total = len(items)
        self.run_id = f"{os.getpid()}-{id(self)}-{time.monotonic()}"
        self.started_n = 0
        self.lock = threading.Lock()
        self.key_free = threading.Condition(self.lock)
        self.state: dict[int, str] = {}           # id(item) -> start | end
        self.keys: dict[int, tuple] = {}          # id(item) -> (fascikla, ime, cilj)
        self.busy_keys: set = set()
        self.kwargs: dict[int, dict] = {}
        # glavna traka (Office)
        self.session = None
        self.started_at: float | None = None
        self.dialog_message: str | None = None
        self.last_dialog_check = 0.0
        self.killed_session = None
        # procesi
        self.pool: _Pool | None = None
        self.futures: dict[Future, int] = {}
        self.ready: deque = deque()               # stavke spremne za procese
        self.waiting: list = []                   # čekaju da se oslobodi isto izlazno ime
        self.process_left = 0
        self.cancel_at: float | None = None
        self.broken: list = []
        self.retried = False
        self.ix = {id(it): i for i, it in enumerate(items)}
        # Izlazi ove serije (oo.resolve_destination ih nikad ne prepisuje). Pomoćni procesi
        # dobijaju kopiju, pa se njihovi rezultati ovde dopisuju čim stignu.
        self.reserved = opts.convert_kwargs.get("reserved")

    # ------------------------------------------------------------ zajedničko

    def _base_kwargs(self, item) -> dict:
        kw = {"ppt_mode": self.o.ppt_mode, **self.o.convert_kwargs}
        if self.o.item_kwargs:
            kw.update(self.o.item_kwargs(item) or {})
        return kw

    def _out_dir(self, item):
        return self.kwargs.get(id(item), {}).get("out_dir") or self.o.out_dir

    def _key(self, item) -> tuple:
        """Dve stavke koje bi dobile isto izlazno ime ne smeju istovremeno: obe bi videle da
        fajl ne postoji i pisale u istu putanju. Ime se računa po šablonu (oo.render_name)
        sa istim vremenom za sve, pa šablon „{vreme}“ pušta stavke jednu po jednu."""
        folder = self._out_dir(item) or item.path.parent
        kw = self.kwargs.get(id(item)) or self._base_kwargs(item)
        name = item.path.stem
        opts = kw.get("opts")
        if opts is not None:
            ext = item.target
            if item.target == cv.IMAGES:
                ext = (kw.get("image_opts") or {}).get("fmt", "png")
            try:
                name = Path(oo.render_name(item.path, ext, opts, kw.get("n", 1), now=_KEY_TIME)).stem
            except Exception:
                log.info("Ne mogu da izračunam ime izlaza za %s", item.path, exc_info=True)
        return (str(Path(folder)).lower(), name.lower(), item.target)

    def _claim(self, item, wait: bool) -> bool:
        key = self._key(item)
        with self.key_free:
            while key in self.busy_keys:
                if not wait or self.cancel.is_set():
                    return False
                self.key_free.wait(0.2)
            self.busy_keys.add(key)
            self.keys[id(item)] = key
            return True

    def _start(self, item):
        with self.lock:
            if self.state.get(id(item)):
                return
            self.state[id(item)] = "start"
            self.started_n += 1
            n = self.started_n
        self.emit(("start", item, n, self.total))

    def _page(self, item, d, total):
        if self.state.get(id(item)) == "start":
            self.emit(("page", item, d, total))

    def _event(self, kind, item, *args):
        if self.state.get(id(item)) == "start":
            self.emit((kind, item, *args))

    def _end(self, item, kind, *payload):
        if kind != "cancelled":  # aplikacija očekuje 'start' pre ishoda
            self._start(item)
        with self.key_free:
            key = self.keys.pop(id(item), None)
            if key is not None:
                self.busy_keys.discard(key)
                self.key_free.notify_all()
            if self.state.get(id(item)) == "end":
                return
            self.state[id(item)] = "end"
        self.emit((kind, item, *payload))

    def _call_kwargs(self, item, cancelled) -> dict:
        """Argumenti za convert u ovom procesu: povratni pozivi iz event_kwargs postaju događaji."""
        kw = dict(self.kwargs.get(id(item), {}))
        kw.pop("out_dir", None)
        for name, kind in self.o.event_kwargs.items():
            def forward(*args, kind=kind):
                if cancelled():
                    raise _Cancelled
                if self.started_at is not None:  # dug OCR pre Office-a ne sme da okine HARD_TIMEOUT
                    self.started_at = time.monotonic()
                self._event(kind, item, *args)
            kw[name] = forward
        return kw

    def _needs_office(self, it) -> bool:
        """Office treba i za PDF → PowerPoint kad je uključena provera položaja teksta
        kroz PowerPoint (izmenjivi slajdovi i „Verni izgled“)."""
        if self.o.needs_office:
            return self.o.needs_office(it)
        if needs_office(it):
            return True
        return (it.target == cv.PPT and self.o.ppt_mode != cv.PPT_IMAGES
                and (bool(self.o.convert_kwargs.get("pptx_refine")) or self.o.quality)
                and cv.kind_of(it.path) == cv.PDF)

    def _quality(self, it, dst, session):
        """Kontrola kvaliteta rezultata: događaj („quality“, stavka, izveštaj)."""
        if not self.o.quality or self.cancel.is_set():
            return
        try:
            import quality

            if not quality.applies(it.path, it.target):
                return
            if it.target != cv.EXCEL and session is None:
                return
            mode = self.kwargs.get(id(it), {}).get("word_mode") or self.o.convert_kwargs.get("word_mode")
            rep = quality.assess(it.path, dst, it.target, session, mode=mode)
            if rep:
                self._event("quality", it, rep)
        except Exception:
            log.exception("Kontrola kvaliteta nije uspela: %s", dst)

    # ------------------------------------------------------------ glavna petlja

    def run(self):
        _active.add(self)
        is_office = self._needs_office
        office = [it for it in self.items if is_office(it)]
        py = [it for it in self.items if not is_office(it)]
        mode = self.o.mode
        if mode == AUTO:  # jedan Python fajl bez Office-a: hladan proces se ne isplati (~1,2 s)
            mode = PROCESS if len(py) > 1 or office or _pools.warm() else THREAD
        main_lane = list(office) if mode == PROCESS else list(self.items)
        candidates = py if mode == PROCESS else []
        failed = False
        try:
            if not self.o.prepare:  # bez pripreme procesi kreću odmah, paralelno sa glavnom trakom
                self._route(candidates, main_lane)
                candidates = []
            lane = threading.Thread(target=self._main_lane, args=(main_lane, candidates), daemon=True)
            lane.start()
            while lane.is_alive() or self.process_left:
                self._submit_ready()
                self._drain_progress(0.15)
                self._collect_futures()
                self._watch_cancel()
                self._watchdog()
            self._drain_progress(0)
        except Exception:
            failed = True
            log.exception("Greška u seriji konverzija")
            self.abort()
            for it in self.items:
                if self.state.get(id(it)) != "end":
                    self._end(it, "error", t("Neočekivana greška: konverzija je prekinuta."))
        finally:
            if self.pool is not None:
                if failed:
                    self.pool.terminate()
                _pools.release(self.pool)
                self.pool = None
            _active.discard(self)
            self.emit(("finished",))
    def _route(self, candidates, main_lane):
        """Python stavke idu u procese ako im se argumenti mogu preneti, inače u glavnu traku."""
        for it in candidates:
            if id(it) not in self.kwargs:
                self.kwargs[id(it)] = self._base_kwargs(it)
            try:
                pickle.dumps((self.kwargs[id(it)], self.o.post, list(self.o.event_kwargs)))
            except Exception:
                main_lane.append(it)
                continue
            with self.lock:
                self.process_left += 1
                self.ready.append(it)

    def _watch_cancel(self):
        if not self.cancel.is_set():
            return
        s = self.session
        if s is not None and s is not self.killed_session:
            self.killed_session = s
            s.kill_all()
        with self.key_free:
            self.key_free.notify_all()
        if self.pool is not None:
            if self.cancel_at is None:
                self.cancel_at = time.monotonic()
                self.pool.cancel.set()
                for f in self.futures:
                    f.cancel()
            elif time.monotonic() - self.cancel_at > KILL_GRACE:
                self.pool.terminate()

    def abort(self):
        self.cancel.set()
        if self.session is not None:
            self.session.kill_all()
        if self.pool is not None:
            self.pool.cancel.set()
            # Kratko vreme da procesi sami prekinu i obrišu delimične izlaze (npr. slike strana)
            deadline = time.monotonic() + ABORT_GRACE
            while time.monotonic() < deadline:
                try:
                    if all(f.done() for f in list(self.futures)):
                        break
                except RuntimeError:
                    pass
                time.sleep(0.05)
            self.pool.terminate()

    # ------------------------------------------------------------ glavna traka

    def _main_lane(self, items, candidates):
        session = None
        try:
            if self.o.prepare:
                for it in list(items) + list(candidates):
                    if self.cancel.is_set():
                        break
                    kw = self._base_kwargs(it)
                    extra = self.o.prepare(it, self.emit)
                    if extra is None:  # korisnik je odustao od ovog fajla
                        self._end(it, "cancelled")
                        continue
                    self.kwargs[id(it)] = {**kw, **extra}
                    if it in candidates:
                        self._route([it], items)
                items = [it for it in items if self.state.get(id(it)) != "end"]
            for it in items:
                if self.cancel.is_set():
                    self._end(it, "cancelled")
                    continue
                self.kwargs.setdefault(id(it), self._base_kwargs(it))
                if not self._claim(it, wait=True):
                    self._end(it, "cancelled")
                    continue
                office = self._needs_office(it)
                if office and (session is None or session.killed):  # posle prekida: svež Office
                    if session is not None:
                        self.session = None
                        session.__exit__(None, None, None)
                    session = self.session_factory().__enter__()
                    self.session = session
                self.dialog_message = None
                self._start(it)
                self.started_at = time.monotonic() if office else None
                cancelled = self.cancel.is_set

                def progress(d, n, it=it):
                    if cancelled():
                        raise _Cancelled
                    self._page(it, d, n)

                try:
                    fn = self.office_convert if office else cv.convert
                    dst = Path(fn(session, it.path, it.target, self._out_dir(it), progress=progress,
                                  **self._call_kwargs(it, cancelled)))
                    if self.o.post:
                        dst = Path(self.o.post(dst, progress=progress) or dst)
                    self._quality(it, dst, session)
                    self._end(it, "done", dst)
                except oo.Skipped as e:
                    self._end(it, "skipped", str(e))
                except Exception as e:
                    if self.cancel.is_set():
                        self._end(it, "cancelled")
                    else:
                        log.exception("Konverzija nije uspela: %s -> %s", it.path, it.target)
                        self._end(it, "error", self.dialog_message or str(e) or e.__class__.__name__,
                                  traceback.format_exc())
                finally:
                    self.started_at = None
        finally:
            if session is not None:
                self.session = None
                session.__exit__(None, None, None)

    def _watchdog(self):
        """Office ponekad otvori dijalog (licenca, prijava…) koji se ne vidi i čeka zauvek."""
        started, session = self.started_at, self.session
        if started is None or session is None or session.killed:
            return
        elapsed = time.monotonic() - started
        if elapsed > HARD_TIMEOUT:
            self.dialog_message = t("Konverzija je trajala predugo pa je prekinuta.")
            session.kill_all()
        elif elapsed > DIALOG_CHECK_AFTER and time.monotonic() - self.last_dialog_check > 2:
            self.last_dialog_check = time.monotonic()
            try:
                dialogs = session.blocking_dialogs()
            except Exception:
                dialogs = []
            if dialogs:
                self.dialog_message = cv.explain_dialog(*dialogs[0])
                log.info("Office čeka na dijalog: %s", dialogs[0])
                session.kill_all()

    # ------------------------------------------------------------ procesi

    def _submit_ready(self):
        with self.lock:
            fresh = list(self.ready)
            self.ready.clear()
        pending = self.waiting + fresh
        self.waiting = []
        for it in pending:
            if self.cancel.is_set():
                self._process_end(it, "cancelled")
            elif self._claim(it, wait=False):
                if self.pool is None:
                    self.pool = _pools.acquire(self.o.workers or default_workers())
                f = self.pool.ex.submit(_child_convert, self.run_id, self.ix[id(it)], str(it.path), it.target,
                                        _str(self._out_dir(it)), self._child_kwargs(it), self.o.post,
                                        self.o.event_kwargs)
                self.futures[f] = self.ix[id(it)]
            else:
                self.waiting.append(it)

    def _child_kwargs(self, it) -> dict:
        kw = dict(self.kwargs[id(it)])
        kw.pop("out_dir", None)
        if isinstance(kw.get("reserved"), set):
            kw["reserved"] = _snapshot(kw["reserved"])
        return kw

    def _process_end(self, it, kind, *payload):
        with self.lock:
            self.process_left -= 1
        self._end(it, kind, *payload)

    def _drain_progress(self, timeout: float):
        q = self.pool.q if self.pool is not None else None
        if q is None:
            if timeout:
                time.sleep(timeout)
            return
        deadline = time.monotonic() + timeout
        while True:
            try:
                msg = q.get(timeout=max(0.0, deadline - time.monotonic())) if timeout else q.get_nowait()
            except (queue.Empty, OSError, ValueError, EOFError):
                return
            if msg[0] != self.run_id:
                continue  # zaostala poruka prethodne serije
            it, kind = self.items[msg[1]], msg[2]
            if kind == "start":
                self._start(it)
            elif kind == "page":
                self._page(it, *msg[3:])
            elif kind == "event":
                self._event(msg[3], it, *msg[4])
            if time.monotonic() >= deadline:
                return

    def _collect_futures(self):
        for f in [f for f in self.futures if f.done()]:
            it = self.items[self.futures.pop(f)]
            if f.cancelled():
                self._process_end(it, "cancelled")
                continue
            e = f.exception()
            if e is None:
                if self.reserved is not None:
                    self.reserved.add(Path(f.result()))
                if self.state.get(id(it)) == "start":
                    self._quality(it, Path(f.result()), None)
                self._process_end(it, "done", Path(f.result()))
            elif isinstance(e, _Cancelled) or self.cancel.is_set():
                self._process_end(it, "cancelled")
            elif isinstance(e, BrokenExecutor):
                self.broken.append(it)
            elif isinstance(e, _ChildSkipped):
                self._process_end(it, "skipped", str(e))
            elif isinstance(e, _ChildError) and len(e.args) > 1:
                self._process_end(it, "error", e.args[0], e.args[1])
            else:
                self._process_end(it, "error", str(e) or e.__class__.__name__)
        if self.broken and not self.futures:
            self._recover()

    def _recover(self):
        """Pomoćni proces se srušio (npr. pad u MuPDF-u) i ceo skup je neupotrebljiv. Stavka
        koja je radila dobija grešku, a one koje nisu ni počele idu jednom u nove procese."""
        broken, self.broken = self.broken, []
        log.info("Pomoćni proces se srušio; pogođeno stavki: %d", len(broken))
        self.pool.terminate()
        _pools.release(self.pool)
        self.pool = None
        for it in broken:
            if self.state.get(id(it)) == "start" or self.retried:
                self._process_end(it, "error", t("Konverzija ovog fajla je srušila pomoćni proces."))
            else:
                with self.key_free:  # ključ se ponovo zauzima pri slanju
                    self.busy_keys.discard(self.keys.pop(id(it), None))
                self.waiting.append(it)
        self.retried = True


def _str(p) -> str | None:
    return str(p) if p else None


def _snapshot(items: set) -> set:
    """Kopija skupa koji glavna traka možda baš tada dopunjuje."""
    for _ in range(20):
        try:
            return set(items)
        except RuntimeError:
            time.sleep(0.01)
    return set()


# ---------------------------------------------------------------- pomoćni proces

_q = None
_cancel = None


def _child_init(q, cancel_ev, language=None):
    global _q, _cancel
    _q, _cancel = q, cancel_ev
    # Kad glavni proces nestane (pad, „End task“), pomoćni proces ne sme da ostane: drugi
    # pomoćni procesi drže red poslova otvorenim, pa sam ne bi primetio da je ostao sam
    threading.Thread(target=_exit_with_parent, daemon=True).start()
    try:  # spawn ne nasleđuje dnevnik ni jezik glavnog procesa
        import applog
        import i18n

        applog.setup_logging()
        if language:
            i18n.set_language(language)
    except Exception:
        pass
    try:  # interfejs ostaje brz dok procesi rade punom snagom
        import ctypes

        ctypes.windll.kernel32.SetPriorityClass(ctypes.windll.kernel32.GetCurrentProcess(), 0x4000)
    except Exception:
        pass


def _exit_with_parent():
    try:
        parent = multiprocessing.parent_process()
        if parent is not None:
            parent.join()
            os._exit(0)
    except Exception:
        pass


def _child_warm():
    """Uvozi biblioteke unapred, pa prva prava konverzija u tom procesu kreće odmah."""
    import importlib

    for name in ("pymupdf", "pypdfium2", "pptx", "openpyxl", "PIL.Image", "pdf_pptx", "pdf_excel",
                 "page_range", "pdf_password", "ocr"):
        try:
            importlib.import_module(name)
        except Exception:
            pass
    return True


def _child_convert(run_id: str, idx: int, src: str, target: str, out_dir: str | None, kwargs: dict,
                   post, event_kwargs: dict) -> str:
    _q.put((run_id, idx, "start"))

    def progress(d, n):
        if _cancel.is_set():
            raise _Cancelled
        _q.put((run_id, idx, "page", d, n))

    for name, kind in event_kwargs.items():
        def forward(*args, kind=kind):
            if _cancel.is_set():
                raise _Cancelled
            _q.put((run_id, idx, "event", kind, args))
        kwargs[name] = forward

    if _cancel.is_set():
        raise _Cancelled
    try:
        dst = cv.convert(None, src, target, out_dir, progress=progress, **kwargs)
        if post:
            dst = post(Path(dst), progress=progress) or dst
        return str(dst)
    except oo.Skipped as e:
        raise _ChildSkipped(str(e)) from None
    except Exception as e:
        if _cancel.is_set():
            raise _Cancelled from None
        log.exception("Konverzija u pomoćnom procesu nije uspela: %s", src)
        raise _ChildError(str(e) or e.__class__.__name__, traceback.format_exc()) from None
