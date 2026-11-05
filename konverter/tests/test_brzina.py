"""Test za batch_runner (#15 Brzina i veličina).

    py -I -X utf8 konverter\\tests\\test_brzina.py            # lažni Office + pravi Python procesi (~30 s)
    py -I -X utf8 konverter\\tests\\test_brzina.py --office   # + pravi Word (RTF → PDF, PDF → Word)

Probni fajlovi: %TEMP%\\kf_brzina (brišu se na kraju).
"""

from __future__ import annotations

import multiprocessing
import os
import queue
import shutil
import sys
import tempfile
import threading
import time
from dataclasses import dataclass
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import batch_runner as br  # noqa: E402
import converter as cv  # noqa: E402

ROOT = Path(tempfile.gettempdir()) / "kf_brzina"


@dataclass(eq=False)
class Item:
    path: Path
    target: str


def make_pdf(path: Path, pages: int):
    import pymupdf

    doc = pymupdf.open()
    for p in range(pages):
        page = doc.new_page(width=595, height=842)
        page.insert_text((50, 60), f"Strana {p + 1}", fontsize=18)
        x0, y0, cw, rh = 50, 120, 95, 20
        for r in range(9):
            page.draw_line((x0, y0 + r * rh), (x0 + 5 * cw, y0 + r * rh))
        for c in range(6):
            page.draw_line((x0 + c * cw, y0), (x0 + c * cw, y0 + 8 * rh))
        for r in range(8):
            for c in range(5):
                txt = f"Kol {c}" if r == 0 else f"{(r * 13 + c * 7) * 1.25:.2f}"
                page.insert_text((x0 + c * cw + 4, y0 + r * rh + 14), txt, fontsize=9)
    doc.save(str(path))
    doc.close()


def collect(items, options, cancel=None, timeout=300, on_event=None, **kw):
    """Pokreće run() u thread-u (kao aplikacija) i vraća listu događaja."""
    q: queue.Queue = queue.Queue()
    cancel = cancel or threading.Event()
    th = threading.Thread(target=br.run, args=(items, options, q.put, cancel), kwargs=kw, daemon=True)
    th.start()
    events = []
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        try:
            ev = q.get(timeout=0.1)
        except queue.Empty:
            continue
        events.append(ev)
        if on_event:
            on_event(ev)
        if ev[0] == "finished":
            break
    th.join(10)
    assert not th.is_alive(), "run() nije završio"
    assert events and events[-1] == ("finished",), events[-3:]
    return events


def outcome(events, item):
    ends = [e for e in events if len(e) > 1 and e[1] is item and e[0] in ("done", "error", "cancelled")]
    assert len(ends) == 1, (item, ends)
    return ends[0]


def check_order(events, items):
    """Svaka stavka: tačno jedan ishod; 'start' pre ishoda; brojevi n su 1..k bez ponavljanja."""
    starts = [e for e in events if e[0] == "start"]
    assert sorted(e[2] for e in starts) == list(range(1, len(starts) + 1)), starts
    assert all(e[3] == len(items) for e in starts)
    for it in items:
        end = outcome(events, it)
        if end[0] != "cancelled":
            i_start = next(i for i, e in enumerate(events) if e[0] == "start" and e[1] is it)
            assert i_start < events.index(end)


# ---------------------------------------------------------------- lažni Office

class FakeSession:
    made: list = []

    def __init__(self):
        self.killed = False
        self.dialogs: list = []
        self.thread = None
        self.closed = False
        FakeSession.made.append(self)

    def __enter__(self):
        self.thread = threading.get_ident()
        return self

    def __exit__(self, *exc):
        self.closed = True

    def kill_all(self):
        self.killed = True

    def blocking_dialogs(self):
        return list(self.dialogs)


class FakeOffice:
    """convert() za Office stavke: beleži thread i preklapanja, piše mali izlazni fajl."""

    def __init__(self, delay=0.3, behave=None):
        self.delay, self.behave = delay, behave or {}
        self.active = 0
        self.max_active = 0
        self.calls = []
        self.lock = threading.Lock()

    def __call__(self, session, src, target, out_dir, progress=None, ppt_mode=None, **kw):
        with self.lock:
            self.active += 1
            self.max_active = max(self.max_active, self.active)
        try:
            self.calls.append((Path(src).name, threading.get_ident(), session, kw))
            assert session.thread == threading.get_ident(), "sesija se koristi iz drugog thread-a"
            how = self.behave.get(Path(src).name)
            if how == "kill":
                session.kill_all()
                raise cv.ConversionError("Office je pao")
            if how == "dialog":
                session.dialogs = [("Word", "Microsoft 365 License Agreement")]
                end = time.monotonic() + 10
                while not session.killed and time.monotonic() < end:
                    time.sleep(0.05)
                raise cv.ConversionError("RPC server nije dostupan")
            if how == "slow":
                end = time.monotonic() + 10
                while not session.killed and time.monotonic() < end:
                    time.sleep(0.05)
                if session.killed:
                    raise cv.ConversionError("prekinuto")
            time.sleep(self.delay)
            if progress:
                progress(1, 1)
            if "ocr_progress" in kw:
                kw["ocr_progress"](1, 2)
            dst = Path(out_dir or Path(src).parent) / f"{Path(src).stem}.{target}"
            dst.write_bytes(b"x")
            return dst
        finally:
            with self.lock:
                self.active -= 1


def post_pid(dst: Path, progress=None):
    """Korak posle konverzije (mora biti funkcija modula da bi išla u drugi proces): beleži PID."""
    dst.with_name(dst.name + ".pid").write_text(str(os.getpid()))
    if progress:
        progress(99, 99)


def post_crash(dst: Path, progress=None):
    """Simulira pad pomoćnog procesa (npr. u MuPDF-u) za fajl čije ime počinje sa „pad“."""
    if dst.name.startswith("pad"):
        os._exit(3)


def pid_of(dst: Path) -> int:
    return int(dst.with_name(dst.name + ".pid").read_text())


def office_file(name: str) -> Path:
    p = ROOT / "in" / name
    p.write_bytes(b"x")
    return p


# ---------------------------------------------------------------- testovi

def test_basics():
    assert br.needs_office(Item(Path("a.docx"), cv.PDF))
    assert br.needs_office(Item(Path("a.xlsx"), cv.PDF))
    assert br.needs_office(Item(Path("a.pdf"), cv.WORD))
    assert not br.needs_office(Item(Path("a.pdf"), cv.EXCEL))
    assert not br.needs_office(Item(Path("a.pdf"), cv.PPT))
    assert not br.needs_office(Item(Path("a.jpg"), cv.PDF))  # slike → PDF (#08) su čist Python
    assert 1 <= br.default_workers(10) <= br.MAX_WORKERS
    assert br.default_workers(1) == 1
    print("  osnovno OK")


def test_office_sequential_one_session(pdfs):
    FakeSession.made.clear()
    office = FakeOffice(delay=0.2)
    items = [Item(office_file(f"o{i}.docx"), cv.PDF) for i in range(4)] + [Item(pdfs[0], cv.WORD)]
    ev = collect(items, {"out_dir": ROOT / "out"}, session_factory=FakeSession, office_convert=office)
    check_order(ev, items)
    assert all(outcome(ev, it)[0] == "done" for it in items)
    assert len(FakeSession.made) == 1 and FakeSession.made[0].closed, "jedna sesija za celu seriju"
    assert office.max_active == 1, "Office konverzije moraju ići redom"
    assert len({c[1] for c in office.calls}) == 1, "sve Office konverzije u istom thread-u"
    # bez Office stavki se sesija i ne pravi
    FakeSession.made.clear()
    collect([], {}, session_factory=FakeSession, office_convert=office)
    assert not FakeSession.made
    print("  Office redom kroz jednu sesiju OK")


def test_session_restart_and_watchdog():
    FakeSession.made.clear()
    br.DIALOG_CHECK_AFTER = 0.3
    office = FakeOffice(delay=0.05, behave={"b.docx": "kill", "d.docx": "dialog"})
    items = [Item(office_file(n), cv.PDF) for n in ("a.docx", "b.docx", "c.docx", "d.docx", "e.docx")]
    t0 = time.monotonic()
    ev = collect(items, {}, session_factory=FakeSession, office_convert=office)
    check_order(ev, items)
    res = {it.path.name: outcome(ev, it) for it in items}
    assert res["a.docx"][0] == "done" and res["c.docx"][0] == "done" and res["e.docx"][0] == "done"
    assert res["b.docx"][:3] == ("error", items[1], "Office je pao")   # 4. element: traceback (#19)
    assert res["d.docx"][0] == "error" and "licencni ugovor" in res["d.docx"][2], res["d.docx"]
    assert len(FakeSession.made) == 3, "posle prekida ide nova sesija"
    assert all(s.closed for s in FakeSession.made)
    assert time.monotonic() - t0 < 8, "watchdog nije prekinuo Office"
    br.DIALOG_CHECK_AFTER = 8
    print("  nova sesija posle prekida + watchdog dijaloga OK")


def test_parallel_python(pdfs):
    """Pravi PDF → Excel / PowerPoint (slike) u procesima, uz lažni Office paralelno."""
    FakeSession.made.clear()
    office = FakeOffice(delay=0.5)
    items = [Item(p, cv.EXCEL) for p in pdfs[:3]] + [Item(pdfs[3], cv.PPT)] + \
            [Item(office_file(f"p{i}.pptx"), cv.PDF) for i in range(2)]
    t0 = time.monotonic()
    ev = collect(items, {"out_dir": ROOT / "out", "ppt_mode": cv.PPT_IMAGES},
                 session_factory=FakeSession, office_convert=office)
    took = time.monotonic() - t0
    check_order(ev, items)
    for it in items:
        end = outcome(ev, it)
        assert end[0] == "done", end
        assert end[2].exists() and end[2].parent.resolve() == (ROOT / "out").resolve(), end
    from openpyxl import load_workbook

    wb = load_workbook(outcome(ev, items[0])[2])
    assert any(c.value == "Kol 1" for ws in wb.worksheets for row in ws.iter_rows() for c in row)
    from pptx import Presentation

    assert len(Presentation(str(outcome(ev, items[3])[2])).slides) == 4
    pages = [e for e in ev if e[0] == "page" and e[1] is items[0]]
    assert pages and pages[-1][2:] == (4, 4), pages
    assert all(w.is_alive() for w in multiprocessing.active_children()), "procesi ostaju za sledeću seriju"
    print(f"  paralelno Python + Office OK ({took:.1f} s)")


def test_thread_mode_and_errors(pdfs):
    bad = ROOT / "in" / "pokvaren.pdf"
    bad.write_bytes(b"%PDF-1.4 ovo nije pdf")
    # jedan Python fajl bez Office-a: radi u ovom procesu
    ev = collect([Item(pdfs[0], cv.EXCEL)], {"out_dir": ROOT / "out"})
    assert outcome(ev, ev[0][1])[0] == "done"
    for mode in (br.THREAD, br.PROCESS):
        items = [Item(bad, cv.EXCEL), Item(pdfs[1], cv.EXCEL)]
        ev = collect(items, {"out_dir": ROOT / "out", "mode": mode})
        check_order(ev, items)
        err = outcome(ev, items[0])
        assert err[0] == "error" and err[2], err
        assert outcome(ev, items[1])[0] == "done"
    # item_kwargs i convert_kwargs stižu do convert() (i u procesu): nepoznat argument = greška te stavke
    items = [Item(pdfs[0], cv.EXCEL), Item(pdfs[1], cv.EXCEL)]
    ev = collect(items, {"out_dir": ROOT / "out", "mode": br.PROCESS,
                         "item_kwargs": lambda it: {"nepostojeci": 1} if it is items[0] else {}})
    assert outcome(ev, items[0])[0] == "error" and "nepostojeci" in outcome(ev, items[0])[2]
    assert outcome(ev, items[1])[0] == "done"
    print("  thread režim, greške i dodatni argumenti OK")


def test_cancel(big):
    FakeSession.made.clear()
    office = FakeOffice(behave={"spor.docx": "slow"})
    items = [Item(p, cv.PPT) for p in big] + [Item(office_file("spor.docx"), cv.PDF),
                                              Item(office_file("posle.docx"), cv.PDF)]
    cancel = threading.Event()
    t_cancel = []

    def on_event(ev):
        if ev[0] == "page" and not cancel.is_set():
            cancel.set()
            t_cancel.append(time.monotonic())

    ev = collect(items, {"out_dir": ROOT / "out", "ppt_mode": cv.PPT_IMAGES, "workers": 2},
                 cancel=cancel, on_event=on_event, session_factory=FakeSession, office_convert=office)
    took = time.monotonic() - t_cancel[0]
    check_order(ev, items)
    res = [outcome(ev, it)[0] for it in items]
    assert res.count("cancelled") >= len(items) - 1, res
    assert res[-1] == "cancelled" and res[-2] == "cancelled", res
    assert FakeSession.made[0].killed, "otkazivanje gasi Office sesiju"
    assert took < 6, f"otkazivanje traje {took:.1f} s"
    br.shutdown()
    time.sleep(0.5)
    assert not multiprocessing.active_children(), "ostali su pomoćni procesi"
    print(f"  otkazivanje OK ({took:.1f} s)")


def test_abort_all(big):
    items = [Item(p, cv.PPT) for p in big]
    q: queue.Queue = queue.Queue()
    th = threading.Thread(target=br.run, args=(items, {"out_dir": ROOT / "out", "ppt_mode": cv.PPT_IMAGES},
                                               q.put, threading.Event()), daemon=True)
    th.start()
    while q.get(timeout=60)[0] != "page":
        pass
    t0 = time.monotonic()
    br.abort_all()
    th.join(15)
    assert not th.is_alive() and time.monotonic() - t0 < 5
    evs = []
    while not q.empty():
        evs.append(q.get())
    assert evs[-1] == ("finished",)
    assert all(e[0] == "cancelled" for e in evs if len(e) > 1 and e[0] in ("done", "error", "cancelled"))
    time.sleep(0.5)
    assert not multiprocessing.active_children(), "abort_all mora da ugasi pomoćne procese"
    print("  abort_all OK")


def test_lanes_and_hooks(pdfs):
    """post u procesu / u glavnoj traci, isto izlazno ime, prepare (pitanje korisniku), event_kwargs."""
    out = ROOT / "out_h"
    out.mkdir()
    # isto ime iz dve fascikle → isti izlaz: ne smeju istovremeno (inače bi oba dobila x.xlsx)
    twins = [ROOT / "in" / "a" / "x.pdf", ROOT / "in" / "b" / "x.pdf"]
    for p in twins:
        p.parent.mkdir()
        shutil.copy(pdfs[0], p)
    items = [Item(p, cv.EXCEL) for p in twins] + [Item(pdfs[1], cv.PPT)]
    ev = collect(items, {"out_dir": out, "ppt_mode": cv.PPT_IMAGES, "post": post_pid, "mode": br.PROCESS})
    check_order(ev, items)
    dsts = [outcome(ev, it)[2] for it in items]
    assert sorted(d.name for d in dsts[:2]) == ["x (1).xlsx", "x.xlsx"], dsts
    assert all(pid_of(d) != os.getpid() for d in dsts), "post mora da radi u pomoćnom procesu"
    assert any(e[0] == "page" and e[2:] == (99, 99) for e in ev), "progress iz post-a"
    # "out_dir" iz item_kwargs menja fasciklu te stavke; None = opšta fascikla
    other = ROOT / "out_x"
    items = [Item(pdfs[2], cv.EXCEL), Item(pdfs[3], cv.EXCEL)]
    ev = collect(items, {"out_dir": out, "item_kwargs": lambda it: {"out_dir": other if it is items[0] else None}})
    assert outcome(ev, items[0])[2].parent == other.resolve() and outcome(ev, items[1])[2].parent == out.resolve()
    # post koji ne može u drugi proces (lambda) → sve ide u glavnu traku, ovaj proces
    seen = []
    items = [Item(pdfs[2], cv.EXCEL), Item(pdfs[3], cv.EXCEL)]
    ev = collect(items, {"out_dir": out, "post": lambda dst, progress=None: seen.append(threading.get_ident())})
    assert all(outcome(ev, it)[0] == "done" for it in items) and len(seen) == 2
    # zagrejan skup: i jedan fajl ide u proces, bez čekanja na pokretanje
    br.warm_up()
    time.sleep(3)
    t0 = time.monotonic()
    ev = collect([Item(pdfs[0], cv.EXCEL)], {"out_dir": out, "post": post_pid})
    d = outcome(ev, ev[0][1])[2]
    assert pid_of(d) != os.getpid(), "posle warm_up jedan fajl ide u topli proces"
    print(f"    jedan PDF → Excel u toplom procesu: {time.monotonic() - t0:.2f} s")
    # prepare: glavna traka pita (kao izbor tabela), None = korisnik je odustao od tog fajla
    FakeSession.made.clear()
    office = FakeOffice(delay=0.05)
    asked = []

    def prepare(it, emit):
        answer, ready = {}, threading.Event()
        emit(("pick", it, answer, ready))
        ready.wait(10)
        asked.append(it.path.name)
        return answer.get("kw")

    def on_event(e):
        if e[0] == "pick":
            e[2]["kw"] = None if e[1].path.name == pdfs[1].name else {}
            e[3].set()

    items = [Item(pdfs[0], cv.EXCEL), Item(pdfs[1], cv.EXCEL), Item(office_file("w.docx"), cv.PDF)]
    ev = collect(items, {"out_dir": out, "prepare": prepare}, on_event=on_event,
                 session_factory=FakeSession, office_convert=office)
    check_order(ev, items)
    assert len(asked) == 3
    assert [outcome(ev, it)[0] for it in items] == ["done", "cancelled", "done"], [outcome(ev, it) for it in items]
    # event_kwargs u glavnoj traci (lažni Office poziva ocr_progress(1, 2))
    items = [Item(office_file("v.docx"), cv.PDF)]
    ev = collect(items, {"out_dir": out, "event_kwargs": {"ocr_progress": "ocr"}},
                 session_factory=FakeSession, office_convert=office)
    assert ("ocr", items[0], 1, 2) in ev, "povratni poziv iz event_kwargs postaje događaj"
    # event_kwargs u pomoćnom procesu (bez Office-a: convert zamenjen u ovom procesu)
    q: queue.Queue = queue.Queue()
    br._q, br._cancel = q, threading.Event()
    real = cv.convert
    cv.convert = lambda s, src, tgt, od, progress=None, **kw: (kw["ocr_progress"](3, 4), Path(src))[1]
    try:
        assert br._child_convert("r", 7, str(pdfs[0]), cv.EXCEL, None, {}, None, {"ocr_progress": "ocr"})
    finally:
        cv.convert = real
    msgs = [q.get_nowait() for _ in range(q.qsize())]
    assert ("r", 7, "event", "ocr", (3, 4)) in msgs, msgs
    print("  trake, post, isto ime, prepare, event_kwargs, warm_up OK")


def test_crash(pdfs):
    crash = ROOT / "in" / "pad.pdf"
    shutil.copy(pdfs[0], crash)
    items = [Item(crash, cv.EXCEL), Item(pdfs[1], cv.EXCEL), Item(pdfs[2], cv.EXCEL)]
    ev = collect(items, {"out_dir": ROOT / "out_c", "post": post_crash, "workers": 1, "mode": br.PROCESS})
    check_order(ev, items)
    res = [outcome(ev, it) for it in items]
    assert res[0][0] == "error" and "srušila" in res[0][2], res[0]
    assert res[1][0] == "done" and res[2][0] == "done", res
    # posle pada sledeća serija dobija nov, ispravan skup procesa
    ev = collect([Item(pdfs[3], cv.EXCEL), Item(pdfs[0], cv.EXCEL)], {"out_dir": ROOT / "out_c", "mode": br.PROCESS})
    assert all(e[0] != "error" for e in ev)
    print("  pad pomoćnog procesa OK")


def test_real_office(pdfs):
    """Pravi Word: RTF → PDF i PDF → Word redom, a PDF → Excel paralelno u procesu."""
    rtf = ROOT / "in" / "pismo.rtf"
    rtf.write_text(r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\f0\fs24 Pozdrav iz testa brzine.\par Drugi red.\par}",
                   encoding="ascii")
    import win32print

    printer = win32print.GetDefaultPrinter()
    assert br.pdf_printer(), "nema štampača „Microsoft Print to PDF“"
    items = [Item(rtf, cv.PDF), Item(pdfs[0], cv.WORD), Item(pdfs[1], cv.EXCEL), Item(pdfs[2], cv.EXCEL)]
    t0 = time.monotonic()
    ev = collect(items, {"out_dir": ROOT / "out"}, timeout=600)
    assert win32print.GetDefaultPrinter() == printer, "podrazumevani štampač je promenjen"
    check_order(ev, items)
    for it in items:
        end = outcome(ev, it)
        assert end[0] == "done", end
        assert end[2].stat().st_size > 0
    print(f"  pravi Office (Word) + Python paralelno OK ({time.monotonic() - t0:.1f} s)")


def main():
    shutil.rmtree(ROOT, ignore_errors=True)
    (ROOT / "in").mkdir(parents=True)
    (ROOT / "out").mkdir()
    try:
        pdfs = []
        for i in range(4):
            pdfs.append(ROOT / "in" / f"t{i}.pdf")
            make_pdf(pdfs[-1], 4)
        big = []
        for i in range(3):
            big.append(ROOT / "in" / f"veliki{i}.pdf")
            make_pdf(big[-1], 40)
        test_basics()
        test_office_sequential_one_session(pdfs)
        test_session_restart_and_watchdog()
        test_parallel_python(pdfs)
        test_thread_mode_and_errors(pdfs)
        test_lanes_and_hooks(pdfs)
        test_crash(pdfs)
        test_cancel(big)
        test_abort_all(big)
        if "--office" in sys.argv:
            test_real_office(pdfs)
    finally:
        br.shutdown()
        time.sleep(0.5)
        shutil.rmtree(ROOT, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
