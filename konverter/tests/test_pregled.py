"""Test prozora „Pregled“ (preview.py).

    py -I -X utf8 konverter\\tests\\test_pregled.py [--slike <fascikla>]

Pravi probne fajlove u %TEMP%\\kf_pregled, otvara pregled u skrivenom Tk root-u i
proverava učitavanje, listanje, zum, sličice i pripremu Office fajlova (Word,
PowerPoint). Sa --slike čuva snimke samo prozora pregleda.
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes
import os
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

ctypes.windll.shcore.SetProcessDpiAwareness(1)

import tkinter as tk  # noqa: E402
from tkinter import ttk  # noqa: E402

import converter as cv  # noqa: E402
import ui_common as ui  # noqa: E402
from i18n import t  # noqa: E402

WORK = Path(os.environ.get("TEMP", ".")) / "kf_pregled"
SHOTS = Path(sys.argv[sys.argv.index("--slike") + 1]) if "--slike" in sys.argv else None


def make_pdf(path: Path, pages: int, size=(595, 842), title="Original"):
    import pymupdf

    doc = pymupdf.open()
    for k in range(pages):
        page = doc.new_page(width=size[0], height=size[1])
        page.draw_rect(pymupdf.Rect(40, 40, size[0] - 40, 130), color=(0.19, 0.34, 0.84), fill=(0.92, 0.94, 1))
        page.insert_text((60, 95), f"{title} - strana {k + 1}", fontsize=26)
        for line in range(12):
            page.insert_text((60, 180 + line * 22), f"Red {line + 1}: probni tekst za pregled pre i posle.",
                             fontsize=12)
        page.draw_circle((size[0] - 120, size[1] - 120), 50, color=(0.8, 0.2, 0.2), fill=(1, 0.85, 0.85))
    doc.save(str(path))
    doc.close()


def make_pptx(path: Path, slides: int):
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for k in range(slides):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        box = s.shapes.add_textbox(Inches(1), Inches(1), Inches(10), Inches(1.5))
        box.text_frame.text = f"Slajd {k + 1}"
        box.text_frame.paragraphs[0].runs[0].font.size = Pt(48)
    prs.save(str(path))


def debug(msg):
    if os.environ.get("KF_DEBUG"):
        print("  " + msg)


class Pump:
    """Vrti Tk petlju i meri najduži pojedinačni update() — tako se vidi da li se UI zamrzao."""

    def __init__(self, root):
        self.root = root
        self.max_gap = 0.0

    def until(self, cond, timeout=60.0, what=""):
        end = time.time() + timeout
        while time.time() < end:
            t0 = time.perf_counter()
            self.root.update()
            gap = time.perf_counter() - t0
            if gap > 0.2:
                debug(f"dug update {gap:.2f} s ({what})")
            self.max_gap = max(self.max_gap, gap)
            if cond():
                return
            time.sleep(0.01)
        raise AssertionError(f"Isteklo vreme: {what}")

    def settle(self, seconds=0.3):
        end = time.time() + seconds
        while time.time() < end:
            self.root.update()
            time.sleep(0.01)


def shown(w, idx, page):
    s = w.sides[idx]
    return s.shown is not None and s.shown[0] == page and s.photo is not None


def snapshot(w, name):
    if SHOTS is None:
        return
    import win32gui
    from PIL import ImageGrab

    SHOTS.mkdir(parents=True, exist_ok=True)
    w.win.attributes("-topmost", True)
    w.win.update()
    time.sleep(0.4)
    w.win.update()
    hwnd = int(w.win.wm_frame(), 16)
    rect = ctypes.wintypes.RECT()  # bez nevidljive DWM senke oko prozora
    if ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(rect), ctypes.sizeof(rect)) == 0:
        bbox = (rect.left, rect.top, rect.right, rect.bottom)
    else:
        bbox = win32gui.GetWindowRect(hwnd)
    ImageGrab.grab(bbox=bbox, all_screens=True).save(SHOTS / f"{name}.png")
    w.win.attributes("-topmost", False)


def test_helpers(preview):
    ui.S = 1.5
    assert abs(preview.base_scale() - 2.0) < 1e-9
    assert preview.fit_scale(preview.ZOOM_WIDTH, (600, 800), (1200, 400)) == 2.0
    assert preview.fit_scale(preview.ZOOM_PAGE, (600, 800), (1200, 400)) == 0.5
    assert preview.fit_scale(preview.ZOOM_CUSTOM, (600, 800), (10, 10), zoom=1.5) == 3.0
    huge = preview.fit_scale(preview.ZOOM_CUSTOM, (5000, 5000), (10, 10), zoom=4)
    assert 5000 * 5000 * huge * huge <= preview.MAX_PIXELS * 1.01
    rows = preview.thumb_layout([(600, 800), (800, 600)], 100, 10, 5)
    assert rows == [(5, 133), (148, 75)], rows

    # Tuđi (već pokrenut) PowerPoint se ne gasi, a naš Word se gasi
    class FakeApp:
        closed = False

        def Quit(self):
            self.closed = True

    s = cv.OfficeSession()
    ppt, word = FakeApp(), FakeApp()
    s._apps, s._pids = {"PowerPoint": ppt, "Word": word}, {"Word": {1}}
    preview._end_session(s)
    assert not ppt.closed and word.closed


def test_pdf_pdf(root, pump, preview):
    a, b = WORK / "Izveštaj č.pdf", WORK / "rezultat.pdf"
    make_pdf(a, 3)
    make_pdf(b, 4, size=(842, 595), title="Rezultat")
    w = preview.open_preview(root, a, b)
    assert len(w.sides) == 2 and w.sides[1].role == "result"
    pump.until(lambda: shown(w, 0, 0) and shown(w, 1, 0), 20, "prva strana PDF→PDF")
    assert w.page_count() == 4 and len(w.sides[0].sizes) == 3
    assert w.sides[0].info.cget("text") == "PDF  ·  " + t("{n} str.", n=3)
    assert w.total_label.cget("text") == "/ 4" and w.page_var.get() == "1"
    assert not w.btn_prev.enabled and w.btn_next.enabled

    # Celu stranu: slika staje u platno
    s0 = w.sides[0]
    assert s0.photo.width() <= s0.canvas.winfo_width() and s0.photo.height() <= s0.canvas.winfo_height()

    # Sinhronizovano listanje: dugme, PgDn, polje za broj strane
    w.go(1)
    pump.until(lambda: shown(w, 0, 1) and shown(w, 1, 1), 10, "strana 2")
    w.win.focus_force()
    pump.settle(0.2)
    w.win.event_generate("<Next>")
    pump.until(lambda: w.page == 2 and shown(w, 0, 2) and shown(w, 1, 2), 10, "PgDn")
    w.win.event_generate("<Right>")
    pump.until(lambda: w.page == 3 and shown(w, 1, 3), 10, "strelica desno")
    assert w.sides[0].photo is None  # original nema 4. stranu
    msg, _ = w._side_message(w.sides[0])
    assert "4" in msg and "3" in msg, msg
    assert not w.btn_next.enabled
    w.win.event_generate("<Right>")  # posle poslednje se ne ide dalje
    pump.settle(0.1)
    assert w.page == 3
    w.page_var.set("2")
    w._on_page_entry()
    assert w.page == 1 and w.page_var.get() == "2"
    w.win.event_generate("<Home>")
    pump.settle(0.1)
    assert w.page == 0

    # Sličice: vidljive se iscrtaju, klik vodi na stranu
    pump.until(lambda: len(w._thumb_photos) == 4, 10, "sličice")
    y, th = w._thumb_rows[2]
    w._on_thumb_click(type("E", (), {"y": y + th // 2 - int(w.thumbs.canvasy(0))})())
    assert w.page == 2
    pump.until(lambda: shown(w, 0, 2), 10, "klik na sličicu")
    snapshot(w, "1_pdf_pdf_cela_strana")

    # Zum: 100%, Ctrl+točkić, prilagodi širini
    w.set_zoom_mode(preview.ZOOM_100)
    want = round(preview.base_scale(), 3)
    pump.until(lambda: w.sides[0].shown == (2, want), 10, "zum 100%")
    assert w.zoom_label.cget("text") == "100%" and w.zoom_seg.value == preview.ZOOM_100
    assert w.sides[0].vsb.winfo_ismapped()  # A4 na 100% je viša od platna
    w._on_wheel(type("E", (), {"delta": 120, "state": 0x4})(), w.sides[0])
    pump.until(lambda: w.sides[0].shown and w.sides[0].shown[1] > want, 10, "Ctrl+točkić")
    assert w.zoom_mode == preview.ZOOM_CUSTOM and w.zoom_label.cget("text") == f"{round(preview.ZOOM_STEP * 100)}%"
    w.set_zoom_mode(preview.ZOOM_WIDTH)
    fill_width = lambda s: s.photo is not None and abs(  # noqa: E731
        s.photo.width() - (s.canvas.winfo_width() - 2 * ui.px(preview.MARGIN))) <= 2
    pump.until(lambda: fill_width(w.sides[0]) and fill_width(w.sides[1]), 10, "prilagodi širini")
    pump.settle(0.3)
    assert w.sides[0].vsb.winfo_ismapped() and not w.sides[0].hsb.winfo_ismapped()  # bez vodoravne trake
    assert fill_width(w.sides[0])
    # Točkić na vrhu strane vraća na prethodnu, a na kraju strane (posle jednog dodatnog zareza) ide dalje
    s0.canvas.yview_moveto(1.0)
    for _ in range(2):
        w._on_wheel(type("E", (), {"delta": -120, "state": 0})(), s0)
        time.sleep(0.3)
    assert w.page == 3, w.page
    pump.until(lambda: shown(w, 1, 3), 10, "točkić na sledeću")
    snapshot(w, "2_pdf_pdf_sirina_str4")
    time.sleep(0.3)
    w._on_wheel(type("E", (), {"delta": 120, "state": 0})(), s0)  # nazad: prethodna strana, od dna
    pump.until(lambda: w.page == 2 and shown(w, 0, 2), 10, "točkić nazad")
    pump.settle(0.1)
    assert s0.canvas.yview()[1] >= 0.999, s0.canvas.yview()
    assert ui.load_settings().get("pregled_zoom") == preview.ZOOM_WIDTH

    # Isti par ponovo: isti prozor
    assert preview.open_preview(root, a, b) is w
    w.close()
    assert w.closed and w not in preview._windows
    w.renderer.join(5)
    assert not w.renderer._thread.is_alive()


def test_pdf_docx(root, pump, preview):
    src = WORK / "ugovor.pdf"
    make_pdf(src, 2, title="Ugovor")
    t0 = time.time()
    with cv.OfficeSession() as session:
        docx = cv.convert(session, src, cv.WORD)
    assert docx.suffix == ".docx" and docx.exists()
    debug(f"PDF → DOCX za test: {time.time() - t0:.1f} s")

    pump.max_gap = 0.0
    w = preview.open_preview(root, src, docx)
    r = w.sides[1]
    assert r.state == "prep", r.state
    canvas_text = lambda: " ".join(r.canvas.itemcget(i, "text") for i in r.canvas.find_all()  # noqa: E731
                                   if r.canvas.type(i) == "text")
    pump.until(lambda: t("Pripremam pregled…") in canvas_text(), 5, "poruka „Pripremam pregled…“")
    assert "Word" in canvas_text(), canvas_text()
    pump.max_gap = 0.0  # od sad meri: prozor je prikazan, Word radi u pozadini
    assert r.spinner.winfo_ismapped()
    pump.until(lambda: shown(w, 0, 0), 20, "original PDF dok Word radi")
    pump.until(lambda: r.state != "prep" or " s)" in canvas_text(), 10, "brojač sekundi")
    if r.state == "prep":
        snapshot(w, "3a_docx_priprema")
    t0 = time.time()
    pump.until(lambda: r.state != "prep", 180, "Word pravi PDF za pregled")
    debug(f"priprema DOCX pregleda: {time.time() - t0:.1f} s")
    assert r.state in ("loading", "ready"), (r.state, r.message)
    pump.until(lambda: shown(w, 1, 0), 20, "prva strana DOCX rezultata")
    pump.until(lambda: w._session is None, 60, "Word se zatvara")
    assert pump.max_gap < 0.5, f"UI je bio zamrznut {pump.max_gap:.2f} s"
    assert r.info.cget("text").startswith("Word")
    assert w.page_count() >= 2
    snapshot(w, "3_pdf_docx")
    w.close()


def test_pptx(root, pump, preview):
    src = WORK / "prezentacija.pptx"
    make_pptx(src, 3)
    w = preview.open_preview(root, src)
    assert len(w.sides) == 1 and not hasattr(w, "btn_open_result")
    assert w.sides[0].state == "prep"
    pump.until(lambda: shown(w, 0, 0), 180, "PowerPoint pravi PDF za pregled")
    s = w.sides[0]
    assert len(s.sizes) == 3 and s.sizes[0][0] > s.sizes[0][1]  # 16:9, položeno
    assert preview.cached_office_pdf(src) is not None
    pump.until(lambda: len(w._thumb_photos) == 3, 10, "sličice slajdova")
    w.go(2)
    pump.until(lambda: shown(w, 0, 2), 10, "treći slajd")
    snapshot(w, "4_pptx")
    w.win.event_generate("<space>")  # razmak zatvara pregled (kao Quick Look)
    pump.settle(0.1)
    assert w.closed

    # Drugi put: PDF je u kešu, nema ponovnog pokretanja PowerPoint-a
    w2 = preview.open_preview(root, src)
    assert w2.sides[0].state == "loading"
    pump.until(lambda: shown(w2, 0, 0), 10, "pptx iz keša")
    w2.close()


def test_dark(root, pump, preview):
    """Tamni režim (#13): pregled prati promenu teme. Preskače se ako theme.py ne postoji."""
    try:
        import theme
    except ImportError:
        print("Tamni režim: preskočeno (nema theme.py)")
        return False
    src = WORK / "tamno.pdf"
    make_pdf(src, 2, title="Tamno")
    try:
        theme.apply_theme(root, "tamna")
        w = preview.open_preview(root, src)
        pump.until(lambda: shown(w, 0, 0), 20, "pregled u tamnoj temi")
        pump.settle(0.3)
        cnv = w.sides[0].canvas
        assert cnv.cget("bg").lower() == ui.C["canvas"].lower() != "#e8ebf1", cnv.cget("bg")
        snapshot(w, "5_tamna_tema")
        theme.apply_theme(root, "svetla")
        pump.settle(0.3)
        assert cnv.cget("bg").lower() == "#e8ebf1", cnv.cget("bg")
        assert shown(w, 0, 0)
        w.close()
        assert w._on_theme_change not in getattr(theme, "_state", {}).get("listeners", [])
    finally:
        theme.apply_theme(root, "svetla")
    return True


def test_missing(root, pump, preview):
    w = preview.open_preview(root, WORK / "nema.pdf", WORK / "nema.docx")
    assert len(w.sides) == 1  # rezultat ne postoji: samo jedna strana
    assert w.sides[0].state == "error" and w.sides[0].message == t("Fajl više ne postoji.")
    pump.settle(0.2)
    assert w.page_count() == 0 and w.total_label.cget("text") == "/ –"
    w.go(3)
    bad = WORK / "pokvaren.pdf"
    bad.write_bytes(b"nije pdf")
    w2 = preview.open_preview(root, bad)
    pump.until(lambda: w2.sides[0].state == "error", 10, "pokvaren PDF")
    preview.close_all()
    assert not preview._windows and w.closed and w2.closed


def main():
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True)
    ui.SETTINGS_FILE = WORK / "podesavanja.json"  # ne diraj prava podešavanja
    root = tk.Tk()
    root.withdraw()
    ui.setup_display(root)
    ttk.Style(root).theme_use("clam")
    import preview

    try:
        s = ui.S
        test_helpers(preview)
        ui.S = s
        pump = Pump(root)
        test_pdf_pdf(root, pump, preview)
        print("PDF → PDF: OK")
        test_pdf_docx(root, pump, preview)
        print("PDF → DOCX: OK")
        test_pptx(root, pump, preview)
        print("PPTX izvor: OK")
        if test_dark(root, pump, preview):
            print("Tamni režim: OK")
        test_missing(root, pump, preview)
        tmp = preview._tmp_root
        assert tmp is None or not tmp.exists()
    finally:
        preview.close_all()
        root.destroy()
        shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
