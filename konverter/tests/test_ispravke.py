"""Ispravke posle provere: po jedan test za svaku ispravljenu grešku koja ne traži Office.

Pokretanje: py -I -X utf8 konverter\\tests\\test_ispravke.py   → na kraju „OK“.
Sa KF_OFFICE=1 proverava i CSV kroz Excel i PDF/A kroz Word (pokreće skriveni Office).
Probni fajlovi su u %TEMP%\\kf_isp i brišu se; upisi u registar samo pod
HKCU\\Software\\KonverterFajlovaTest (brišu se).
"""

from __future__ import annotations

import importlib.machinery
import importlib.util
import json
import os
import shutil
import sys
import threading
import time
import winreg
import zipfile
from pathlib import Path

TMP = Path(os.environ.get("TEMP", ".")) / "kf_isp"
os.environ["KONVERTER_ISTORIJA"] = str(TMP / "istorija.jsonl")
os.environ["KONVERTER_JEZIK"] = "sr"
SRC = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SRC))
sys.path.insert(0, str(SRC.parent / "installer"))

import ui_common  # noqa: E402

ui_common.SETTINGS_FILE = TMP / "podesavanja.json"

import pymupdf  # noqa: E402

import converter as cv  # noqa: E402
import i18n  # noqa: E402
import output_options as oo  # noqa: E402

TEST_KEY = r"Software\KonverterFajlovaTest"
FONT = r"C:\Windows\Fonts\arial.ttf"


def put(page, x, y, text, size=10):
    page.insert_text((x, y), text, fontsize=size, fontname="F0", fontfile=FONT)


def text_pdf(path: Path, lines=("Prvi red teksta", "Drugi red teksta"), pages=1):
    doc = pymupdf.open()
    for p in range(pages):
        pg = doc.new_page()
        for i, ln in enumerate(lines):
            put(pg, 72, 80 + 16 * i, f"{ln} {p + 1}")
    doc.save(str(path))
    doc.close()
    return path


def lock(path: Path):
    """Drži fajl otvoren bez deljenja (kao Excel ili čitač PDF-a)."""
    import win32file

    return win32file.CreateFile(str(path), 0x80000000, 0, None, 3, 0, None)


# ---------------------------------------------------------------- #1, #27 šablon {vreme} u procesima

def test_vreme_parallel():
    import batch_runner as br

    d = TMP / "vreme"
    d.mkdir()
    items = []

    class It:
        def __init__(self, p):
            self.path, self.target = p, cv.EXCEL

    for k in range(6):
        items.append(It(text_pdf(d / f"dok{k}.pdf", (f"Dokument {k}", "Kolona A    Kolona B"))))
    for conflict in ("broj", "prepisi"):
        out = d / conflict
        out.mkdir()
        opts = oo.OutputOptions(name_template="{datum}_{vreme}", conflict=conflict)
        events = []
        br.run(items, br.Options(out_dir=out, convert_kwargs={"opts": opts, "reserved": set()}, mode=br.PROCESS,
                                 workers=3), events.append, threading.Event())
        done = [e[2] for e in events if e[0] == "done"]
        assert len(done) == 6, events
        assert len({str(p).lower() for p in done}) == 6, done          # svaka stavka ima svoj fajl
        assert len(list(out.glob("*.xlsx"))) == 6, list(out.iterdir())
    br.shutdown()
    print("  šablon {vreme} u paralelnim procesima: OK")


# ---------------------------------------------------------------- #2, #10, #33, #32/#37 PDF -> Excel

def _table_pdf(path, n1, n2, lines=False):
    doc = pymupdf.open()
    p = doc.new_page()
    y = 842 - 72 - 14 * n1
    xs = [72, 250, 400]

    def row(pg, yy, vals):
        for x, v in zip(xs, vals):
            put(pg, x, yy, v)
        if lines:
            pg.draw_rect(pymupdf.Rect(68, yy - 11, 500, yy + 3), color=(0, 0, 0), width=0.5)
            for x in (245, 395):
                pg.draw_line((x, yy - 11), (x, yy + 3), color=(0, 0, 0), width=0.5)

    row(p, y, ["Proizvod", "Kolicina", "Cena"])
    k = 1
    for i in range(n1 - 1):
        row(p, y + 14 * (i + 1), [f"Proizvod {k}", str(k * 3), f"{k * 10},50"])
        k += 1
    p2 = doc.new_page()
    for i in range(n2):
        row(p2, 90 + 14 * i, [f"Proizvod {k}", str(k * 3), f"{k * 10},50"])
        k += 1
    put(p2, 72, 90 + 14 * n2 + 40, "Ovo je običan pasus teksta posle tabele koji je dovoljno dug da bude pasus.")
    doc.save(str(path))
    return k - 1


def test_excel():
    from openpyxl import load_workbook

    import pdf_excel

    d = TMP / "excel"
    d.mkdir()
    for lines, n2 in ((False, 2), (False, 1), (True, 1)):
        pdf = d / f"t{int(lines)}{n2}.pdf"
        total = _table_pdf(pdf, 20, n2, lines)
        out = pdf.with_suffix(".xlsx")
        pdf_excel.export(pdf, out)
        rows = list(load_workbook(out).worksheets[0].iter_rows(values_only=True))
        assert len(rows) == total + 1 and rows[-1][0] == f"Proizvod {total}", (lines, n2, rows[-3:])

    # Pismo: zaglavlje u dve kolone nije tabela, pasusi ostaju
    doc = pymupdf.open()
    p = doc.new_page()
    for i, (a, b) in enumerate([("Preduzeće d.o.o.", "Datum: 12.03.2024."), ("Bulevar oslobođenja 12", "Broj: 45/2024"),
                                ("21000 Novi Sad", "Mesto: Novi Sad"), ("PIB 101234567", "Strana: 1")]):
        put(p, 72, 80 + 14 * i, a)
        put(p, 380, 80 + 14 * i, b)
    for k in range(6):
        put(p, 72, 200 + 14 * k, "Poštovani, ovim putem vas obaveštavamo o izmenama ugovora i rokovima isporuke.")
    doc.save(str(d / "pismo.pdf"))
    pdf_excel.export(d / "pismo.pdf", d / "pismo.xlsx")
    wb = load_workbook(d / "pismo.xlsx")
    text = " ".join(str(v) for ws in wb for r in ws.iter_rows(values_only=True) for v in r if v)
    assert "Poštovani" in text and wb.sheetnames == ["Strana 1"], wb.sheetnames

    # Zaglavlje tabele na dnu strane, podaci na sledećoj
    doc = pymupdf.open()
    p = doc.new_page()
    for k in range(45):
        put(p, 72, 80 + 14 * k, "Tekst pasusa koji popunjava stranu do samog dna pre nego što počne tabela.")
    xs = [72, 150, 300, 420]
    for x, v in zip(xs, ["Šifra", "Naziv", "Količina", "Iznos"]):
        put(p, x, 80 + 14 * 45 + 6, v)
    p2 = doc.new_page()
    for i in range(5):
        for x, v in zip(xs, [f"00{i + 2}", f"Proizvod {i}", str(6 + i), f"{2 + i}.469,00"]):
            put(p2, x, 80 + 14 * i, v)
    doc.save(str(d / "zaglavlje.pdf"))
    pdf_excel.export(d / "zaglavlje.pdf", d / "zaglavlje.xlsx")
    ws = load_workbook(d / "zaglavlje.xlsx").worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    assert rows[0] == ("Šifra", "Naziv", "Količina", "Iznos") and rows[1][2] == 6 and rows[1][3] == 2469, rows[:2]

    # Izabrane strane: list nosi broj strane originala
    pdf = d / "tri.pdf"
    doc = pymupdf.open()
    for n in range(3):
        pg = doc.new_page()
        for r in range(4):
            for c, v in enumerate((f"Red {r}", str(r * 7 + n), f"{r},5")):
                put(pg, 72 + 150 * c, 100 + 14 * r, v)
    doc.save(str(pdf))
    res = cv.convert(None, pdf, cv.EXCEL, d, pages="2", ocr_enabled=False)
    assert load_workbook(res).sheetnames == ["Strana 2 - T1"], load_workbook(res).sheetnames
    print("  PDF → Excel (nastavak, pismo, zaglavlje, strane): OK")


def test_numbers():
    tn = cv._to_number
    assert tn("+381 64 111", ",") is None and tn("1505985710234", ",") is None and tn("12 34 56", ",") is None
    assert tn("160000000012345678", ",") is None and tn("1 234,56", ",") == 1234.56 and tn("12345", ",") == 12345
    assert tn("-5", ".") == -5 and tn("1.234.567", ",") == 1234567.0 and tn("0381", ",") is None
    print("  dugi brojevi ostaju tekst: OK")


# ---------------------------------------------------------------- #4, #29 prepisivanje zaključanog izlaza

def test_locked_overwrite():
    d = TMP / "zakljucan"
    d.mkdir()
    pdf = text_pdf(d / "tabela.pdf")
    opts = oo.OutputOptions(conflict="prepisi")
    first = cv.convert(None, pdf, cv.EXCEL, opts=opts, ocr_enabled=False)
    h = lock(first)
    try:
        try:
            cv.convert(None, pdf, cv.EXCEL, opts=opts, ocr_enabled=False)
            raise AssertionError("prepisivanje zaključanog fajla mora da javi grešku")
        except cv.ConversionError as e:
            assert "otvoren u drugom programu" in str(e) and "WinError" not in str(e), e
    finally:
        h.Close()
    assert not list(d.glob("~kf*")), list(d.iterdir())
    print("  zaključan izlaz: jasna poruka, bez ~kf fajla: OK")


# ---------------------------------------------------------------- #5 PDF/A posle isecanja strana

def test_pdfa_trim():
    import page_range

    d = TMP / "pdfa"
    d.mkdir()
    pdf = text_pdf(d / "a.pdf", pages=3)
    assert oo.make_pdfa(pdf)
    page_range.trim_pdf(pdf, "2")
    assert pymupdf.open(str(pdf)).page_count == 1 and oo.pdfa_info(pdf) == ("2", "B"), oo.pdfa_info(pdf)
    print("  PDF/A ostaje posle izbora strana: OK")


# ---------------------------------------------------------------- #6, #7, #8, #34 PDF -> PowerPoint

def test_pptx_fonts():
    import pdf_pptx

    f = pdf_pptx._Fonts()
    if "aptosdisplay" in f.families:
        assert f.family("BCDEEE+Aptos Display", 4) == "Aptos Display"
        assert f.family("BCDEEE+AptosDisplay-Bold", 4) == "Aptos Display"
    if "aptosnarrow" in f.families:
        assert f.family("BCDEEE+Aptos Narrow", 4) == "Aptos Narrow"
    assert f.family("NimbusSans-Regular", 4) == "Arial"
    assert f.family("TimesNewRomanPS-BoldMT", 0) == "Times New Roman"
    assert f.family("XYZ+NepoznatFont", 4) in ("Calibri", "Arial", "Segoe UI")   # zastavica 4 nije „serif“
    assert pdf_pptx._pt(1.2) == 1.2 and pdf_pptx._pt(0.3) == 1.0 and pdf_pptx._pt(11.04) == 11.0

    R = pymupdf.Rect
    trace = [(R(70, 400, 500, 412), 58), (R(110, 430, 200, 442), 113)]
    assert pdf_pptx._seq_of(R(110, 430, 200, 442), trace, exact=True) == 113
    assert pdf_pptx._seq_of(R(60, 390, 510, 450), trace) == 58

    # Oblik sa tekstom preko pasusa: tekst oblika ide posle (iznad) oblika
    d = TMP / "pptx"
    d.mkdir()
    doc = pymupdf.open()
    pg = doc.new_page()
    for k in range(6):
        put(pg, 72, 400 + 14 * k, "Red teksta dokumenta koji leži ispod oblika sa tekstom u sebi i ide dalje.")
    pg.draw_rect(R(100, 400, 300, 480), color=None, fill=(0.2, 0.4, 0.8))
    put(pg, 140, 445, "Oblik: Ђурђевак", 11)
    doc.save(str(d / "oblik.pdf"))
    pdf_pptx.convert(d / "oblik.pdf", d / "oblik.pptx")
    from pptx import Presentation

    shapes = list(Presentation(str(d / "oblik.pptx")).slides[0].shapes)
    text_i = next(i for i, s in enumerate(shapes) if s.has_text_frame and "Ђурђевак" in s.text_frame.text)
    # oblik ili nosi tekst u sebi ili je ispod njega; u oba slučaja iznad pasusa koji prekriva
    rect_i = next((i for i, s in enumerate(shapes) if not (s.has_text_frame and s.text_frame.text.strip())), text_i)
    body_i = next(i for i, s in enumerate(shapes) if s.has_text_frame and "Red" in s.text_frame.text)
    assert text_i >= rect_i and text_i > body_i, (text_i, rect_i, body_i)
    print("  PowerPoint: fontovi, redosled teksta, sitna slova: OK")


# ---------------------------------------------------------------- #9 CSV

def test_csv():
    fmt = cv.csv_format("Grad,Broj\nČačak,1\nŠabac,2\nЂорђе,4\n".encode("utf-8"))
    assert fmt["origin"] == 65001 and fmt["sep"] == "," and fmt["decimal"] == "."
    fmt = cv.csv_format("Grad;Broj\nNis;1,5\nBor;2,25\n".encode("cp1250"))
    assert fmt["sep"] == ";" and fmt["decimal"] == ",", fmt
    fmt = cv.csv_format(b"\xef\xbb\xbfA\tB\n1\t2\n")
    assert fmt["origin"] == 65001 and fmt["sep"] == "\t"
    if os.environ.get("KF_OFFICE") == "1":
        d = TMP / "csv"
        d.mkdir()
        (d / "utf8.csv").write_bytes("Grad,Broj\nČačak,1\nŠabac,2\nЂорђе,4\n".encode("utf-8"))
        (d / "tackazarez.csv").write_bytes("Grad;Broj\nNis;1,5\n".encode("cp1250"))
        with cv.OfficeSession() as s:
            a = cv.convert(s, d / "utf8.csv", cv.PDF)
            b = cv.convert(s, d / "tackazarez.csv", cv.PDF)
        ta = pymupdf.open(str(a))[0].get_text()
        tb = pymupdf.open(str(b))[0].get_text()
        assert "Čačak" in ta and "Ђорђе" in ta, ta
        assert "Nis;1" not in tb and "Nis" in tb, tb
    print("  CSV (UTF-8 bez BOM-a, „;“ i decimalni zarez): OK")


# ---------------------------------------------------------------- #15, #40 slike i šablon imena

def test_images_naming():
    from PIL import Image

    import images

    d = TMP / "slike"
    d.mkdir()
    Image.new("RGB", (200, 100), "red").save(d / "a.jpg")
    opts = oo.OutputOptions(name_template="{ime}_konv", conflict="preskoci", keep_dates=True)
    first = cv.convert(None, d / "a.jpg", cv.PDF, opts=opts)
    assert first.name == "a_konv.pdf"
    assert abs(first.stat().st_mtime - (d / "a.jpg").stat().st_mtime) < 2
    try:
        cv.convert(None, d / "a.jpg", cv.PDF, opts=opts)
        raise AssertionError("drugi put mora biti preskočeno")
    except oo.Skipped:
        pass
    pdf = text_pdf(d / "tri.pdf", pages=3)
    made = cv.convert(None, pdf, cv.IMAGES, opts=oo.OutputOptions(name_template="{ime}_x"), ocr_enabled=False)
    assert made.name == "tri_x_str-001.png" and (d / "tri_x_str-003.png").exists()
    again = cv.convert(None, pdf, cv.IMAGES, opts=oo.OutputOptions(name_template="{ime}_x"), ocr_enabled=False)
    assert again.name == "tri_x (1)_str-001.png", again
    merged = cv.merge_images([d / "a.jpg", d / "a.jpg"], d, opts=oo.OutputOptions(name_template="{ime}_m"))
    assert merged.name == "a (spojeno 2 slike)_m.pdf", merged
    assert images.merged_stem([d / "a.jpg"] * 21) == "a (spojeno 21 sliku)"
    print("  slike: šablon imena, preskoči, datumi, padež: OK")


# ---------------------------------------------------------------- #16 OCR i žig

def test_ocr_stamp():
    import ocr
    import pdf_stamp as ps
    from PIL import Image

    d = TMP / "ocr"
    d.mkdir()
    Image.new("RGB", (850, 1100), "white").save(d / "sken.png")
    doc = pymupdf.open()
    for _ in range(2):
        pg = doc.new_page()
        pg.insert_image(pg.rect, filename=str(d / "sken.png"))
    doc.save(str(d / "sken.pdf"))
    ps.add_page_numbers(d / "sken.pdf", d / "sken.pdf")
    ps.add_text_watermark(d / "sken.pdf", d / "sken.pdf", "POVERLJIVO")
    assert ocr.pages_needing_ocr(d / "sken.pdf") == [0, 1]
    # strana sa pravim tekstom preko slike ne traži OCR
    pg = doc[0]
    for k in range(12):
        put(pg, 72, 100 + 14 * k, "Ovo je pravi tekst dokumenta, ne žig niti broj strane, nego pasus.")
    doc.save(str(d / "tekst.pdf"))
    assert ocr.pages_needing_ocr(d / "tekst.pdf") == [1]
    print("  OCR ne preskače sken sa žigom i brojem strane: OK")


# ---------------------------------------------------------------- #12, #13, #14, #39 PDF alati

def _dark(pix, x, y):
    return sum(pix.pixel(int(x), int(y))[:3]) < 300


def test_stamp():
    import pdf_stamp as ps
    import pdf_tools as pt

    d = TMP / "zig"
    d.mkdir()
    # 12: podrazumevani format na engleskom
    i18n.set_language("en")
    try:
        assert ps.number_params({})["fmt"] == "Page {n} of {N}"
        assert ps.page_labels(2)[0] == "Page 1 of 2"
    finally:
        i18n.set_language("sr")
    assert ps.number_params({})["fmt"] == "Strana {n} od {N}"

    # 13: CropBox koji ne počinje u (0, 0), sa rotacijom i bez
    for rot in (0, 90, 180, 270):
        src = d / f"c{rot}.pdf"
        doc = pymupdf.open()
        pg = doc.new_page(width=800, height=1000)
        pg.set_cropbox(pymupdf.Rect(100, 200, 700, 900))
        pg.set_rotation(rot)
        doc.save(str(src))
        out = d / f"n{rot}.pdf"
        ps.add_page_numbers(src, out, "████", position="dole-desno", font_size=20)
        img = d / "crno.png"
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), False)
        pix.clear_with(0)
        pix.save(str(img))
        ps.add_image_watermark(out, out, str(img), scale=0.05, position="gore-levo", opacity=1)
        with pymupdf.open(str(out)) as o:
            pix = o[0].get_pixmap(dpi=72)
            w, h = pix.width, pix.height
            assert _dark(pix, w - 40, h - 33), (rot, "broj nije dole desno")   # broj u donjem desnom uglu
            assert _dark(pix, 40, 40), (rot, "slika nije gore levo")
            assert not _dark(pix, w - 40, 40) and not _dark(pix, 40, h - 33), rot
            assert "████" in o[0].get_text()
    # 14: PDF sa lozinkom vlasnika se ne skida tiho
    plain = text_pdf(d / "p.pdf")
    ps.protect(plain, d / "zasticen.pdf", owner_pw="vlasnik", allow_print=False)
    for fn in (lambda: pt.compress(d / "zasticen.pdf", d / "x.pdf", "niska"),
               lambda: ps.add_page_numbers(d / "zasticen.pdf", d / "y.pdf"),
               lambda: pt.extract(d / "zasticen.pdf", [1], d / "z.pdf")):
        try:
            fn()
            raise AssertionError("zaštićen PDF mora da se odbije")
        except pt.ToolError as e:
            assert "Zaštita" in str(e), e
    assert pt.page_count(d / "zasticen.pdf") == 1
    # 39: PDF/A + dorada
    assert oo.make_pdfa(plain)
    ps.apply_after_convert(plain, {"zig_posle_brojevi": True})
    assert oo.pdfa_info(plain) == ("2", "B")
    ps.apply_after_convert(plain, {"zig_posle_zastita": True, "zig_posle_lozinke": ps.seal({"owner": "v"})})
    assert pymupdf.open(str(plain)).is_encrypted or pymupdf.open(str(plain)).metadata.get("encryption")
    assert oo.pdfa_info(plain) is None
    print("  PDF alati: prevod formata, CropBox i rotacija, zaštita, PDF/A: OK")


# ---------------------------------------------------------------- #20 istorija sa lošim zapisima

def test_history():
    import tkinter as tk

    import history
    import history_window

    h = history.History(TMP / "ist.jsonl")
    now = time.time()
    good = json.dumps({"id": "abc123abc123", "ts": now, "source": "C:\\x\\a.pdf", "target": "docx", "status": "done"})
    lines = ["\ufeff" + good, good, good.replace("abc123abc123", ""),
             json.dumps({"ts": 1e18, "source": "x"}), '{"ts": NaN, "source": "x"}',
             json.dumps({"ts": now, "source": 5, "error": ["a", "b"], "status": "error", "duration": "3s"})]
    (TMP / "ist.jsonl").write_text("\n".join(lines) + "\n", encoding="utf-8")
    recs = h.load()
    ids = [r["id"] for r in recs]
    assert len(recs) == 4 and len(set(ids)) == 4, recs
    root = tk.Tk()
    root.withdraw()
    try:
        win = history_window.HistoryWindow(root, history=h)
        assert len(win.tree.get_children()) == 4
        win.destroy()
    finally:
        root.destroy()
    print("  istorija sa duplim i oštećenim zapisima se otvara: OK")


# ---------------------------------------------------------------- #22, #51 praćenje

def test_word_pdf_watch():
    """Word koji stoji dok otvara PDF (Office 16.0.20625.20232) gasi se i javlja WordPdfHang;
    proces koji radi (troši procesor) se ne dira."""
    import subprocess
    import time

    import converter as cv

    def alive(proc):
        return proc.poll() is None

    idle = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(120)"])
    busy = subprocess.Popen([sys.executable, "-c", "while True: pass"])
    try:
        # 1) stoji: nadzor ga gasi, blokirani poziv pukne, sesija ga zaboravlja
        s = cv.OfficeSession()
        s._pids["Word"] = {idle.pid}
        s._apps["Word"] = object()
        t0 = time.monotonic()
        try:
            with s.word_pdf_watch(idle_s=3, step=0.5):
                while alive(idle) and time.monotonic() - t0 < 30:   # kao COM poziv koji čeka Word
                    time.sleep(0.1)
                raise OSError("RPC server is unavailable")
        except cv.WordPdfHang:
            pass
        else:
            raise AssertionError("očekivan WordPdfHang")
        assert s.word_pdf_hung and not alive(idle) and "Word" not in s._apps and "Word" not in s._pids
        assert time.monotonic() - t0 < 10, time.monotonic() - t0
        # 2) radi: posle 5 s (duže od idle_s) i dalje živ, bez oznake zastoja
        s2 = cv.OfficeSession()
        s2._pids["Word"] = {busy.pid}
        with s2.word_pdf_watch(idle_s=3, step=0.5):
            time.sleep(5)
        assert alive(busy) and not s2.word_pdf_hung
        # 3) obična greška (ne zastoj) prolazi nepromenjena
        try:
            with s2.word_pdf_watch(idle_s=3, step=0.5):
                raise ValueError("x")
        except ValueError:
            pass
    finally:
        for proc in (idle, busy):
            proc.kill()
            proc.wait()
    print("  Word zaglavljen na PDF-u: ugašen i prijavljen; Word koji radi nije diran: OK")


def test_watch_state():
    import watch_folder as wf

    d = TMP / "prac"
    d.mkdir()
    f = d / "scan.pdf"
    f.write_bytes(b"%PDF-1 prvi")
    st = wf.State(d / "stanje.json")
    rule = wf.Rule(ulaz=str(d), cilj="xlsx", posle=wf.AFTER_KEEP, id="r1")
    st.mark("r1", f, "obradjen")
    assert st.is_done(rule, f, os.stat(f))
    time.sleep(0.05)
    f.write_bytes(b"%PDF-1 druga verzija, duza")
    assert not st.is_done(rule, f, os.stat(f))   # nova verzija pod istim imenom se obrađuje
    old = wf.MAX_ENTRIES
    wf.MAX_ENTRIES = 50
    try:
        files = []
        for k in range(80):
            p = d / f"p{k}.pdf"
            p.write_bytes(b"x")
            files.append(p)
            st.mark("r1", p, "pocetno")
        for k in range(10):
            st.mark("r1", d / f"novi{k}.pdf", "obradjen", os.stat(f))
        assert all(st.is_done(rule, p, os.stat(p)) for p in files)   # početni fajlovi nisu izgubili oznaku
    finally:
        wf.MAX_ENTRIES = old
    print("  praćenje: nova verzija fajla, granica zapisa: OK")


# ---------------------------------------------------------------- #28, #35/#59, #60, #61 ulazni fajlovi

def test_inputs():
    d = TMP / "ulaz"
    d.mkdir()
    (d / "prazan.pdf").write_bytes(b"")
    (d / "smece.pdf").write_bytes(os.urandom(4000))
    (d / "nije_pdf.pdf").write_text("ovo nije pdf", encoding="utf-8")
    (d / "prazan.docx").write_bytes(b"")
    (d / "pola.pptx").write_bytes(b"PK\x03\x04" + os.urandom(500))
    for name, target, want in (("prazan.pdf", cv.WORD, "prazan"), ("smece.pdf", cv.WORD, "oštećen"),
                               ("nije_pdf.pdf", cv.WORD, "oštećen"), ("prazan.docx", cv.PDF, "prazan"),
                               ("pola.pptx", cv.PDF, "oštećen")):
        try:
            cv.convert(None, d / name, target)
            raise AssertionError(f"{name}: mora da javi grešku")
        except cv.ConversionError as e:
            assert want in str(e), (name, e)
    # skraćen PDF: i „kao slike“ ga otvara
    full = text_pdf(d / "ceo.pdf", pages=2)
    data = full.read_bytes()
    (d / "skracen.pdf").write_bytes(data[: len(data) * 3 // 4])
    res = cv.convert(None, d / "skracen.pdf", cv.PPT, ppt_mode=cv.PPT_IMAGES, ocr_enabled=False)
    assert res.exists()
    # putanja duža od 260 znakova
    deep = Path("\\\\?\\" + str(d)) / ("a" * 60) / "Fascikla čćšđž" / ("b" * 60) / ("c" * 60)
    os.makedirs(deep, exist_ok=True)
    long_pdf = deep / ("dugo ime fajla " * 3 + ".pdf")
    long_pdf.write_bytes(data)
    plain = Path(str(long_pdf)[4:])
    assert len(str(plain)) > 260
    for target in (cv.EXCEL, cv.PPT, cv.IMAGES):
        out = cv.convert(None, plain, target, ocr_enabled=False)
        assert os.path.exists("\\\\?\\" + str(out)), (target, out)
    # poruke bez engleskih torki i privremenih imena
    assert cv._friendly(Exception("We're having trouble opening your PDF, it may be corrupted.\n"
                                  "(C:\\Users\\x\\AppData\\Local\\Temp\\konv_ab12\\e58910f3.pdf)"), cv.PDF, cv.WORD) \
        == "Fajl je oštećen ili nije u ispravnom formatu."
    assert "Exception" not in cv._friendly(Exception("(-2147352567, 'Exception occurred.', (0, None))"), cv.PPT, cv.PDF)
    shutil.rmtree("\\\\?\\" + str(d / ("a" * 60)), ignore_errors=True)
    print("  prazni, oštećeni i skraćeni fajlovi, duge putanje, poruke: OK")


# ---------------------------------------------------------------- #30, #31, #57 Office stanje

def test_office_state():
    key = TEST_KEY + r"\WordOptions"
    old_key, old_state = cv._WORD_OPTIONS_KEY, cv._state_file
    cv._WORD_OPTIONS_KEY = key
    cv._state_file = lambda: TMP / "office_sesija.json"
    try:
        a, b = cv.OfficeSession(), cv.OfficeSession()
        a._suppress_pdf_warning()
        b._suppress_pdf_warning()
        assert cv._read_pdf_warning() == 1
        a._restore_pdf_warning()
        assert cv._read_pdf_warning() == 1          # B još radi: zaštita ostaje
        b._restore_pdf_warning()
        assert cv._read_pdf_warning() is None        # vrednosti nije bilo, pa je i nema
        # pad: zapis procesa koji ne postoji se vraća pri sledećem pokretanju
        cv._write_pdf_warning(1)
        junk = TMP / "konv_zaostalo"
        junk.mkdir()
        (junk / "kopija.pdf").write_bytes(b"x")
        (TMP / "office_sesija.json").write_text(json.dumps(
            {"999999": {"created": 1, "pdf_warning": None, "temp": [str(junk)], "office": [[999999, 5]]}}))
        assert cv.recover_after_crash() == 1
        assert cv._read_pdf_warning() is None and not junk.exists() and not (TMP / "office_sesija.json").exists()
        # privremena fascikla koju drži drugi proces se upisuje za kasnije
        held = TMP / "konv_drzi"
        held.mkdir()
        h = lock_file = held / "f.pdf"
        lock_file.write_bytes(b"x")
        h = lock(lock_file)
        try:
            cv._rmtree(held, wait=0.3)
        finally:
            h.Close()
        assert str(held) in json.loads((TMP / "office_sesija.json").read_text())[str(os.getpid())]["temp"]
    finally:
        cv._WORD_OPTIONS_KEY, cv._state_file = old_key, old_state
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key)
        except OSError:
            pass
    print("  DisableConvertPdfWarning (brojač), oporavak posle pada, privremene kopije: OK")


# ---------------------------------------------------------------- #3, #24, #26, #56 instaler

def _payload(path: Path, version: str):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("paket.json", json.dumps({"name": "T", "version": version, "exe": "app.exe", "menu": False}))
        z.writestr("app/app.exe", b"exe " + version.encode())
        z.writestr("app/Deinstaliraj.exe", b"uninst")
        z.writestr("app/_internal/base_library.zip", b"lib " + version.encode())
        z.writestr("app/_internal/x.dll", b"dll")


def test_installer():
    import instalacija as ins

    d = TMP / "inst"
    d.mkdir()
    _payload(d / "v1.zip", "1.0.0")
    _payload(d / "v2.zip", "2.0.0")
    o = ins.Options(app_id="KfIsp", app_name="KF isp", target=d / "app", start_menu_dir=d / "start",
                    desktop_dir=d / "desk", reg_root=TEST_KEY + r"\Uninstall", settings_dir=d / "pod", menu=False)
    try:
        ins.install(d / "v1.zip", o)
        lib = d / "app" / "_internal" / "base_library.zip"
        old_timeout, ins.LOCK_WAIT = ins.LOCK_WAIT, 1.0
        h = lock(lib)
        try:
            ins.install(d / "v2.zip", o)
            raise AssertionError("zaključan fajl: instalacija mora da javi grešku")
        except ins.InstallError as e:
            assert "netaknuta" in str(e), e
        finally:
            h.Close()
        assert ins.Info.load(d / "app").version == "1.0.0" and (d / "app" / "app.exe").read_bytes() == b"exe 1.0.0"
        assert not (d / "app.novo").exists() and not (d / "app.staro").exists()
        # prečica koju je korisnik obrisao se ne vraća
        Path(ins.Info.load(d / "app").desktop_lnk).unlink()
        ins.install(d / "v2.zip", ins.Options(**{**o.__dict__, "target": d / "app"}))
        info = ins.Info.load(d / "app")
        assert info.version == "2.0.0" and not info.desktop_lnk and not list((d / "desk").glob("*.lnk"))
        # ostatak bez instalacija.json u fascikli iz registra: nova instalacija ga preuzima
        (d / "app" / ins.INFO_FILE).unlink()
        ins.install(d / "v2.zip", ins.Options(**{**o.__dict__, "target": None}))
        assert ins.Info.load(d / "app") is not None
        # deinstalacija sa zaključanim fajlom: deinstaler, zapis i ključ ostaju
        h = lock(lib)
        try:
            ins.uninstall(d / "app")
            raise AssertionError("zaključan fajl: deinstalacija mora da javi grešku")
        except ins.InstallError:
            pass
        finally:
            h.Close()
        assert (d / "app" / ins.UNINSTALL_EXE).exists() and ins.Info.load(d / "app") is not None
        assert ins.installed_location(o) is not None
        ins.uninstall(d / "app")
        assert ins.installed_location(o) is None and not (d / "app").exists()
        ins.LOCK_WAIT = old_timeout
        # „Pokreni sa Windowsom“ se briše samo ako pokreće exe iz te fascikle
        run = TEST_KEY + r"\Run"
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, run) as k:
            winreg.SetValueEx(k, ins.RUN_VALUE, 0, winreg.REG_SZ, f'"{d / "drugo" / "app.exe"}" --pozadina')
        assert not ins.remove_autostart(d / "app", run)
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, run) as k:
            winreg.SetValueEx(k, ins.RUN_VALUE, 0, winreg.REG_SZ, f'"{d / "app" / "app.exe"}" --pozadina')
        assert ins.remove_autostart(d / "app", run)
    finally:
        for sub in (r"\Run", r"\Uninstall\KfIsp", r"\Uninstall"):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TEST_KEY + sub)
            except OSError:
                pass
    print("  instaler: zaključan fajl, prečica, ostatak, deinstalacija, autostart: OK")


# ---------------------------------------------------------------- #17–#19, #23, #47, #49, #54 interfejs

def load_app():
    loader = importlib.machinery.SourceFileLoader("app_isp", str(SRC / "app.pyw"))
    spec = importlib.util.spec_from_loader("app_isp", loader)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["app_isp"] = mod
    loader.exec_module(mod)
    mod.TkinterDnD = None
    return mod


def test_ui():
    import tkinter as tk

    import cli
    import shortcuts
    import table_picker

    app_mod = load_app()
    d = TMP / "ui"
    d.mkdir()
    ui_common.save_settings({"pdf_target": "xlsx", "izlaz_otvori_rezultat": True, "brzina_topli_proces": False,
                             "zig_posle_brojevi": True})
    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    app = app_mod.App(root)
    calls = []
    orig_after = app_mod.oo.after_batch
    app_mod.oo.after_batch = lambda res, opts: calls.append(list(res))   # ništa se stvarno ne otvara
    try:
        def wait():
            end = time.monotonic() + 120
            while app.worker is not None:
                assert time.monotonic() < end
                root.update()
                time.sleep(0.02)
            root.update()

        # 17: klizač liste je pakovan pre liste
        root.geometry(f"{ui_common.px(720)}x{ui_common.px(620)}")
        root.deiconify()
        root.update()
        sb = [w for w in app.card.winfo_children() if w.winfo_class() == "TScrollbar"][0]
        assert sb.winfo_ismapped() and sb.winfo_width() > 2
        root.withdraw()

        # 18: isti fajl sa drugim ciljem iz menija dobija novu stavku; isti cilj se ponavlja
        pdf = text_pdf(d / "a.pdf")
        app._add_paths([str(pdf)], cli.parse(["--u", "xlsx", str(pdf)]))
        app._start_or_cancel()
        wait()
        assert [i.status for i in app.items] == ["done"]
        app._add_paths([str(pdf)], cli.parse(["--u", "png", str(pdf)]))
        assert [(i.target, i.status) for i in app.items] == [("xlsx", "done"), ("images", "waiting")]
        app._add_paths([str(pdf)], cli.parse(["--u", "xlsx", str(pdf)]))
        assert app.items[0].status == "waiting"
        app._clear()

        # 19: stavka sa greškom se posle ispravke konvertuje ponovo
        bad = d / "x.pdf"
        bad.write_text("nije pdf", encoding="utf-8")
        app._add_paths([str(bad)])
        app._start_or_cancel()
        wait()
        assert app.items[0].status == "error"
        shutil.copyfile(pdf, bad)
        app._start_or_cancel()
        wait()
        assert app.items[0].status == "done", app.items[0].message
        app._clear()

        # 23 i 54: rezultati praćenja se ne otvaraju; preskočen posao se otpisuje
        assert calls, "ručna konverzija treba da otvori rezultat"
        calls.clear()
        finished = []
        app.watcher.finished = lambda *a, **kw: finished.append((a, kw))
        app._add_watched(pdf, "xlsx", d / "izlaz")
        app._start_watched()
        wait()
        assert app.items[0].status == "done" and calls == [], calls
        app._add_watched(pdf, "xlsx", d / "izlaz")
        app._handle_event(("skipped", app.items[-1], "a.xlsx"))
        assert finished[-1][1].get("kind") == "preskocen"
        app._clear()

        # 49: „Podesi“ otvara karticu uključene opcije
        assert app._badge_tool() == "brojevi"

        # 47: razmak na kvačici ne otvara pregled; dugmad i izbori primaju fokus
        opened = []
        app.shortcuts["preview"] = lambda: opened.append(1)
        cb = tk.Checkbutton(root)
        ev = type("E", (), {"widget": cb, "state": 0, "keysym": "space", "keycode": 0x20})()
        assert shortcuts.match(ev).action == "preview"
        app._add_paths([str(pdf)])
        btn = app.btn_go
        assert btn.enabled and int(btn.cget("takefocus")) == 1 and int(app.segment.cget("takefocus")) == 1
        before = app.segment.value
        assert app.segment.bind("<Right>") and app.segment.bind("<Left>")
        app.segment._step(1)
        assert app.segment.value != before
        app.segment.select("xlsx")
    finally:
        app_mod.oo.after_batch = orig_after
        try:
            root.destroy()
        except tk.TclError:
            pass
    # Space na kvačici: bind_shortcuts ne poziva akciju
    root = tk.Tk()
    root.withdraw()
    hits = []
    shortcuts.bind_shortcuts(root, {"preview": lambda: hits.append(1)})
    cb = tk.Checkbutton(root)
    cb.pack()
    root.update()
    cb.focus_force()
    cb.event_generate("<KeyPress>", keysym="space", keycode=0x20)
    root.update()
    assert hits == [], hits
    assert shortcuts._is_control(cb) and shortcuts._is_control(ui_common.FlatButton(root, "x", lambda: None))
    assert not shortcuts._is_control(tk.Label(root))

    # 45: izbor tabela na uskom prozoru ima klizač i točkić
    tables = [{"index": i, "page": 1, "pages": [1], "rows": 5, "cols": 3, "kind": "lines",
               "preview": [["a", "b", "c"]] * 4} for i in range(6)]
    dlg = table_picker.TablePicker(root, tables, title="x.pdf")
    dlg.top.deiconify()
    dlg.top.geometry(f"{ui_common.px(460)}x{ui_common.px(320)}")
    for _ in range(5):
        dlg.top.update()
    assert dlg.sb.winfo_ismapped() and dlg.sb.winfo_width() > 2 and dlg._overflow()
    root.destroy()
    print("  interfejs: klizač, --u, ponovna konverzija, praćenje, Podesi, tastatura: OK")


def test_office():
    """Samo uz KF_OFFICE=1: PDF/A posle izbora strana kroz Word, prazan i zaključan izlaz."""
    if os.environ.get("KF_OFFICE") != "1":
        print("  Office (Word PDF/A + strane): preskočeno (pokreni sa KF_OFFICE=1)")
        return
    d = TMP / "office"
    d.mkdir()
    with cv.OfficeSession() as s:
        word = s.app("Word")
        doc = word.Documents.Add()
        doc.Content.Text = "Prva strana"
        doc.Content.InsertParagraphAfter()
        doc.Content.InsertBreak(7)   # wdPageBreak
        doc.Content.InsertAfter("Druga strana")
        doc.SaveAs2(str(d / "dve.docx"), FileFormat=16)
        doc.Close(0)
        out = cv.convert(s, d / "dve.docx", cv.PDF, pages="1", opts=oo.OutputOptions(pdf_a=True))
        assert pymupdf.open(str(out)).page_count == 1
        assert oo.pdfa_info(out) is not None and oo.pdfa_info(out)[1] in ("B", "U"), oo.pdfa_info(out)
        h = lock(out)
        try:
            try:
                cv.convert(s, d / "dve.docx", cv.PDF, opts=oo.OutputOptions(conflict="prepisi"))
                raise AssertionError("zaključan PDF")
            except cv.ConversionError as e:
                assert "otvoren u drugom programu" in str(e), e
        finally:
            h.Close()
        assert not list(d.glob("~kf*"))
    print("  Office: PDF/A posle izbora strana, zaključan izlaz: OK")


def main():
    shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)   # i duge putanje iz testa
    TMP.mkdir(parents=True, exist_ok=True)
    try:
        test_numbers()
        test_csv()
        test_pdfa_trim()
        test_excel()
        test_locked_overwrite()
        test_images_naming()
        test_inputs()
        test_ocr_stamp()
        test_stamp()
        test_history()
        test_watch_state()
        test_word_pdf_watch()
        test_office_state()
        test_installer()
        test_pptx_fonts()
        test_vreme_parallel()
        test_ui()
        test_office()
    finally:
        shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TEST_KEY)
        except OSError:
            pass
    print("OK")


if __name__ == "__main__":
    main()
