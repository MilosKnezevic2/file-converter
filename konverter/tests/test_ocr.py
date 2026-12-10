"""Test OCR-a za skenirane PDF-ove (ocr.py, ocr_ui.py), od kraja do kraja.

Pravi „sken“ (tekst nacrtan u sliku), pusti OCR i proveri da konverzija u Word,
Excel i PowerPoint (izmenjivo i kao slike) sadrži prepoznat tekst.

    py -I -X utf8 konverter\\tests\\test_ocr.py
"""

from __future__ import annotations

import difflib
import io
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE))

import pymupdf  # noqa: E402
from PIL import Image  # noqa: E402

import converter as cv  # noqa: E402
import ocr  # noqa: E402

TMP = Path(os.environ["TEMP"]) / "kf_ocr"
ARIAL = str(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "arial.ttf")

TITLE = "Faktura broj 2024-117"
BUYER = "Kupac: Preduzeće Đurđevak d.o.o., Šabac"
NOTE = "Napomena: plaćanje u roku od 15 dana, šećer i čačak."
ROWS = [("Stavka", "Kol.", "Cena", "Iznos"), ("Papir A4", "10", "450,00", "4.500,00"),
        ("Toner crni", "2", "6.990,50", "13.981,00"), ("Fascikle", "25", "38,20", "955,00")]
TABLE_WORDS = [c for r in ROWS for c in " ".join(r).split()]
WORDS = (TITLE + " " + BUYER + " " + NOTE).split() + TABLE_WORDS


# ---------------------------------------------------------------- probni fajlovi

def _draw_page(a):
    a.insert_font(fontname="ar", fontfile=ARIAL)
    a.insert_text((72, 80), TITLE, fontsize=18, fontname="ar", color=(0.1, 0.2, 0.7))
    a.insert_text((72, 110), BUYER, fontsize=11, fontname="ar")
    xs, y0, rh = [70, 250, 330, 430, 530], 140, 24
    for r in range(len(ROWS) + 1):
        a.draw_line((xs[0], y0 + r * rh), (xs[-1], y0 + r * rh), color=(0, 0, 0), width=1)
    for x in xs:
        a.draw_line((x, y0), (x, y0 + len(ROWS) * rh), color=(0, 0, 0), width=1)
    for r, row in enumerate(ROWS):
        for c, cell in enumerate(row):
            a.insert_text((xs[c] + 6, y0 + r * rh + 16), cell, fontsize=11, fontname="ar")
    a.insert_text((72, 300), NOTE, fontsize=11, fontname="ar")
    a.draw_circle((480, 80), 25, color=None, fill=(0.9, 0.4, 0.1))   # „logo“


def make_scan(path: Path, dpi: int = 200, sideways: int = 0, rotate: int = 0, native_page: bool = False):
    """Kao pravi sken: tekst se nacrta na pomoćnoj strani, pa ide u PDF samo kao slika.
    sideways: list je skeniran postrance; rotate: /Rotate koji ga vraća uspravno."""
    aux = pymupdf.open()
    _draw_page(aux.new_page(width=595, height=842))
    pix = aux[0].get_pixmap(dpi=dpi)
    img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
    if sideways:
        img = img.rotate(sideways, expand=True)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    doc = pymupdf.open()
    p = doc.new_page(width=img.width * 72 / dpi, height=img.height * 72 / dpi)
    p.insert_image(p.rect, stream=buf.getvalue())
    if rotate:
        p.set_rotation(rotate)
    if native_page:   # druga strana ima pravi tekst i ne sme da ide na OCR
        q = doc.new_page(width=595, height=842)
        q.insert_text((72, 100), "Ovo je obicna strana sa pravim tekstom, bez skeniranja.", fontsize=12)
    doc.save(str(path))
    return path


# ---------------------------------------------------------------- čitanje rezultata

def _tokens(text: str) -> list[str]:
    return [w for w in re.split(r"\s+", text) if w]


def recall(found_text: str, expected=WORDS) -> float:
    """Udeo očekivanih reči koje postoje u rezultatu (dozvoljena je sitna OCR greška)."""
    found = set(_tokens(found_text))
    hit = 0
    for w in expected:
        if w in found or difflib.get_close_matches(w, found, n=1, cutoff=0.8):
            hit += 1
    return hit / len(expected)


def docx_text(p: Path) -> str:
    x = zipfile.ZipFile(p).read("word/document.xml").decode("utf8")
    x = re.sub(r"<mc:Fallback>.*?</mc:Fallback>", "", x, flags=re.S)
    return " ".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", x))


def xlsx_text(p: Path) -> str:
    from openpyxl import load_workbook

    wb = load_workbook(p)
    cells = [c for ws in wb for row in ws.iter_rows(values_only=True) for c in row if c is not None]
    return " ".join(_excel_str(c) for c in cells)


def _excel_str(v) -> str:
    if isinstance(v, (int, float)):   # Excel čuva broj (4500), a ne tekst „4.500,00“: oba oblika
        return f"{v:g} " + f"{v:,.2f}".replace(",", " ").replace(".", ",").replace(" ", ".")
    return str(v)


def pptx_text(p: Path, notes: bool = False) -> str:
    from pptx import Presentation

    out = []
    for s in Presentation(str(p)).slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                out.append(sh.text_frame.text)
            if getattr(sh, "has_table", False) and sh.has_table:
                out.extend(c.text for r in sh.table.rows for c in r.cells)
        if notes and s.has_notes_slide:
            out.append(s.notes_slide.notes_text_frame.text)
    return " ".join(out)


def pdf_text(p: Path) -> str:
    with pymupdf.open(str(p)) as d:
        return " ".join(page.get_text() for page in d)


# ---------------------------------------------------------------- testovi

def test_languages():
    langs = ocr.languages()
    assert langs, "Windows OCR nema nijedan jezik"
    tags = [t for t, _ in langs]
    print("  OCR jezici:", ", ".join(f"{t} ({n})" for t, n in langs))
    print("  srpski latinica:", any(t.startswith("sr-Latn") for t in tags),
          "| srpski ćirilica:", any(t.startswith("sr-Cyrl") for t in tags))
    assert ocr.is_available()


def test_batch_edge():
    """Red čitan u grupi sa širim redom: znak na samoj ivici (tačka na kraju rečenice) ostaje.

    Model ga ponekad postavi jedan korak iza širine reda; ranije se izlaz sekao tačno na širini."""
    import numpy as np

    import ocr_engine

    table = ["", "a", "."]

    class Sess:                                   # 8 px po koraku, kao pravi model
        def run(self, _, feed):
            x = feed["x"]
            steps = x.shape[3] // 8
            prob = np.zeros((x.shape[0], steps, len(table)), np.float32)
            prob[:, :, 0] = 1.0
            for b in range(x.shape[0]):
                width = int((x[b, 0, 0] != 0).sum())          # dopuna je 0
                used = round(steps * width / x.shape[3])
                prob[b, 0, :] = (0, 1, 0)                     # „a“ na početku
                if used < steps:
                    prob[b, used, :] = (0, 0, 1)              # „.“ korak iza širine reda
            return [prob]

    eng = object.__new__(ocr_engine.Engine)
    eng.rec, eng.chars = {"latin": Sess()}, {"latin": table}
    h = ocr_engine.REC_H
    crops = [np.full((h, 10 * h, 3), 40, np.uint8), np.full((h, 40 * h, 3), 40, np.uint8)]
    lines = [ocr_engine._Line(np.zeros((4, 2), np.float32), 1.0) for _ in crops]
    eng._read(lines, crops, "latin")
    assert lines[0].text == "a.", lines[0].text
    assert all(0 <= x <= lines[0].width for _, x, _ in lines[0].chars[:1])


def test_needs_ocr(scan: Path):
    assert ocr.needs_ocr(scan)
    assert ocr.pages_needing_ocr(scan) == [0]     # druga strana ima pravi tekst
    native = TMP / "native.pdf"
    d = pymupdf.open()
    d.new_page().insert_text((72, 72), "Pravi tekst, nije sken. " * 3)
    d.save(str(native))
    assert not ocr.needs_ocr(native)
    assert not ocr.needs_ocr(TMP / "nema.pdf")     # nepostojeći fajl: bez izuzetka


def test_modes():
    assert ocr.mode_for(cv.WORD) == ocr.MODE_EDITABLE
    assert ocr.mode_for(cv.EXCEL) == ocr.MODE_EDITABLE
    assert ocr.mode_for(cv.PPT, cv.PPT_EDITABLE) == ocr.MODE_EDITABLE
    assert ocr.mode_for(cv.PPT, cv.PPT_IMAGES) == ocr.MODE_SEARCHABLE
    assert ocr.mode_for(cv.PDF) == ocr.MODE_SEARCHABLE


def test_searchable(scan: Path):
    out = ocr.ocr_pdf(scan, TMP / "pretraziv.pdf", mode=ocr.MODE_SEARCHABLE)
    with pymupdf.open(str(out)) as d:
        p = d[0]
        trace = p.get_texttrace()
        assert trace and all(s["type"] == 3 for s in trace), "sloj mora biti nevidljiv"
        assert p.get_image_info(), "originalna slika mora da ostane"
        text = p.get_text()
        assert "\xa0" not in text, "razmak ne sme da bude U+00A0"
        # Reč stoji tamo gde je na skenu („Faktura“ je na x=72, osnovna linija y=80)
        w = next(w for w in p.get_text("words") if w[4] == "Faktura")
        assert abs(w[0] - 72) < 4 and abs(w[3] - 80) < 6, w
        assert "Ovo je obicna strana" in d[1].get_text()   # strana bez OCR-a ostaje ista
    r = recall(text)
    print(f"  pretraživ PDF: {r:.0%} reči")
    assert r >= 0.85
    assert not ocr.needs_ocr(out) and ocr.needs_ocr(out, visible=True)


def test_editable(scan: Path):
    out = ocr.ocr_pdf(scan, TMP / "izmenjiv.pdf", mode=ocr.MODE_EDITABLE)
    with pymupdf.open(str(out)) as d:
        p = d[0]
        trace = p.get_texttrace()
        assert trace and all(s["type"] == 0 for s in trace), "tekst mora biti vidljiv"
        text = p.get_text()
        lines = [dr for dr in p.get_drawings() if dr["items"][0][0] == "l"]
        assert len(lines) >= 9, f"linije tabele treba da postanu vektori ({len(lines)})"
        images = p.get_image_info()
        assert images and all(i["bbox"][2] - i["bbox"][0] < 200 for i in images), "logo kao mala slika"
        blue = [s for s in trace if s["color"][2] > 0.4 and s["color"][0] < 0.4]
        assert blue, "naslov treba da zadrži plavu boju"
    r = recall(text)
    print(f"  izmenjiv PDF: {r:.0%} reči")
    assert r >= 0.85
    assert not ocr.needs_ocr(out, visible=True)


def test_rotated():
    # List skeniran postrance, a /Rotate ga vraća uspravno: reči moraju biti na pravom mestu
    f = make_scan(TMP / "rot.pdf", sideways=90, rotate=90)
    out = ocr.ocr_pdf(f, TMP / "rot_ocr.pdf", mode=ocr.MODE_SEARCHABLE)
    with pymupdf.open(str(out)) as d:
        w = next(w for w in d[0].get_text("words") if w[4] == "Faktura")
        assert abs(w[0] - 72) < 4 and abs(w[3] - 80) < 6, w
        assert recall(d[0].get_text()) >= 0.85
    # List postrance bez /Rotate: OCR sam nalazi pravi smer, izmenjiva strana je uspravna
    f = make_scan(TMP / "side.pdf", sideways=270)
    out = ocr.ocr_pdf(f, TMP / "side_ocr.pdf", mode=ocr.MODE_EDITABLE)
    with pymupdf.open(str(out)) as d:
        assert d[0].rect.height > d[0].rect.width
        assert recall(d[0].get_text()) >= 0.85


def test_fallback(scan: Path):
    """PP-OCR padne na strani (npr. modul fali u zapakovanoj aplikaciji): strana ide kroz Windows OCR."""
    if not ocr._paddle_ok():
        print("  preskočeno (PP-OCR nije dostupan)")
        return
    import ocr_engine

    real = ocr_engine.Engine.recognize

    def broken(self, gray):
        raise ModuleNotFoundError("No module named 'unittest'")

    ocr_engine.Engine.recognize = broken
    try:
        out = ocr.ocr_pdf(scan, TMP / "rezerva.pdf", mode=ocr.MODE_SEARCHABLE)
        with pymupdf.open(str(out)) as d:
            assert recall(d[0].get_text()) >= 0.85, d[0].get_text()
        print("  Windows OCR preuzeo stranu: OK")
        # padne i rezerva: kontrola kvaliteta mora da prijavi stranu bez teksta, ne 100 %
        real_fb = ocr._windows_fallback
        ocr._windows_fallback = lambda engine: (_ for _ in ()).throw(RuntimeError("nema ni Windows OCR-a"))
        try:
            ocr.ocr_pdf(scan, TMP / "bez_teksta.pdf", mode=ocr.MODE_SEARCHABLE)
        finally:
            ocr._windows_fallback = real_fb
    finally:
        ocr_engine.Engine.recognize = real
    import quality

    page = {"page": 1, "issues": [], "score": 100}
    quality._ocr_notes(scan, [page])
    assert page["score"] <= 40 and any("nije prepoznata" in i for i in page["issues"]), page
    print("  strana bez OCR teksta u kontroli kvaliteta: OK")


def test_conversions(scan: Path):
    """Od kraja do kraja: for_target + converter.convert za svaki cilj."""
    out_dir = TMP / "izlaz"
    results = {}
    with cv.OfficeSession() as session:
        # Excel: converter na strani sa tabelom uzima samo tabelu (isto i za PDF koji nije sken)
        for name, target, ppt_mode, read, expected in (
            ("Word", cv.WORD, cv.PPT_EDITABLE, docx_text, WORDS),
            ("Excel", cv.EXCEL, cv.PPT_EDITABLE, xlsx_text, TABLE_WORDS),
            ("PowerPoint izmenjivo", cv.PPT, cv.PPT_EDITABLE, pptx_text, WORDS),
            ("PowerPoint kao slike", cv.PPT, cv.PPT_IMAGES, lambda p: pptx_text(p, notes=True), WORDS),
        ):
            with ocr.for_target(scan, target, ppt_mode) as pdf:
                assert pdf != scan, "skenirani PDF mora da prođe kroz OCR"
                res = cv.convert(session, pdf, target, out_dir, ppt_mode=ppt_mode)
            assert not pdf.exists(), "privremeni OCR fajl se briše"
            r = recall(read(res), expected)
            results[name] = r
            print(f"  {name}: {r:.0%} reči  ({res.name})")
    assert all(r >= 0.8 for r in results.values()), results
    # Bez OCR-a pdf_pptx ne bi dao nijednu reč (strana je samo slika); convert ga radi sam ako je uključen
    with cv.OfficeSession() as session:
        bare = cv.convert(session, scan, cv.PPT, out_dir, ppt_mode=cv.PPT_EDITABLE, ocr_enabled=False)
        auto = cv.convert(session, scan, cv.PPT, out_dir, ppt_mode=cv.PPT_EDITABLE)
    assert recall(pptx_text(bare)) < 0.1
    assert recall(pptx_text(auto)) >= 0.8


def test_unavailable(scan: Path):
    real = ocr._winrt

    def broken():
        raise ocr.OcrError(ocr.t("Windows OCR nije dostupan na ovom računaru, pa skenirani PDF ne može "
                                 "da se pretvori u tekst."))

    ocr._winrt = broken
    os.environ["KONVERTER_OCR"] = "windows"      # bez PP-OCR modela: ostaje samo Windows OCR
    try:
        assert not ocr.is_available()
        try:
            ocr.ocr_pdf(scan, TMP / "x.pdf")
            raise AssertionError("očekivana greška")
        except ocr.OcrError as e:
            assert "Windows OCR nije dostupan" in str(e)
            assert isinstance(e, cv.ConversionError)   # aplikacija je prikazuje kao grešku konverzije
        with ocr.for_target(scan, cv.WORD) as pdf:     # Word ima svoj OCR: nastavlja sa originalom
            assert pdf == scan
        try:
            with ocr.for_target(scan, cv.EXCEL):
                pass
            raise AssertionError("očekivana greška")
        except ocr.OcrError:
            pass
    finally:
        ocr._winrt = real
        os.environ.pop("KONVERTER_OCR", None)
    try:
        ocr.ocr_pdf(scan, TMP / "x.pdf", lang="xx-Nepostoji")
        raise AssertionError("očekivana greška")
    except ocr.OcrError as e:
        assert "xx-Nepostoji" in str(e)


def test_cancel(scan: Path):
    class Stop(Exception):
        pass

    def progress(n, total):
        raise Stop

    try:
        with ocr.for_target(scan, cv.WORD, progress=progress):
            raise AssertionError("OCR je trebalo da bude prekinut")
    except Stop:
        pass


def test_ui():
    import tkinter as tk

    import ocr_ui
    import ui_common

    root = tk.Tk()
    root.withdraw()
    try:
        ui_common.setup_display(root)
        changes = []
        row = ocr_ui.OcrOptions(root, {"ocr_jezik": "sr-Latn-RS"}, on_change=lambda: changes.append(1),
                                langs=[("en-US", "English"), ("sr-Latn-RS", "Srpski")])
        row.pack()
        root.update_idletasks()
        assert row.active and row.lang == "sr-Latn-RS"
        assert row.combo.get() == "Srpski"
        row.combo.current(0)
        row._on_lang()
        assert row.lang is None and row.settings() == {"ocr_ukljucen": True, "ocr_jezik": ""}
        row.seg.select("off")
        assert not row.active and row.settings()["ocr_ukljucen"] is False and len(changes) == 2
        assert not row.lang_box.winfo_ismapped()
        # Bez Windows OCR-a: samo poruka, a sačuvana želja korisnika se ne gubi
        none = ocr_ui.OcrOptions(root, {"ocr_ukljucen": True}, langs=[])
        assert not none.active and none.settings()["ocr_ukljucen"] is True
        assert ocr_ui.progress_text(2, 5).endswith("strana 2 od 5…")
        assert ocr_ui.languages()   # pravi spisak sa ovog računara
    finally:
        root.destroy()


def main():
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        scan = make_scan(TMP / "sken.pdf", native_page=True)
        for test in (test_languages, test_modes, test_batch_edge, test_ui):
            print(test.__name__)
            test()
        for test in (test_needs_ocr, test_searchable, test_editable, test_unavailable, test_cancel,
                     test_fallback, test_conversions):
            print(test.__name__)
            test(scan)
        print("test_rotated")
        test_rotated()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
