"""Test za output_options.py i settings_dialog.py (podešavanja izlaza).
Pokretanje: py -I -X utf8 konverter\\tests\\test_izlaz.py   (dodaj --bez-office da preskočiš Office deo)"""

from __future__ import annotations

import os
import queue
import shutil
import sys
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import output_options as oo  # noqa: E402
import ui_common  # noqa: E402
from output_options import OutputOptions  # noqa: E402

TMP = Path(os.environ["TEMP"]) / "kf_izlaz"
NOW = datetime(2026, 3, 7, 9, 5, 30)


def test_names():
    o = OutputOptions()
    assert oo.render_name("C:/x/Izveštaj.docx", "pdf", o) == "Izveštaj.pdf"
    o.name_template = "{ime}_{format}"
    assert oo.render_name("C:/x/Izveštaj.docx", "pdf", o) == "Izveštaj_PDF.pdf"
    assert oo.render_name("C:/x/a.pdf", "docx", o) == "a_Word.docx"
    assert oo.render_name("C:/x/a.pdf", "pptx", o) == "a_PowerPoint.pptx"
    o.name_template = "{datum}_{ime}"
    assert oo.render_name("a.xlsx", "pdf", o, now=NOW) == "2026-03-07_a.pdf"
    o.name_template = "{ime}-{ext}-{vreme}"
    assert oo.render_name("a.XLSX", "pdf", o, now=NOW) == "a-xlsx-09-05.pdf"
    o.name_template = "{brojac:03} {ime}"
    assert oo.render_name("a.docx", "pdf", o, n=7) == "007 a.pdf"
    o.name_template = "{brojac}_{ime}"
    assert oo.render_name("a.docx", "pdf", o, n=12) == "12_a.pdf"
    o.name_template = "{ime} {datum:%d.%m.%Y} {vreme:%H:%M}"
    assert oo.render_name("a.docx", "pdf", o, now=NOW) == "a 07.03.2026 09_05.pdf"  # dvotačka je zabranjena
    # Zabranjeni znakovi, rezervisana imena, tačke na kraju, dužina
    o.name_template = "{ime}"
    assert oo.safe_filename('a<b>c:d"e/f\\g|h?i*j') == "a_b_c_d_e_f_g_h_i_j"
    assert oo.safe_filename("CON") == "_CON" and oo.safe_filename("lpt1.txt") == "_lpt1.txt"
    assert oo.safe_filename("ime. . ") == "ime"
    assert oo.safe_filename("  ") == "fajl" and oo.safe_filename("???", "x") == "x"
    long = oo.render_name("C:/x/" + "š" * 300 + ".docx", "pdf", o)
    assert len(long) == oo.MAX_STEM + 4, len(long)
    # Neispravan šablon u podešavanjima ne sme da sruši konverziju: koristi se {ime}
    o.name_template = "{nepostoji}"
    assert oo.render_name("a.docx", "pdf", o) == "a.pdf"


def test_validate():
    v = oo.validate_template
    for ok in ("{ime}", "{ime}_{format}", "{datum}_{ime}", "{brojac:03}_{format}", "{vreme:%H%M%S}", "x {ime} y"):
        assert v(ok) is None, (ok, v(ok))
    for bad in ("", "  ", "{nepostoji}", "{ime", "ime}", "{datum}_{format}", "{brojac:abc}", "{ime:x}"):
        assert v(bad), bad
    assert "{nepostoji}" in v("{ime}{nepostoji}")


def test_settings():
    o = OutputOptions(name_template="{ime}_{format}", conflict="pitaj", pdf_quality="velicina", pdf_a=True,
                      open_result=True, open_folder_after=True, keep_dates=True)
    s = o.to_settings()
    assert all(k.startswith("izlaz_") for k in s) and len(s) == 7
    assert OutputOptions.from_settings(s) == o
    bad = OutputOptions.from_settings({"izlaz_sukob": "nesto", "izlaz_pdf_kvalitet": 3, "izlaz_pdf_a": "da",
                                       "izlaz_sablon": "{x}"})
    assert bad == OutputOptions()
    assert OutputOptions.from_settings({}) == OutputOptions()


def test_destination():
    d = TMP / "dest"
    d.mkdir()
    (d / "a.pdf").write_text("staro")
    o = OutputOptions()
    assert oo.resolve_destination(d, "novo.pdf", o) == d / "novo.pdf"
    assert oo.resolve_destination(d, "a.pdf", o) == d / "a (1).pdf"
    (d / "a (1).pdf").write_text("x")
    assert oo.resolve_destination(d, "a.pdf", o) == d / "a (2).pdf"
    o.conflict = "prepisi"
    assert oo.resolve_destination(d, "a.pdf", o) == d / "a.pdf"
    o.conflict = "preskoci"
    assert oo.resolve_destination(d, "a.pdf", o) is None
    assert oo.resolve_destination(d, "b.pdf", o) == d / "b.pdf"
    # Fascikla sa istim imenom: uvek broj
    (d / "f.pdf").mkdir()
    o.conflict = "prepisi"
    assert oo.resolve_destination(d, "f.pdf", o) == d / "f (1).pdf"
    # Ista serija: drugi fajl sa istim imenom ne prepisuje prvi
    reserved: set = set()
    first = oo.resolve_destination(d, "a.pdf", o, reserved=reserved)
    second = oo.resolve_destination(d, "a.pdf", o, reserved=reserved)
    assert first == d / "a.pdf" and second == d / "a (2).pdf", (first, second)
    third = oo.resolve_destination(d, "c.pdf", o, reserved=reserved)
    fourth = oo.resolve_destination(d, "c.pdf", o, reserved=reserved)
    assert third == d / "c.pdf" and fourth == d / "c (1).pdf"
    # „Pitaj“
    o.conflict = "pitaj"
    asked = []
    for answer, expected in (("broj", d / "a (2).pdf"), ("prepisi", d / "a.pdf"), ("preskoci", None), (None, None)):
        got = oo.resolve_destination(d, "a.pdf", o, ask=lambda p, a=answer: (asked.append(p), a)[1])
        assert got == expected, (answer, got)
    assert asked == [d / "a.pdf"] * 4
    assert oo.resolve_destination(d, "a.pdf", o) == d / "a (2).pdf"  # bez ask: broj
    assert oo.resolve_destination(d, "nema.pdf", o, ask=lambda p: 1 / 0) == d / "nema.pdf"  # ne pita bez potrebe
    # remembering: „primeni na sve“
    calls = []
    ask = oo.remembering(lambda p: (calls.append(p), ("prepisi", len(calls) == 2))[1])
    assert [ask(Path(f"{i}")) for i in range(4)] == ["prepisi"] * 4 and len(calls) == 2
    # Putanja duža od 260 znakova
    deep = d / ("p" * 120) / ("q" * 120)
    os.makedirs(oo._long(deep))
    Path(oo._long(deep / "a.pdf")).write_text("x")
    assert oo.resolve_destination(deep, "a.pdf", OutputOptions()) == deep / "a (1).pdf"


def test_overwrite_safe():
    d = TMP / "over"
    d.mkdir()
    dst = d / "a.pdf"
    work = oo.work_path(dst)
    assert work == dst  # ne postoji: piše se direktno
    dst.write_text("staro")
    work = oo.work_path(dst)
    assert work != dst and work.parent == d and work.suffix == ".pdf"
    work.write_text("novo")
    assert dst.read_text() == "staro"  # dok novi nije gotov, stari je netaknut
    assert oo.finalize(work, dst) == dst and dst.read_text() == "novo" and not work.exists()


def test_after():
    d = TMP / "after"
    d.mkdir()
    src, dst = d / "src.docx", d / "dst.pdf"
    src.write_text("x")
    old = time.time() - 400 * 86400
    os.utime(src, (old, old))
    time.sleep(1.2)
    dst.write_text("y")
    oo.after_file(src, dst, OutputOptions())
    assert abs(dst.stat().st_mtime - old) > 1000
    assert abs(dst.stat().st_birthtime - src.stat().st_birthtime) > 1
    oo.after_file(src, dst, OutputOptions(keep_dates=True))
    s, r = src.stat(), dst.stat()
    assert abs(r.st_mtime - old) < 0.1, (r.st_mtime, old)
    assert abs(r.st_birthtime - s.st_birthtime) < 0.1, (r.st_birthtime, s.st_birthtime)

    log = []
    fake = dict(open_file=lambda p: log.append(("open", p)), reveal=lambda p: log.append(("folder", p)))
    res = [d / "1.pdf", d / "2.pdf"]
    assert oo.after_batch(res, OutputOptions(), **fake) == [] and log == []
    assert oo.after_batch(res, OutputOptions(open_result=True), **fake) == [("open", res[0]), ("open", res[1])]
    log.clear()
    many = [d / f"{i}.pdf" for i in range(oo.OPEN_LIMIT + 1)]
    assert oo.after_batch(many, OutputOptions(open_result=True), **fake) == [("folder", many[-1])]
    other = [d / "1.pdf", TMP / "x.pdf", d / "2.pdf"]
    assert oo.after_batch(other, OutputOptions(open_folder_after=True), **fake) == \
        [("folder", d / "2.pdf"), ("folder", TMP / "x.pdf")]
    assert oo.after_batch([], OutputOptions(open_result=True), **fake) == []


def test_pdf_args():
    p, s = OutputOptions(), OutputOptions(pdf_quality="velicina", pdf_a=True)
    assert oo.apply_pdf_options("Word", p) == {"OptimizeFor": 0, "UseISO19005_1": False}
    assert oo.apply_pdf_options("Word", s) == {"OptimizeFor": 1, "UseISO19005_1": True}
    assert oo.apply_pdf_options("PowerPoint", p) == {"Intent": 2, "UseISO19005_1": False}
    assert oo.apply_pdf_options("PowerPoint", s) == {"Intent": 1, "UseISO19005_1": True}
    assert oo.apply_pdf_options("Excel", p) == {"Quality": 0} and oo.apply_pdf_options("Excel", s) == {"Quality": 1}


def check_pdfa_structure(path: Path):
    import pymupdf

    with pymupdf.open(path) as doc:
        cat = doc.pdf_catalog()
        assert doc.xref_get_key(cat, "OutputIntents")[0] == "array"
        meta = int(doc.xref_get_key(cat, "Metadata")[1].split()[0])
        assert doc.xref_get_key(meta, "Filter")[0] == "null"  # PDF/A: XMP ne sme biti komprimovan
        assert "ID" in doc.pdf_trailer()
        for page in doc:
            assert all(f[1] != "n/a" for f in page.get_fonts(full=True)), page.get_fonts(full=True)
        xmp = doc.get_xml_metadata()
        created = oo._xmp_date(doc.metadata["creationDate"])
        assert created and created in xmp, (created, xmp[:400])
        assert doc.metadata["producer"] in xmp


def test_make_pdfa_fallback():
    import pymupdf

    p = TMP / "base14.pdf"
    with pymupdf.open() as doc:
        doc.new_page().insert_text((72, 72), "Helvetica nije ugrađena", fontname="helv")
        doc.save(p)
    before = p.read_bytes()
    assert oo.make_pdfa(p) is False and p.read_bytes() == before and oo.pdfa_info(p) is None


def make_office_inputs(d: Path) -> dict[str, Path]:
    import random

    import docx
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XImage
    from PIL import Image
    from pptx import Presentation
    from pptx.util import Inches

    rnd = random.Random(3)
    Image.frombytes("RGB", (240, 180), bytes(rnd.getrandbits(8) for _ in range(240 * 180 * 3))) \
        .resize((2400, 1800)).save(d / "foto.jpg", quality=95)
    doc = docx.Document()
    doc.add_heading("Naslov čćšđž", 1)
    doc.add_paragraph("Tekst za proveru izvoza.")
    doc.add_picture(str(d / "foto.jpg"), width=docx.shared.Inches(6))
    doc.save(d / "w.docx")
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(0.3), Inches(6), Inches(1)).text_frame.text = "Slajd čćšđž"
    slide.shapes.add_picture(str(d / "foto.jpg"), Inches(1), Inches(1.3), Inches(8))
    prs.save(d / "p.pptx")
    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = "Tabela čćšđž", 12.5
    img = XImage(str(d / "foto.jpg"))
    img.width, img.height = 640, 480
    ws.add_image(img, "B3")
    wb.save(d / "x.xlsx")
    return {"docx": d / "w.docx", "pptx": d / "p.pptx", "xlsx": d / "x.xlsx"}


def test_office():
    import converter as cv
    import pymupdf

    d = TMP / "office"
    d.mkdir()
    inputs = make_office_inputs(d)
    variants = {"stampa": OutputOptions(), "velicina": OutputOptions(pdf_quality="velicina"),
                "pdfa": OutputOptions(pdf_a=True), "pdfa_mala": OutputOptions(pdf_a=True, pdf_quality="velicina")}
    sizes = {}
    with cv.OfficeSession() as session:
        for kind, src in inputs.items():
            for name, opts in variants.items():
                dst = d / f"{kind}_{name}.pdf"
                cv._via_temp_copy(session, oo.pdf_exporter(kind, opts), src, dst)
                assert dst.exists() and dst.stat().st_size > 1000, dst
                with pymupdf.open(dst) as doc:
                    assert "čćšđž" in doc[0].get_text(), (dst, doc[0].get_text())
                sizes[kind, name] = dst.stat().st_size
                print(f"  {dst.name:22} {sizes[kind, name]:>8} B  PDF/A: {oo.pdfa_info(dst)}")
    for kind in inputs:
        assert sizes[kind, "velicina"] < sizes[kind, "stampa"] * 0.8, (kind, sizes)
        assert sizes[kind, "pdfa_mala"] < sizes[kind, "pdfa"], (kind, sizes)
        assert oo.pdfa_info(d / f"{kind}_stampa.pdf") is None
    for kind, expected in (("docx", ("3", "A")), ("pptx", ("3", "A")), ("xlsx", ("2", "B"))):
        for name in ("pdfa", "pdfa_mala"):
            got = oo.pdfa_info(d / f"{kind}_{name}.pdf")
            assert got == expected, (kind, name, got)
    for name in ("pdfa", "pdfa_mala"):
        check_pdfa_structure(d / f"xlsx_{name}.pdf")


def test_ui():
    import settings_dialog as sd

    ui_common.SETTINGS_FILE = TMP / "podesavanja.json"   # nikad pravi fajl korisnika
    ui_common.save_settings({"drugo": 1, "izlaz_sablon": "{ime}_{format}", "izlaz_pdf_a": True})

    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    saved = []
    dlg = sd.SettingsDialog(root, on_saved=saved.append)
    titles = [s[0] for s in dlg.sections]
    assert titles == ["Izlaz", "PDF", "Posle konverzije"], titles
    out, pdf, after = (s[1] for s in dlg.sections)
    assert out.var.get() == "{ime}_{format}" and pdf.pdf_a.get() is True
    assert "Izveštaj_PDF.pdf" in out.preview.cget("text")

    class Extra(tk.Frame):
        def __init__(self, master, settings):
            super().__init__(master, bg=ui_common.C["card"])
            self.err = None
            self.got = dict(settings)
            tk.Label(self, text="Tema").pack()

        def validate(self):
            return self.err

        def collect(self, s):
            s["tema_boja"] = "tamna"

    extra = dlg.add_section("Tema", Extra)
    assert extra.got.get("drugo") == 1
    dlg.show("Tema")
    assert extra.winfo_manager() == "pack" and not out.winfo_manager()

    out.var.set("{nepostoji}")
    root.update()
    assert out.preview.cget("fg") == ui_common.C["err"]
    dlg.save()
    assert dlg.winfo_exists() and dlg.current == "Izlaz" and "nepostoji" in dlg.error.cget("text") and not saved
    out.var.set("{brojac:02}_{ime}")
    out.conflict.select("pitaj")
    pdf.quality.select("velicina")
    after.vars["izlaz_zadrzi_datume"].set(True)
    extra.err = "Greška u temi"
    dlg.save()
    assert dlg.current == "Tema" and "Greška u temi" in dlg.error.cget("text") and not saved
    extra.err = None
    dlg.save()
    assert saved and not dlg.winfo_exists()
    s = ui_common.load_settings()
    assert s["drugo"] == 1 and s["tema_boja"] == "tamna"
    o = OutputOptions.from_settings(s)
    assert o == OutputOptions(name_template="{brojac:02}_{ime}", conflict="pitaj", pdf_quality="velicina",
                              pdf_a=True, keep_dates=True), o

    # register_section: pojavljuje se u svakom novom dijalogu
    sd.register_section("Jezik", lambda master, st: tk.Frame(master))
    dlg2 = sd.SettingsDialog(root)
    assert [x[0] for x in dlg2.sections][-1] == "Jezik"
    root.after(200, lambda: dlg2.destroy())
    assert dlg2.run() is None  # zatvoren bez čuvanja
    sd._registered.clear()

    # „Fajl već postoji“ iz pozadinskog thread-a (kao App._work → App._poll)
    events: queue.Queue = queue.Queue()
    answers = []
    worker = threading.Thread(target=lambda: answers.append(
        sd.ask_conflict_from_thread(events.put, TMP / "a.pdf")), daemon=True)
    worker.start()

    def click_after_open():
        for w in root.winfo_children():
            if isinstance(w, sd.ConflictDialog):
                w.all_var.set(True)
                w._answer("prepisi")
                return
        root.after(50, click_after_open)

    deadline = time.time() + 10
    while worker.is_alive() and time.time() < deadline:
        try:
            ev = events.get(timeout=0.05)
        except queue.Empty:
            root.update()
            continue
        assert ev[0] == "izlaz_sukob"
        root.after(100, click_after_open)
        ev[1].show(root)
    worker.join(2)
    assert answers == [("prepisi", True)], answers

    # Otkazivanje dok se čeka odgovor
    req = sd.ConflictRequest(TMP / "b.pdf")
    assert req.wait(cancelled=lambda: True) == (None, False)
    root.destroy()


def main():
    shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        tests = [test_names, test_validate, test_settings, test_destination, test_overwrite_safe, test_after,
                 test_pdf_args, test_make_pdfa_fallback, test_ui]
        if "--bez-office" not in sys.argv:
            tests.append(test_office)
        for fn in tests:
            fn()
            print(f"{fn.__name__}: OK")
    finally:
        shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
