"""Testovi za izbor strana (page_range, page_range_ui).

    py -I -X utf8 konverter\\tests\\test_strane.py            # parser, PDF, interfejs
    py -I -X utf8 konverter\\tests\\test_strane.py --office   # + Word/PowerPoint/Excel -> PDF -> strane
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import pymupdf  # noqa: E402

import page_range as pr  # noqa: E402
from page_range import PageRangeError, parse_range  # noqa: E402

WORK = Path(tempfile.gettempdir()) / "kf_strane"


def raises(text, count, part):
    try:
        parse_range(text, count)
    except PageRangeError as e:
        assert part in str(e), (text, str(e))
        return
    raise AssertionError(f"nije prijavljena greška za {text!r}")


def test_parse():
    assert parse_range("1-5, 8, 10-", 12) == [0, 1, 2, 3, 4, 7, 9, 10, 11]
    assert parse_range("-3", 10) == [0, 1, 2]
    assert parse_range("10-", 12) == [9, 10, 11]
    assert parse_range("  8 ,1 - 3 ;2, 3 ", 10) == [0, 1, 2, 7]
    assert parse_range("2–4", 5) == [1, 2, 3]  # crtica iz Worda
    assert parse_range("1-3,", 5) == [0, 1, 2]
    for every in ("", "   ", "sve", "SVE", "all", "*", None):
        assert parse_range(every, 4) == [0, 1, 2, 3]
    assert parse_range("5", 5) == [4]
    raises("5-3", 10, "obrnut")
    raises("0", 10, "od 1")
    raises("11", 10, "ne postoji")
    raises("3-20", 10, "ne postoji")
    raises("12-", 10, "ne postoji")
    for junk in ("abc", "1--3", "-", "1-2-3", "1.5", "a-3", "3a"):
        raises(junk, 10, "nije broj")
    raises(",", 10, "Upiši")
    assert pr.check("1-3, x") and pr.check("1-3, 8") is None
    assert pr.check("1-100") is None and pr.check("1-100", 10)  # bez broja strana: samo sintaksa
    assert pr.format_range([0, 1, 2, 7, 9, 10, 11]) == "1-3, 8, 10-12"
    assert pr.format_range(list(range(5)), 5) == "sve" and pr.format_range([3]) == "4"
    assert pr.normalize("8,1-3, 2") == "1-3, 8" and pr.normalize("sve") == "" and pr.normalize("10-, -2") == "10-, -2"


def make_pdf(path: Path, n: int = 10) -> Path:
    doc = pymupdf.open()
    for i in range(n):
        doc.new_page().insert_text((72, 72), f"Strana {i + 1}")
    for i in range(n - 1):
        doc[i].insert_link({"kind": pymupdf.LINK_GOTO, "from": pymupdf.Rect(72, 100, 200, 120), "page": i + 1,
                            "to": pymupdf.Point(0, 0)})
    doc[0].insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(72, 130, 200, 150), "uri": "https://example.com"})
    doc.set_toc([[1, f"Poglavlje {i + 1}", i + 1] for i in range(n)])
    doc.save(str(path))
    doc.close()
    return path


def texts(path: Path) -> list[str]:
    with pymupdf.open(str(path)) as doc:
        return [p.get_text().strip() for p in doc]


def test_pdf():
    src = make_pdf(WORK / "src.pdf")
    dst = pr.extract_pages(src, [0, 1, 2, 4, 7, 9], WORK / "out" / "sel.pdf")
    assert dst.exists() and texts(dst) == ["Strana 1", "Strana 2", "Strana 3", "Strana 5", "Strana 8", "Strana 10"]
    with pymupdf.open(str(dst)) as doc:
        toc = doc.get_toc()
        assert [e[1] for e in toc] == ["Poglavlje 1", "Poglavlje 2", "Poglavlje 3", "Poglavlje 5", "Poglavlje 8",
                                       "Poglavlje 10"], toc
        assert [e[2] for e in toc] == [1, 2, 3, 4, 5, 6]
        links0 = doc[0].get_links()
        assert any(lk.get("uri") == "https://example.com" for lk in links0)
        assert any(lk.get("page") == 1 for lk in links0)  # 1 -> 2 i dalje radi
        assert not doc[3].get_links()  # 5 -> 6: strana 6 je izbačena, link nestaje
    assert texts(pr.extract_pages(src, list(range(10)), WORK / "sve.pdf")) == texts(src)

    for bad in ([], [10], [-1]):
        try:
            pr.extract_pages(src, bad, WORK / "x.pdf")
            raise AssertionError(bad)
        except PageRangeError:
            pass

    # Na istom mestu (Office -> PDF), i kad je putanja duža od 260 znakova
    deep = WORK / ("d" * 120) / ("e" * 120)
    os.makedirs(pr._long(deep), exist_ok=True)
    inplace = deep / "dokument.pdf"
    shutil.copyfile(src, pr._long(inplace))
    assert len(str(inplace)) > 260
    assert pr.trim_pdf(inplace, "") == inplace and pr.pdf_page_count(inplace) == 10
    pr.trim_pdf(inplace, "-2, 9-")
    assert pr.pdf_page_count(inplace) == 4
    assert [t.split()[1] for t in texts_long(inplace)] == ["1", "2", "9", "10"]
    assert not [f for f in os.listdir(pr._long(deep)) if f.startswith("~")]
    try:
        pr.trim_pdf(inplace, "5")
        raise AssertionError("strana 5 ne postoji")
    except PageRangeError as e:
        assert "poslednja je 4" in str(e)

    # PDF -> Word/PPT/Excel: privremena kopija sa istim imenom, posle se briše
    with pr.selected_copy(src, "sve") as p:
        assert p == src
    with pr.selected_copy(src, "3-4") as p:
        assert p != src and p.name == "src.pdf" and texts(p) == ["Strana 3", "Strana 4"]
        tmp_dir = p.parent
    assert not tmp_dir.exists()

    locked = WORK / "lozinka.pdf"
    with pymupdf.open(str(src)) as doc:
        doc.save(str(locked), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="tajna", owner_pw="tajna")
    try:
        pr.trim_pdf(locked, "1")
        raise AssertionError("lozinka")
    except PageRangeError as e:
        assert "lozink" in str(e)
    (WORK / "smece.pdf").write_bytes(b"nije pdf")
    try:
        pr.pdf_page_count(WORK / "smece.pdf")
        raise AssertionError("smeće")
    except PageRangeError:
        pass


def texts_long(path: Path) -> list[str]:
    with open(pr._long(path), "rb") as f:
        with pymupdf.open(stream=f.read(), filetype="pdf") as doc:
            return [p.get_text().strip() for p in doc]


def test_ui():
    import tkinter as tk
    from tkinter import ttk

    import page_range_ui as pui
    import ui_common as ui
    from ui_common import C

    root = tk.Tk()
    root.attributes("-alpha", 0.0)  # mora biti prikazan da bi Treeview imao bbox, ali se ne vidi
    root.geometry("700x300+0+0")
    ui.setup_display(root)
    try:
        changes = []
        field = pui.PagesField(root, page_count=10, on_change=lambda text, ok: changes.append((text, ok)))
        field.pack()
        root.update()
        assert field.get() == "" and field.var.get() == "sve" and field.ok and field._placeholder
        field.entry.focus_force()
        root.update()
        assert field.var.get() == "" and not field._placeholder
        field.var.set("1-3, x")
        assert not field.ok and field.entry.cget("highlightbackground") == C["err"]
        assert "nije broj" in field.msg.cget("text") and changes[-1] == ("1-3, x", False)
        field.var.set("2-4, 8")
        assert field.ok and field.msg.cget("text") == "izabrano: 4 od 10" and changes[-1] == ("2-4, 8", True)
        field.set_page_count(5)
        assert not field.ok and "ne postoji" in field.msg.cget("text")
        field.set_page_count(None)
        assert field.ok
        field.set_enabled(False)
        assert field.entry.cget("state") == "disabled"
        field.set_enabled(True)
        field.var.set("4")  # upis mimo tastature dok je prikazan „sve“ ne sme da se izgubi
        root.focus_force()
        root.update()
        assert field.get() == "4" and not field._placeholder
        root.focus_force()
        field.set("")
        root.update()
        assert field.get() == "" and field._placeholder

        data = {"a": ["", 12], "b": ["2-3", 4], "c": ["", None]}
        opened = []
        tree = ttk.Treeview(root, columns=("file", "pages", "status"), show="headings", height=4)
        for c in ("file", "pages", "status"):
            tree.column(c, width=200)
        for iid in data:
            tree.insert("", "end", iid=iid, values=(iid, data[iid][0] or "sve", ""))

        def set_pages(iid, text):
            data[iid][0] = text
            tree.set(iid, "pages", text or "sve")

        ed = pui.PagesCellEditor(tree, "pages", get=lambda i: tuple(data[i]), set=set_pages,
                                 on_other_double=lambda e: opened.append(e))
        tree.pack()
        root.update()
        ed.edit("a")
        assert ed.entry is not None and ed.entry.winfo_ismapped() is not None
        ed.entry.delete(0, "end")
        ed.entry.insert(0, "8, 1-3")
        ed.commit()
        assert data["a"][0] == "1-3, 8" and tree.set("a", "pages") == "1-3, 8" and ed.entry is None
        ed.edit("b")
        ed.entry.delete(0, "end")
        ed.entry.insert(0, "3-9")  # b ima 4 strane
        ed.commit()
        assert ed.entry is not None and data["b"][0] == "2-3"
        assert "ne postoji" in ed.tip.cget("text") and ed.entry.cget("highlightbackground") == C["err"]
        ed.cancel()
        assert ed.entry is None and data["b"][0] == "2-3"

        # Više izabranih redova: ista vrednost za sve, provera po najmanjem dokumentu
        tree.selection_set(("a", "b"))
        ed.edit("a")
        assert ed.targets == ["a", "b"]
        ed.entry.delete(0, "end")
        ed.entry.insert(0, "5")
        assert not ed._validate()
        ed.entry.delete(0, "end")
        ed.entry.insert(0, "sve")
        ed.commit()
        assert data["a"][0] == "" and data["b"][0] == "" and tree.set("b", "pages") == "sve"

        # Dvoklik: kolona „Strane“ otvara izmenu, ostale kolone idu dalje (otvaranje fajla)
        x, y, w, h = tree.bbox("c", "pages")
        ev = type("E", (), {"x": x + 5, "y": y + h // 2})()
        assert ed._double(ev) == "break" and ed.entry is not None and ed.targets == ["c"]
        ed.cancel()
        x, y, w, h = tree.bbox("c", "file")
        ed._double(type("E", (), {"x": x + 5, "y": y + h // 2})())
        assert len(opened) == 1 and ed.entry is None
    finally:
        root.destroy()


def test_office():
    """Word/PowerPoint/Excel -> PDF ceo, pa trim_pdf (preporučeni put). Uz to i direktan
    izvoz opsega preko COM-a, da se vidi šta Office podržava."""
    import converter as cv
    from docx import Document
    from openpyxl import Workbook
    from openpyxl.worksheet.pagebreak import Break
    from pptx import Presentation

    d = Document()
    for i in range(6):
        d.add_paragraph(f"Word {i + 1}")
        if i < 5:
            d.add_page_break()
    d.save(WORK / "w.docx")
    prs = Presentation()
    for i in range(5):
        prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = f"Slajd {i + 1}"
    prs.slides[2]._element.set("show", "0")  # skriven slajd 3
    prs.save(WORK / "p.pptx")
    wb = Workbook()
    ws = wb.active
    for r in range(1, 31):
        ws.cell(r, 1, f"Red {r}")
    for r in (10, 20):
        ws.row_breaks.append(Break(id=r))
    wb.create_sheet("B")["A1"] = "List B"
    wb.save(WORK / "x.xlsx")

    first = lambda p: [t.split("\n")[0] for t in texts(p)]  # noqa: E731
    out = WORK / "office"
    with cv.OfficeSession() as s:
        w = pr.trim_pdf(cv.convert(s, WORK / "w.docx", cv.PDF, out), "2, 4-")
        assert first(w) == ["Word 2", "Word 4", "Word 5", "Word 6"], first(w)
        p = pr.trim_pdf(cv.convert(s, WORK / "p.pptx", cv.PDF, out), "3-")
        assert first(p) == ["Slajd 4", "Slajd 5"], first(p)  # skriveni slajd 3 nije strana PDF-a
        x = pr.trim_pdf(cv.convert(s, WORK / "x.xlsx", cv.PDF, out), "-1, 4")
        assert first(x) == ["Red 1", "List B"], first(x)

        # Direktno iz Office-a: samo neprekidan opseg
        word = s.app("Word")
        doc = cv.retry(lambda: word.Documents.Open(str(WORK / "w.docx"), ReadOnly=True, Visible=False))
        try:
            cv.retry(lambda: doc.ExportAsFixedFormat(OutputFileName=str(out / "w_2_3.pdf"), ExportFormat=17,
                                                     OpenAfterExport=False, Range=3, From=2, To=3))  # wdExportFromTo
        finally:
            cv.retry(lambda: doc.Close(SaveChanges=0))
        assert first(out / "w_2_3.pdf") == ["Word 2", "Word 3"]

        ppt = s.app("PowerPoint")
        pres = cv.retry(lambda: ppt.Presentations.Open(str(WORK / "p.pptx"), ReadOnly=True, Untitled=False,
                                                       WithWindow=False))
        try:
            ranges = pres.PrintOptions.Ranges
            ranges.ClearAll()
            rng = ranges.Add(2, 4)
            # 2 = ppFixedFormatTypePDF, 1 = štampa, 0 = bez okvira, 1 = vertikalno, 1 = slajdovi,
            # 0 = bez skrivenih, opseg, 4 = ppPrintSlideRange
            cv.retry(lambda: pres.ExportAsFixedFormat(str(out / "p_2_4.pdf"), 2, 1, 0, 1, 1, 0, rng, 4))
        finally:
            cv.retry(lambda: pres.Close())
        assert first(out / "p_2_4.pdf") == ["Slajd 2", "Slajd 4"]  # brojevi slajdova, skriveni se preskače

        excel = s.app("Excel")
        book = cv.retry(lambda: excel.Workbooks.Open(str(WORK / "x.xlsx"), UpdateLinks=0, ReadOnly=True))
        try:
            # From/To rade SAMO pozicijski; imenovani From=/To= Excel tiho ignoriše
            cv._with_pdf_printer(excel, lambda: cv.retry(
                lambda: book.ExportAsFixedFormat(0, str(out / "x_2_3.pdf"), 0, True, False, 2, 3)))
        finally:
            cv.retry(lambda: book.Close(SaveChanges=False))
        assert first(out / "x_2_3.pdf") == ["Red 11", "Red 21"], first(out / "x_2_3.pdf")


def wipe():
    shutil.rmtree("\\\\?\\" + str(WORK), ignore_errors=True)  # i fajlovi dublji od 260 znakova


if __name__ == "__main__":
    wipe()
    WORK.mkdir(parents=True)
    try:
        test_parse()
        test_pdf()
        test_ui()
        if "--office" in sys.argv:
            test_office()
    finally:
        wipe()
    print("OK")
