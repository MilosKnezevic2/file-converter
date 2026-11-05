"""Testovi za bolji PDF -> Excel (pdf_excel.py) i dijalog za izbor tabela (table_picker.py).

Pokretanje: py -I -X utf8 konverter\\tests\\test_excel.py
Probni PDF-ovi se crtaju PyMuPDF-om u %TEMP%\\kf_excel i brišu se na kraju.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import pymupdf  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

import pdf_excel  # noqa: E402
from converter import ConversionError  # noqa: E402

WORK = Path(tempfile.gettempdir()) / "kf_excel"
FONT_FILE = r"C:\Windows\Fonts\arial.ttf"
FONT = pymupdf.Font(fontfile=FONT_FILE)
FS = 10

PARAGRAPH = ("Ovaj izveštaj prikazuje rezultate poslovanja za prethodni period. Prodaja je rasla u većini "
             "regiona, a troškovi su ostali u okviru plana. Posebno je značajan rast u segmentu malih "
             "preduzeća, gde je broj novih korisnika udvostručen u odnosu na isti period prošle godine. "
             "U nastavku su date tabele sa detaljima po artiklima i regionima, kao i napomene o metodologiji.")


def new_page(doc):
    page = doc.new_page(width=595, height=842)
    page.insert_font(fontname="ar", fontfile=FONT_FILE)
    return page


def text(page, x, y, s, right=False, size=FS):
    if right:
        x -= FONT.text_length(s, size)
    page.insert_text((x, y), s, fontname="ar", fontsize=size)


def paragraph(page, y0, y1, s=PARAGRAPH, x0=60, x1=535):
    rc = page.insert_textbox(pymupdf.Rect(x0, y0, x1, y1), s, fontname="ar", fontsize=FS, align=3)
    assert rc >= 0, "pasus ne staje u okvir"


def lined_table(page, x, y, widths, rows, row_h=20):
    """Tabela sa svim linijama; kolone posle prve su desno poravnate."""
    total = sum(widths)
    for i in range(len(rows) + 1):
        page.draw_line((x, y + i * row_h), (x + total, y + i * row_h), width=0.6)
    cx = x
    for w in widths + [0]:
        page.draw_line((cx, y), (cx, y + len(rows) * row_h), width=0.6)
        cx += w
    for i, row in enumerate(rows):
        cx = x
        for j, (w, s) in enumerate(zip(widths, row)):
            if j == 0 or i == 0:
                text(page, cx + 4, y + i * row_h + 14, s)
            else:
                text(page, cx + w - 4, y + i * row_h + 14, s, right=True)
            cx += w
    return y + len(rows) * row_h


def text_table(page, x, y, widths, rows, row_h=16, right_from=1):
    """Tabela bez ijedne linije: samo poravnat tekst."""
    for i, row in enumerate(rows):
        cx = x
        for j, (w, s) in enumerate(zip(widths, row)):
            if j >= right_from and i > 0 or (j >= right_from and i == 0):
                text(page, cx + w, y + i * row_h, s, right=True)
            else:
                text(page, cx, y + i * row_h, s)
            cx += w
    return y + len(rows) * row_h


HEAD = ["Šifra", "Artikal", "Količina", "Cena"]
BODY = [["007", "Čokolada", "12", "1.234,56"],
        ["120", "Kafa", "5", "899,00"],
        ["0450", "Šećer", "40", "12,5"],
        ["9", "Đumbir čaj", "3", "2.000,00"]]


def make_pdfs() -> dict[str, Path]:
    WORK.mkdir(parents=True, exist_ok=True)
    out: dict[str, Path] = {}

    # 1) Tabela sa linijama između naslova i pasusa
    doc = pymupdf.open()
    p = new_page(doc)
    text(p, 60, 70, "Izveštaj o prodaji", size=16)
    paragraph(p, 90, 170)
    end = lined_table(p, 60, 190, [70, 180, 90, 100], [HEAD] + BODY)
    paragraph(p, end + 20, end + 110)
    out["lines"] = WORK / "lines.pdf"
    doc.save(out["lines"])

    # 2) Tabela bez linija između dva pasusa
    doc = pymupdf.open()
    p = new_page(doc)
    paragraph(p, 60, 150)
    rows = [["Region", "Q1", "Q2", "Q3", "Rast"]] + [
        ["Beograd", "1.200", "1.350,50", "1.500", "12,5%"],
        ["Novi Sad", "800", "950,25", "990", "8,1%"],
        ["Niš", "640", "700,00", "720", "4,0%"],
        ["Kragujevac", "410", "455,75", "480", "6,3%"],
        ["Subotica", "300", "320,00", "350", "3,2%"]]
    end = text_table(p, 60, 180, [130, 80, 90, 80, 80], rows)
    paragraph(p, end + 20, end + 110)
    out["text"] = WORK / "text.pdf"
    doc.save(out["text"])

    # 3) Tabela sa linijama preko dve strane, zaglavlje se ponavlja, broj strane u podnožju
    doc = pymupdf.open()
    long_rows = [[f"{100 + i}", f"Artikal broj {i}", str(i * 3), f"{i},50"] for i in range(1, 51)]
    p = new_page(doc)
    text(p, 60, 60, "Spisak artikala", size=14)
    lined_table(p, 60, 80, [70, 180, 90, 100], [HEAD] + long_rows[:35])
    text(p, 290, 820, "1")
    p = new_page(doc)
    lined_table(p, 60, 70, [70, 180, 90, 100], [HEAD] + long_rows[35:])
    text(p, 290, 820, "2")
    out["two_lines"] = WORK / "two_lines.pdf"
    doc.save(out["two_lines"])

    # 4) Tabela bez linija preko dve strane, bez ponovljenog zaglavlja
    doc = pymupdf.open()
    hdr = ["Datum", "Opis", "Iznos", "Saldo"]
    tx = [[f"{d:02d}.10.2026", f"Uplata {d}", f"{d * 10},00", f"{d * 100},00"] for d in range(1, 71)]
    p = new_page(doc)
    text(p, 60, 60, "Izvod sa računa", size=14)
    text_table(p, 60, 90, [90, 200, 90, 100], [hdr] + tx[:44], right_from=2)
    p = new_page(doc)
    text_table(p, 60, 70, [90, 200, 90, 100], tx[44:], right_from=2)
    out["two_text"] = WORK / "two_text.pdf"
    doc.save(out["two_text"])

    # 5) Samo tekst: pasusi, dve kolone novinskog preloma, nabrajanje
    doc = pymupdf.open()
    p = new_page(doc)
    text(p, 60, 70, "Uvod", size=16)
    paragraph(p, 90, 180)
    paragraph(p, 190, 280, PARAGRAPH.replace("Ovaj", "Drugi"))
    paragraph(p, 300, 560, PARAGRAPH * 2, x0=60, x1=285)
    paragraph(p, 300, 560, PARAGRAPH * 2, x0=310, x1=535)
    for k, s in enumerate(["• prva stavka spiska", "• druga stavka", "• treća stavka spiska"]):
        text(p, 70, 600 + k * 16, s)
    # nabrajanje sa tabulatorom posle oznake: dve „kolone“, ali nije tabela
    for k, s in enumerate(["Uvod", "Metod rada", "Rezultati", "Zaključak", "Literatura"]):
        text(p, 70, 670 + k * 16, "•")
        text(p, 95, 670 + k * 16, s)
        text(p, 300, 670 + k * 16, f"{k + 1}.")
        text(p, 325, 670 + k * 16, s.lower())  # dve liste jedna pored druge daju 4 „kolone“
    p = new_page(doc)
    for k, s in enumerate(["Uvod", "Metod rada", "Rezultati", "Zaključak", "Literatura"]):
        text(p, 70, 100 + k * 16, f"{k + 1}.")
        text(p, 95, 100 + k * 16, s)
    out["prose"] = WORK / "prose.pdf"
    doc.save(out["prose"])

    # 6) Dve različite tabele na dve strane (ne smeju da se spoje)
    doc = pymupdf.open()
    p = new_page(doc)
    lined_table(p, 60, 80, [70, 180, 90, 100], [HEAD] + BODY)
    p = new_page(doc)
    text(p, 60, 300, "Druga tabela", size=14)
    text_table(p, 60, 330, [150, 100, 100], [["Grad", "Stanovnika", "Površina"],
                                            ["Beograd", "1.681.405", "3.234,96"],
                                            ["Novi Sad", "368.967", "699,00"],
                                            ["Niš", "260.237", "596,73"]])
    out["mixed"] = WORK / "mixed.pdf"
    doc.save(out["mixed"])

    # 7) Tabela bez linija i bez brojeva, sa kolonom „Rb.“ (ne sme da se odbaci kao nabrajanje)
    doc = pymupdf.open()
    p = new_page(doc)
    text_table(p, 60, 100, [50, 120, 120, 120], [["Rb.", "Ime", "Prezime", "Grad"],
                                                ["1.", "Petar", "Petrović", "Beograd"],
                                                ["2.", "Ana", "Jovanović", "Novi Sad"],
                                                ["3.", "Đorđe", "Ilić", "Niš"]], right_from=9)
    out["rb"] = WORK / "rb.pdf"
    doc.save(out["rb"])
    return out


def cells(ws):
    return [[c.value for c in row] for row in ws.iter_rows()]


def test_lines(pdf: Path):
    tabs = pdf_excel.list_tables(pdf)
    assert len(tabs) == 1, tabs
    tb = tabs[0]
    assert tb["kind"] == "lines" and tb["rows"] == 5 and tb["cols"] == 4, tb
    assert tb["preview"][0] == HEAD, tb["preview"][0]

    dst = WORK / "lines.xlsx"
    pdf_excel.export(pdf, dst)
    wb = load_workbook(dst)
    assert wb.sheetnames == ["Strana 1 - T1"], wb.sheetnames
    ws = wb.active
    v = cells(ws)
    assert v[0] == HEAD
    assert v[1] == ["007", "Čokolada", 12, 1234.56], v[1]       # vodeće nule ostaju tekst
    assert v[3] == ["0450", "Šećer", 40, 12.5], v[3]
    assert v[4][0] == 9 and v[4][3] == 2000.0
    assert ws["A1"].font.bold and ws["A1"].fill.fgColor.rgb.endswith("2F5597")
    assert ws.freeze_panes == "A2"
    assert ws["D2"].number_format == "#,##0.00", ws["D2"].number_format
    print("  tabela sa linijama: OK")


def test_text(pdf: Path):
    tabs = pdf_excel.list_tables(pdf)
    assert len(tabs) == 1, [(t["rows"], t["cols"], t["preview"]) for t in tabs]
    tb = tabs[0]
    assert tb["kind"] == "text" and tb["rows"] == 6 and tb["cols"] == 5, tb
    assert tb["preview"][0] == ["Region", "Q1", "Q2", "Q3", "Rast"], tb["preview"]

    dst = WORK / "text.xlsx"
    pdf_excel.export(pdf, dst)
    v = cells(load_workbook(dst).active)
    assert v[1][:4] == ["Beograd", 1200.0, 1350.5, 1500.0], v[1]   # „1.200“ uz decimalni zarez = hiljadu dvesta
    assert abs(v[1][4] - 0.125) < 1e-9, v[1]
    assert v[3][0] == "Niš"
    assert all("Ovaj izveštaj" not in str(c) for r in v for c in r), "pasus je ušao u tabelu"
    print("  tabela bez linija: OK")


def test_two_pages(pdf: Path, kind: str, total_rows: int):
    tabs = pdf_excel.list_tables(pdf)
    assert len(tabs) == 1, [(t["pages"], t["rows"], t["cols"]) for t in tabs]
    tb = tabs[0]
    assert tb["kind"] == kind and tb["pages"] == [1, 2], tb
    assert tb["rows"] == total_rows, (tb["rows"], total_rows)

    dst = WORK / f"two_{kind}.xlsx"
    pdf_excel.export(pdf, dst)
    wb = load_workbook(dst)
    assert wb.sheetnames == ["Strane 1-2 - T1"], wb.sheetnames
    v = cells(wb.active)
    assert len(v) == total_rows
    heads = sum(1 for r in v if r[0] in ("Šifra", "Datum"))
    assert heads == 1, "ponovljeno zaglavlje nije preskočeno"
    print(f"  tabela preko dve strane ({kind}): OK")


def test_prose(pdf: Path):
    tabs = pdf_excel.list_tables(pdf)
    assert tabs == [], [(t["rows"], t["cols"], t["preview"]) for t in tabs]
    dst = WORK / "prose.xlsx"
    pdf_excel.export(pdf, dst)  # bez tabela: tekst strane ide u list, kao i ranije
    wb = load_workbook(dst)
    assert wb.sheetnames == ["Strana 1", "Strana 2"], wb.sheetnames
    assert any("Uvod" == r[0] for r in cells(wb.active))
    print("  običan tekst nije tabela: OK")


def test_rb(pdf: Path):
    tabs = pdf_excel.list_tables(pdf)
    assert [(t["rows"], t["cols"]) for t in tabs] == [(4, 4)], tabs
    assert tabs[0]["preview"][3] == ["3.", "Đorđe", "Ilić", "Niš"], tabs[0]["preview"]
    print("  tabela sa kolonom „Rb.“: OK")


def test_word():
    """Pravi PDF iz Worda (Office COM): linije, tabela bez okvira, tabulatori i
    dugačka tabela sa ponovljenim zaglavljem. Samo uz KF_WORD=1."""
    import converter as cv

    pdf = WORK / "word.pdf"
    par = ("Ovaj izveštaj prikazuje rezultate poslovanja za prethodni period. Prodaja je rasla u većini "
           "regiona, a troškovi su ostali u okviru plana. Posebno je značajan rast u segmentu malih preduzeća.")
    with cv.OfficeSession() as s:
        word = s.app("Word")
        doc = cv.retry(lambda: word.Documents.Add())
        try:
            def para(txt, bold=False, size=11, align=3):
                doc.Content.InsertParagraphAfter()
                r = doc.Paragraphs.Last.Range
                r.Text, r.Font.Bold, r.Font.Size = txt, bold, size
                r.ParagraphFormat.Alignment = align

            def table(rows, borders=True, repeat=False):
                doc.Content.InsertParagraphAfter()
                tb = doc.Tables.Add(doc.Paragraphs.Last.Range, len(rows), len(rows[0]))
                tb.Borders.Enable = borders
                for i, row in enumerate(rows):
                    for j, v in enumerate(row):
                        tb.Cell(i + 1, j + 1).Range.Text = v
                tb.Rows(1).Range.Font.Bold = True
                tb.Rows(1).HeadingFormat = repeat

            para("Izveštaj o prodaji", bold=True, size=16, align=0)
            para(par)
            table([HEAD] + BODY)
            para(par)
            table([["Region", "Q1", "Q2", "Q3"], ["Beograd", "1.200", "1.350,50", "1.500"],
                   ["Novi Sad", "800", "950,25", "990"], ["Niš", "640", "700,00", "720"]], borders=False)
            para(par)
            for line in ["Mesec\tPrihod\tRashod", "Januar\t10.500,00\t8.200,00",
                         "Februar\t11.200,00\t8.900,00", "Mart\t12.000,00\t9.100,00"]:
                para(line, align=0)
                tabs_ = doc.Paragraphs.Last.Format.TabStops
                tabs_.ClearAll()
                tabs_.Add(200, 2)  # 2 = wdAlignTabRight
                tabs_.Add(320, 2)
            para(par)
            table([["Rb", "Naziv", "Količina", "Iznos"]]
                  + [[str(i), f"Stavka {i}", str(i * 2), f"{i},50"] for i in range(1, 81)], repeat=True)
            para(par)
            doc.ExportAsFixedFormat(OutputFileName=str(pdf), ExportFormat=17, OpenAfterExport=False)
        finally:
            doc.Close(SaveChanges=0)

    tabs = pdf_excel.list_tables(pdf)
    got = [(t["kind"], t["rows"], t["cols"]) for t in tabs]
    assert got == [("lines", 5, 4), ("text", 4, 4), ("text", 4, 3), ("lines", 81, 4)], got
    assert len(tabs[3]["pages"]) >= 2, tabs[3]["pages"]
    dst = WORK / "word.xlsx"
    pdf_excel.export(pdf, dst)
    wb = load_workbook(dst)
    v = cells(wb.worksheets[3])
    assert v[0] == ["Rb", "Naziv", "Količina", "Iznos"] and v[80] == [80, "Stavka 80", 160, 80.5], v[80]
    print("  PDF iz Worda: OK")


def test_mixed(pdf: Path):
    tabs = pdf_excel.list_tables(pdf)
    assert [(t["pages"], t["cols"]) for t in tabs] == [([1], 4), ([2], 3)], tabs

    dst = WORK / "mixed_sheets.xlsx"
    pdf_excel.export(pdf, dst)
    assert load_workbook(dst).sheetnames == ["Strana 1 - T1", "Strana 2 - T1"]

    dst = WORK / "mixed_one.xlsx"
    pdf_excel.export(pdf, dst, one_sheet=True)
    wb = load_workbook(dst)
    assert wb.sheetnames == ["Tabele"], wb.sheetnames
    ws = wb.active
    v = cells(ws)
    assert v[0][0] == "Tabela 1 — strana 1" and ws["A1"].font.bold
    assert v[1] == HEAD and ws["A2"].fill.fgColor.rgb.endswith("2F5597")
    assert all(c is None for c in v[6]), "nema praznog reda između tabela"
    assert v[7][0] == "Tabela 2 — strana 2", v[7]
    assert v[8] == ["Grad", "Stanovnika", "Površina", None]
    assert v[9][:3] == ["Beograd", 1681405.0, 3234.96], v[9]
    assert ws.column_dimensions["A"].width < 30, "naslov ne sme da širi kolonu"

    dst = WORK / "mixed_sel.xlsx"
    pdf_excel.export(pdf, dst, selected=[1])
    wb = load_workbook(dst)
    assert wb.sheetnames == ["Strana 2 - T1"], wb.sheetnames

    try:
        pdf_excel.export(pdf, WORK / "nista.xlsx", selected=[])
        raise AssertionError("prazan izbor mora da javi grešku")
    except ConversionError:
        pass
    print("  jedan list, izbor tabela: OK")


def test_compat(pdf: Path):
    """Stari ulaz converter.pdf_to_excel(src, dst, progress) i ceo convert()."""
    import converter

    seen = []
    dst = WORK / "compat.xlsx"
    pdf_excel._cache.clear()
    pdf_excel.pdf_to_excel(pdf, dst, progress=lambda d, n: seen.append((d, n)))
    assert seen == [(1, 2), (2, 2)], seen
    assert len(load_workbook(dst).sheetnames) == 2

    bad = WORK / "los.pdf"
    bad.write_bytes(b"ovo nije pdf")
    try:
        pdf_excel.export(bad, WORK / "los.xlsx")
        raise AssertionError("pokvaren PDF mora da javi grešku")
    except ConversionError:
        pass
    assert not (WORK / "los.xlsx").exists()

    # Ceo convert(): converter.pdf_to_excel je posle integracije omotač oko pdf_excel.export
    out = converter.convert(None, pdf, converter.EXCEL, WORK / "out")
    assert out.exists() and out.suffix == ".xlsx"
    out = converter.convert(None, pdf, converter.EXCEL, WORK / "out", excel_one_sheet=True)
    assert load_workbook(out).sheetnames == [pdf_excel.t("Tabele")], load_workbook(out).sheetnames
    print("  kompatibilnost sa converter.convert: OK")


def test_picker(pdf: Path):
    import tkinter as tk

    import table_picker
    import ui_common

    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    tabs = pdf_excel.list_tables(pdf)

    dlg = table_picker.TablePicker(root, tabs, title="mixed.pdf", one_sheet=False)
    root.update()
    assert len(dlg.vars) == 2 and all(v.get() for v in dlg.vars)
    checks = [w for w in _walk(dlg.top) if isinstance(w, table_picker._Check)]
    assert len(checks) == 3, checks  # dve tabele + „jedan list“
    next(c for c in checks if c.var is dlg.vars[0]).toggle()
    assert dlg.vars[0].get() is False
    assert dlg.count.cget("text") == "Izabrano: 1 od 2"
    assert dlg.btn_ok.enabled
    dlg.one_sheet.set(True)
    dlg._ok()
    assert dlg.result == ([1], True), dlg.result

    dlg = table_picker.TablePicker(root, tabs, title="mixed.pdf")
    root.update()
    dlg._set_all(False)
    assert not dlg.btn_ok.enabled, "bez izbora dugme mora biti isključeno"
    dlg._ok()
    assert dlg.result is None
    dlg._set_all(True)
    dlg._cancel()
    assert dlg.result is None

    # pick_tables sa jednom tabelom ne pita ništa
    assert table_picker.pick_tables(root, tabs[:1]) == ([0], False)
    assert table_picker.pick_tables(root, []) == ([], False)

    if os.environ.get("KF_SLIKA"):  # ručna provera izgleda: slika samo prozora dijaloga
        _snapshot(root, tabs, Path(os.environ["KF_SLIKA"]))
    root.destroy()
    print("  dijalog za izbor tabela: OK")


def _walk(w):
    for c in w.winfo_children():
        yield c
        yield from _walk(c)


def _snapshot(root, tabs, out: Path):
    from PIL import ImageGrab

    import table_picker

    many = [dict(tb, index=i) for i, tb in enumerate(tabs * 3)]
    dlg = table_picker.TablePicker(root, many, title="primer.pdf")
    dlg.vars[1].set(False)
    dlg._sync()
    dlg.top.deiconify()
    dlg.top.lift()
    dlg.top.attributes("-topmost", True)
    for _ in range(20):
        root.update()
        dlg.top.after(30)
    x, y = dlg.top.winfo_rootx(), dlg.top.winfo_rooty()
    w, h = dlg.top.winfo_width(), dlg.top.winfo_height()
    ImageGrab.grab(bbox=(x, y, x + w, y + h)).save(out)
    dlg._cancel()


def main():
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    shutil.rmtree(WORK, ignore_errors=True)
    try:
        pdfs = make_pdfs()
        test_lines(pdfs["lines"])
        test_text(pdfs["text"])
        test_two_pages(pdfs["two_lines"], "lines", 51)
        test_two_pages(pdfs["two_text"], "text", 71)
        test_prose(pdfs["prose"])
        test_rb(pdfs["rb"])
        test_mixed(pdfs["mixed"])
        test_compat(pdfs["mixed"])
        test_picker(pdfs["mixed"])
        if os.environ.get("KF_WORD") == "1":
            test_word()
        else:
            print("  PDF iz Worda: preskočeno (pokreni sa KF_WORD=1)")
    finally:
        shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
