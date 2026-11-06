"""Struktura skenirane strane: raspored, tabele (sa ivicama i bez njih), formule, Word iz skena.

    py -I -X utf8 konverter\\tests\\test_struktura.py            # bez Office-a: analiza + delovi
    set KF_OFFICE=1 & py -I -X utf8 konverter\\tests\\test_struktura.py   # + Word/Excel/PowerPoint od kraja do kraja

Bez modela strukture (konverter\\modeli) test se preskače uz poruku.
"""

from __future__ import annotations

import io
import os
import random
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import pymupdf  # noqa: E402
from PIL import Image, ImageFilter  # noqa: E402

import doc_structure  # noqa: E402
import ocr_models  # noqa: E402

TMP = Path(tempfile.gettempdir()) / "kf_test_struktura"
OFFICE = os.environ.get("KF_OFFICE") == "1"
FONT = r"C:\Windows\Fonts\arial.ttf"
BOLD = r"C:\Windows\Fonts\arialbd.ttf"

BORDERED = [["Artikal", "Količina", "Cena (RSD)", "Ukupno"],
            ["Jabuke", "12", "1.234,50", "14.814,00"],
            ["Kruške", "7", "99,90", "699,30"],
            ["Šljive", "25", "310,00", "7.750,00"],
            ["Ukupno", "", "", "23.263,30"]]
PLAIN = [["Grad", "Stanovnika", "Površina km²"],
         ["Beograd", "1.681.405", "3.234"],
         ["Novi Sad", "368.967", "699"],
         ["Niš", "260.237", "597"]]
EQS = ["x=(-b±√(b^2-4ac))/(2a)", "∑_(i=1)^n▒i=(n(n+1))/2", "∫_0^1▒x^2 dx=1/3", "E=mc^2"]
LATEX = [r"x=\frac{-b\pm\sqrt{b^{2}-4ac}}{2a}", r"\sum_{i=1}^{n}i=\frac{n(n+1)}{2}",
         r"\int_{0}^{1}x^{2}dx=\frac{1}{3}", r"E=mc^{2}"]


def norm(s) -> str:
    s = re.sub(r"\s+", " ", str(s or "").replace("\u00a0", " ")).strip()
    t = s.replace(".", "").replace(",", ".") if re.fullmatch(r"[\d.]+(,\d+)?", s) else s
    try:
        return repr(float(t))
    except ValueError:
        return s


def cells_ok(found: list[list[str]], want: list[list[str]]) -> float:
    ok = sum(1 for i, row in enumerate(want) for j, v in enumerate(row)
             if i < len(found) and j < len(found[i]) and norm(found[i][j]) == norm(v))
    return ok / sum(len(r) for r in want)


def best(tables, want) -> float:
    return max((cells_ok(t, want) for t in tables), default=0.0)


# ---------------------------------------------------------------------- sken

def drawn_pdf(path: Path) -> Path:
    """Dokument bez Office-a: naslov, pasus, tabela sa ivicama, tabela bez ivica."""
    doc = pymupdf.open()
    pg = doc.new_page()
    pg.insert_text((72, 80), "Izveštaj o prodaji", fontsize=18, fontname="B", fontfile=BOLD)
    pg.insert_text((72, 110), "Tabela 1 prikazuje prodaju voća u prvom kvartalu, sa cenama u dinarima.",
                   fontsize=11, fontname="F", fontfile=FONT)
    x = [72, 190, 290, 410, 530]
    y0, rh = 130, 26
    for i, row in enumerate(BORDERED):
        for j, v in enumerate(row):
            pg.draw_rect(pymupdf.Rect(x[j], y0 + i * rh, x[j + 1], y0 + (i + 1) * rh), color=(0, 0, 0), width=0.8)
            if v:
                pg.insert_text((x[j] + 5, y0 + i * rh + 17), v, fontsize=11, fontname="B" if i == 0 else "F",
                               fontfile=BOLD if i == 0 else FONT)
    pg.insert_text((72, 300), "Tabela 2 nema ivice; kolone su poravnate.", fontsize=11, fontname="F", fontfile=FONT)
    for i, row in enumerate(PLAIN):
        for j, v in enumerate(row):
            pg.insert_text((72 + j * 150, 335 + i * 26), v, fontsize=11, fontname="B" if i == 0 else "F",
                           fontfile=BOLD if i == 0 else FONT)
    pg.insert_text((72, 470), "Kraj dokumenta.", fontsize=11, fontname="F", fontfile=FONT)
    doc.save(str(path))
    return path


def word_pdf(path: Path) -> Path:
    """Isti sadržaj iz Word-a, sa pravim jednačinama (OMML) — kao make_src u ručnoj proveri."""
    import pythoncom
    import win32com.client as wc

    pythoncom.CoInitialize()
    w = wc.DispatchEx("Word.Application")
    w.Visible, w.DisplayAlerts = False, 0
    try:
        doc = w.Documents.Add()
        doc.Content.Font.Name, doc.Content.Font.Size = "Calibri", 12

        def para(text, bold=False, size=12):
            doc.Content.InsertParagraphAfter()
            rng = doc.Paragraphs(doc.Paragraphs.Count).Range
            rng.Text, rng.Font.Bold, rng.Font.Size = text, bold, size
            return rng

        doc.Paragraphs(1).Range.Text = "Izveštaj o prodaji i formule"
        doc.Paragraphs(1).Range.Font.Bold, doc.Paragraphs(1).Range.Font.Size = True, 18
        para("Tabela 1 prikazuje prodaju voća u prvom kvartalu, sa cenama u dinarima.")

        def table(data, borders):
            doc.Content.InsertParagraphAfter()
            rng = doc.Paragraphs(doc.Paragraphs.Count).Range
            t = doc.Tables.Add(rng, len(data), len(data[0]))
            t.Borders.Enable = 1 if borders else 0
            for i, row in enumerate(data):
                for j, v in enumerate(row):
                    t.Cell(i + 1, j + 1).Range.Text = v
                    if i == 0:
                        t.Cell(i + 1, j + 1).Range.Font.Bold = True

        table(BORDERED, True)
        para("Tabela 2 nema ivice; kolone su poravnate.")
        table(PLAIN, False)
        para("Jednačine:", bold=True)
        for e in EQS:
            m = doc.OMaths.Add(para(e))
            m.OMaths(1).BuildUp()
        para("Kraj dokumenta.")
        doc.ExportAsFixedFormat(str(path), 17)
        doc.Close(0)
    finally:
        w.Quit()
    return path


def scan(src: Path, dst: Path, angle=0.8) -> Path:
    """300 dpi sken: blago okrenut, zamućen, sa šumom, JPEG."""
    s = pymupdf.open(str(src))
    out = pymupdf.open()
    rnd = random.Random(3)
    for p in s:
        pix = p.get_pixmap(dpi=300, colorspace=pymupdf.csGRAY)
        img = Image.frombytes("L", (pix.width, pix.height), pix.samples)
        img = img.rotate(angle, resample=Image.BICUBIC, fillcolor=255).filter(ImageFilter.GaussianBlur(0.7))
        px = img.load()
        for _ in range(img.width * img.height // 60):
            x, y = rnd.randrange(img.width), rnd.randrange(img.height)
            px[x, y] = max(0, min(255, px[x, y] + rnd.randint(-70, 70)))
        buf = io.BytesIO()
        img.convert("RGB").save(buf, "JPEG", quality=75)
        pg = out.new_page(width=p.rect.width, height=p.rect.height)
        pg.insert_image(pg.rect, stream=buf.getvalue())
    out.save(str(dst))
    return dst


# ---------------------------------------------------------------------- testovi

def test_parts():
    """Delovi bez modela: HTML ćelije sa rasponima, LaTeX, pasusi i rastavljene reči."""
    cells = doc_structure._parse_cells(["<tr>", "<td", ' colspan="2"', ">", "</td>", "<td></td>", "</tr>",
                                        "<tr>", "<td></td>", "<td></td>", "<td></td>", "</tr>"])
    assert [(c.row, c.col, c.colspan) for c in cells] == [(0, 0, 2), (0, 2, 1), (1, 0, 1), (1, 1, 1), (1, 2, 1)]
    cells = doc_structure._parse_cells(["<tr>", "<td", ' rowspan="2"', ">", "</td>", "<td></td>", "</tr>",
                                        "<tr>", "<td></td>", "</tr>"])
    assert [(c.row, c.col) for c in cells] == [(0, 0), (0, 1), (1, 1)], cells
    assert doc_structure._tidy_latex(r"x = \frac { - b } { 2 a }") == r"x=\frac{-b}{2a}"
    assert doc_structure._tidy_latex(r"\alpha x + \sin \theta") == r"\alpha x+\sin\theta"
    assert doc_structure._balanced(r"\frac{a}{b}") and not doc_structure._balanced(r"\frac{a}{b")

    import scan_docx

    def ln(words, y, x0=72):
        out, x = [], x0
        for t in words.split():
            out.append({"t": t, "b": (x, y, x + 6 * len(t), y + 10)})
            x += 6 * len(t) + 4
        return {"size": 11, "words": out}

    b = {"bbox": (72, 100, 500, 200)}
    lines = [ln("Ovo je duga rečenica koja ide do kraja reda i nastav-", 100), ln("lja se ovde.", 114),
             ln("Novi pasus počinje ovde i ide dalje do samog kraja reda sa tekstom.", 128)]
    paras = scan_docx._split_paragraphs(lines, b)
    assert len(paras) == 2, len(paras)
    text = " ".join(w["t"] for w in scan_docx._join(paras[0]))
    assert "nastavlja se ovde." in text, text
    if scan_docx._xsl_path():
        for latex in LATEX:
            el = scan_docx.omml(latex)
            assert el is not None and el.tag.endswith("oMath"), latex
    print("  delovi (ćelije, LaTeX, pasusi, jednačine): OK")


def test_analyze():
    """Sken bez Office-a: obe tabele tačne do ćelije."""
    import ocr_engine

    src = scan(drawn_pdf(TMP / "crtez.pdf"), TMP / "crtez_sken.pdf")
    pix = pymupdf.open(str(src))[0].get_pixmap(dpi=300)
    rgb = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    eng = ocr_engine.Engine()
    lines, angle = eng.recognize(rgb.convert("L"))
    rgb = rgb.rotate(angle, resample=Image.BICUBIC, fillcolor=(255, 255, 255))
    lines, _ = eng.recognize(rgb.convert("L"))
    blocks = doc_structure.analyzer().analyze(rgb, lines)
    tables = [b.table for b in blocks if b.table is not None]
    grids = [t.grid() for t in tables]
    wired = [t.wired for t in tables]
    a, b = best(grids, BORDERED), best(grids, PLAIN)
    assert a >= 0.95 and b >= 0.95, (a, b, grids)
    assert True in wired and False in wired, wired
    kinds = [bl.kind for bl in blocks]
    assert kinds.count("table") == 2 and ("heading" in kinds or "title" in kinds), kinds
    print(f"  analiza skena: tabela sa ivicama {100 * a:.0f} %, bez ivica {100 * b:.0f} %")


def test_office():
    """Word/Excel/PowerPoint iz skena sa tabelama i jednačinama (kao u aplikaciji)."""
    import docx
    import openpyxl
    from pptx import Presentation

    import converter as cv

    src = scan(word_pdf(TMP / "izvor.pdf"), TMP / "sken.pdf")
    out = TMP / "izlaz"
    out.mkdir(exist_ok=True)
    with cv.OfficeSession() as s:
        d = cv.convert(s, src, "docx", out_dir=out)
        x = cv.convert(s, src, "xlsx", out_dir=out)
        p = cv.convert(s, src, "pptx", out_dir=out)
    doc = docx.Document(str(d))
    tabs = [[[c.text for c in r.cells] for r in t.rows] for t in doc.tables]
    xml = zipfile.ZipFile(d).read("word/document.xml").decode("utf-8")
    eqs = xml.count("<m:oMath>") + xml.count("<m:oMath ")
    a, b = best(tabs, BORDERED), best(tabs, PLAIN)
    assert a >= 0.95 and b >= 0.95, ("Word", a, b, tabs)
    if doc_structure.formula_available():
        assert eqs >= 4, ("jednačine u Wordu", eqs)
        for sym in ("<m:f>", "<m:rad>", "<m:nary>", "<m:sSup>"):           # razlomak, koren, suma/integral, stepen
            assert sym in xml, sym
    words = " ".join(par.text for par in doc.paragraphs)
    assert "Izveštaj o prodaji" in words and "Kraj dokumenta." in words, words
    print(f"  Word: tabele {100 * a:.0f} % / {100 * b:.0f} %, jednačina {eqs}")

    wb = openpyxl.load_workbook(str(x))
    def sr(v):                       # broj iz Excela u srpskom zapisu, kao u izvoru („1.234,50“)
        if isinstance(v, (int, float)):
            return format(v, ",.2f").replace(",", "X").replace(".", ",").replace("X", ".")
        return "" if v is None else str(v)

    sheets = [[[sr(c.value) for c in r] for r in ws.iter_rows()] for ws in wb]
    a, b = best(sheets, BORDERED), best(sheets, PLAIN)
    assert a >= 0.95 and b >= 0.95, ("Excel", a, b, sheets)
    assert not any("nema ivice" in " ".join(r) for sh in sheets for r in sh[:1]), "natpis ušao u tabelu"
    print(f"  Excel: tabele {100 * a:.0f} % / {100 * b:.0f} %")

    tabs = [[[c.text for c in r.cells] for r in sh.table.rows]
            for sl in Presentation(str(p)).slides for sh in sl.shapes if sh.has_table]
    a, b = best(tabs, BORDERED), best(tabs, PLAIN)
    assert a >= 0.95 and b >= 0.95, ("PowerPoint", a, b, tabs)
    print(f"  PowerPoint: tabele {100 * a:.0f} % / {100 * b:.0f} %")


def main():
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        test_parts()
        if not doc_structure.available() or not ocr_models.available():
            print("  analiza: preskočeno (nema modela; py -I -X utf8 konverter\\ocr_models.py)")
        else:
            test_analyze()
            if OFFICE:
                test_office()
            else:
                print("  Word/Excel/PowerPoint: preskočeno (KF_OFFICE=1)")
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
