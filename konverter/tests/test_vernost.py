"""Vernost izmenjivog PowerPointa za PDF-ove sa Maca (Keynote): uski fontovi koji nisu
instalirani, slike isečene iz jedne velike slike, pozadina iz uzorka (pattern), tačkaste
linije i nabrajanje sa strelicom.

    py -I -X utf8 konverter\\tests\\test_vernost.py      → na kraju „OK“

Ne treba Office: proverava se sam .pptx. Probni fajlovi su u %TEMP%\\kf_vernost.
"""

from __future__ import annotations

import io
import os
import shutil
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import pymupdf  # noqa: E402
from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402

import pdf_pptx  # noqa: E402

WORK = Path(os.environ.get("TEMP", "C:\\Temp")) / "kf_vernost"
FONTS = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"


def _png(w, h, colors) -> bytes:
    """Slika sa četiri obojena kvadranta (kao „sprite“ sa više ikonica)."""
    im = Image.new("RGB", (w, h))
    for i, c in enumerate(colors):
        x, y = (i % 2) * w // 2, (i // 2) * h // 2
        im.paste(c, (x, y, x + w // 2, y + h // 2))
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()


def _build_pdf(path: Path):
    doc = pymupdf.open()

    # 1) uzak font pod imenom koje nije instalirano, podebljan naslov
    page = doc.new_page(width=960, height=540)
    narrow = FONTS / "ARIALNB.TTF"
    if not narrow.exists():
        narrow = FONTS / "arialbd.ttf"
    page.insert_font(fontname="DINCondensedX-Bold", fontfile=str(narrow))
    page.insert_text((40, 80), "EVA-PRINZIP (EINGABE, VERARBEITUNG, AUSGABE)", fontname="DINCondensedX-Bold",
                     fontsize=40)

    # 2) jedna velika slika nacrtana dvaput, svaki put kroz drugi isečak
    page = doc.new_page(width=960, height=540)
    xref = page.insert_image(pymupdf.Rect(0, 0, 10, 10), stream=_png(400, 400, ["red", "green", "blue", "yellow"]))
    name = [img for img in page.get_images() if img[0] == xref][0][7]
    page.clean_contents()
    extra = (f"q 100 340 80 80 re W n 400 0 0 400 100 20 cm /{name} Do Q "
             f"q 600 340 80 80 re W n 400 0 0 400 400 20 cm /{name} Do Q ").encode()
    _append(doc, page, extra)

    # 3) pozadina iz uzorka (pattern) sa slikom, beli pravougaonik preko sredine
    page = doc.new_page(width=960, height=540)
    xref_img = page.insert_image(pymupdf.Rect(0, 0, 10, 10), stream=_png(64, 64, ["orange"] * 4))
    img_name = [img for img in page.get_images() if img[0] == xref_img][0][7]
    page.clean_contents()
    pat = doc.get_new_xref()
    pat_stream = f"q 480 0 0 270 0 0 cm /{img_name} Do Q".encode()
    doc.update_object(pat, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 "
                      "/BBox [0 0 480 270] /XStep 480 /YStep 270 "
                      f"/Resources << /XObject << /{img_name} {xref_img} 0 R >> >> >>")
    doc.update_stream(pat, pat_stream)
    res = doc.xref_get_key(page.xref, "Resources")
    if res[0] == "xref":
        res_xref = int(res[1].split()[0])
        doc.xref_set_key(res_xref, "Pattern", f"<< /P1 {pat} 0 R >>")
    else:
        doc.xref_set_key(page.xref, "Resources/Pattern", f"<< /P1 {pat} 0 R >>")
    _append(doc, page, b"q /Pattern cs /P1 scn 0 0 960 540 re f Q q 1 1 1 rg 0 40 960 460 re f Q ")

    # 4) tačkasta linija (crtica dužine 0, zaobljen kraj) i nabrajanje sa strelicom
    page = doc.new_page(width=960, height=540)
    _append(doc, page, b"q 0.5 0.5 0.5 RG 3 w 1 J [0 9] 0 d 40 460 m 900 460 l S Q ")
    tw = pymupdf.TextWriter(page.rect)
    tw.append((40, 160), "\u27a4", font=pymupdf.Font(fontfile=str(FONTS / "seguisym.ttf")), fontsize=28)
    tw.append((90, 160), "Sie koennen Grammatiken beschreiben.", font=pymupdf.Font("helv"), fontsize=28)
    tw.write_text(page)

    doc.save(str(path))


def _append(doc, page, data: bytes):
    xrefs = page.get_contents()
    if not xrefs:
        xref = doc.get_new_xref()
        doc.update_object(xref, "<<>>")
        doc.update_stream(xref, data)
        page.set_contents(xref)
        return
    old = doc.xref_stream(xrefs[-1])
    doc.update_stream(xrefs[-1], old + b"\n" + data)


def _runs(slide):
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    yield r


def main():
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True)
    src, dst = WORK / "mac.pdf", WORK / "mac.pptx"
    _build_pdf(src)
    pdf_pptx.convert(src, dst)
    prs = Presentation(str(dst))
    s1, s2, s3, s4 = prs.slides

    # 1) uzak naslov: uska zamena, bez slova nagomilanih jedno na drugo
    title = [r for r in _runs(s1) if "EVA" in r.text]
    assert title, "nema naslova"
    for r in title:
        fam = r.font.name
        size = r.font.size.pt
        spc = int(r.font._rPr.get("spc") or 0) / 100
        assert spc >= -pdf_pptx.MAX_TIGHTEN * size - 0.01, (fam, size, spc)
        assert any(w in fam.lower() for w in ("narrow", "cond")), fam
    print("  uzak font -> uska zamena bez sudaranja slova:", title[0].font.name)

    # 2) isečci iz jedne slike: dve male slike, ne dve preko cele strane
    pics = [sh for sh in s2.shapes if sh.shape_type == 13 and sh.width / 12700 > 50]   # bez probne 10x10
    assert len(pics) == 2, len(pics)
    for sh in pics:
        w, h = sh.width / 12700, sh.height / 12700
        assert w < 100 and h < 100, (w, h)
    print("  isečci slike: 2 male slike:", [(round(sh.width / 12700), round(sh.height / 12700)) for sh in pics])

    # 3) uzorak: pozadinska slika preko cele strane, neprovidna na trakama
    pics = [sh for sh in s3.shapes if sh.shape_type == 13]
    assert pics, "pozadina iz uzorka nije preneta"
    bg = max(pics, key=lambda sh: sh.width * sh.height)
    assert bg.width / 12700 > 900 and bg.height / 12700 > 500
    im = Image.open(io.BytesIO(bg.image.blob)).convert("RGBA")
    px = im.getpixel((im.width // 2, 3))
    assert px[3] > 200 and px[0] > 200 and px[2] < 120, px      # narandžasto, ne providno
    print("  pozadina iz uzorka: preneta, gornja traka", px[:3])

    # 4) tačkasta linija kao custDash, strelica pa razmak pa tekst
    dash = [ln for sh in s4.shapes for ln in sh._element.iter(qn("a:custDash"))]
    assert dash, "tačkasta linija nije custDash"
    runs = list(_runs(s4))
    i = next((n for n, r in enumerate(runs) if "\u27a4" in r.text), None)
    assert i is not None and i + 1 < len(runs) and runs[i + 1].text == " ", [r.text for r in runs]
    assert "Symbol" in runs[i].font.name, runs[i].font.name
    print("  tačkasta linija (custDash) i razmak posle strelice: OK")

    # nemački nazivi stilova u registru („Arial Narrow Fett“) -> podebljan Arial Narrow
    f = pdf_pptx._Fonts()
    if "arialnarrow" in f.families:
        assert ("arial narrow", True, False) in f.files, "Arial Narrow podebljan nije prepoznat"
        assert "arialnarrowfett" not in f.families or f.families["arialnarrowfett"] != "Arial Narrow Fett" \
            or ("arial narrow", True, False) in f.files
    print("  stilovi iz registra (i nemački): OK")

    # strana veća od 22 inča (Keynote 1920×1080 pt): Word je ranije odbijao ceo fajl
    import converter as cv

    big = WORK / "velika.pdf"
    doc = pymupdf.open()
    doc.new_page(width=1920, height=1080).insert_text((100, 200), "Velika strana", fontsize=60)
    doc.save(str(big))
    fitted = cv._fit_for_word(big)
    with pymupdf.open(str(fitted)) as d:
        assert max(d[0].rect.width, d[0].rect.height) <= cv.WORD_MAX_PAGE_PT, d[0].rect
    if os.environ.get("KF_WORD"):
        with cv.OfficeSession() as s:
            out = cv.convert(s, big, "docx", out_dir=WORK)
        assert out.exists() and out.stat().st_size > 0
        print("  strana 1920×1080 -> Word: OK")
    else:
        print("  strana 1920×1080 se smanjuje za Word: OK (Word preskočen, KF_WORD=1)")

    _test_original_fonts()
    _test_word()
    _test_quality()
    _test_charts()
    _test_ocr_engine()
    if not os.environ.get("KF_KEEP"):
        shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


def _origins(page) -> dict:
    """Tekst dela reda -> položaj prvog slova koje nije razmak (rawdict; „dict“ ume da da
    početak dela reda na visini indeksa iz istog reda)."""
    out = {}
    for bl in page.get_text("rawdict")["blocks"]:
        for ln in bl.get("lines", []):
            for sp in ln["spans"]:
                ch = [c for c in sp["chars"] if not c["c"].isspace()]
                if ch:
                    out.setdefault("".join(c["c"] for c in sp["chars"]).strip(), ch[0]["origin"])
    return out


# ---------------------------------------------------------------------- originalni fontovi

TEST_FAMILY = "KF Probni Serif"      # ime koje sigurno nije instalirano


def _test_font() -> bytes:
    """Podskup Georgie preimenovan u porodicu koja ne postoji na računaru."""
    from fontTools import subset
    from fontTools.ttLib import TTFont

    src = FONTS / "georgia.ttf"
    tt = TTFont(str(src))
    opts = subset.Options()
    opts.name_IDs = ["*"]
    sub = subset.Subsetter(opts)
    sub.populate(text="ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789 .,:")
    sub.subset(tt)
    for rec in tt["name"].names:
        if rec.nameID in (1, 4, 16):
            rec.string = TEST_FAMILY
        elif rec.nameID == 6:
            rec.string = "KFProbniSerif-Regular"
    buf = io.BytesIO()
    tt.save(buf)
    return buf.getvalue()


def _pdf_with_truetype(path: Path):
    """PDF sa ugrađenim jednostavnim TrueType fontom (kao Keynote/Word): /Subtype /TrueType,
    WinAnsiEncoding, FontFile2. Strana 1: naslov i tekst sa indeksom (V_N)."""
    from fontTools.ttLib import TTFont

    data = _test_font()
    tt = TTFont(io.BytesIO(data))
    upm = tt["head"].unitsPerEm
    cmap = tt.getBestCmap()
    widths = [int(tt["hmtx"][cmap[c]][0] * 1000 / upm) if c in cmap else 0 for c in range(32, 127)]
    doc = pymupdf.open()
    page = doc.new_page(width=960, height=540)
    ff = doc.get_new_xref()
    doc.update_object(ff, f"<< /Length1 {len(data)} >>")
    doc.update_stream(ff, data)
    fd = doc.get_new_xref()
    doc.update_object(fd, f"<< /Type /FontDescriptor /FontName /ABCDEF+KFProbniSerif-Regular /Flags 32 "
                          f"/FontBBox [-200 -250 1200 950] /ItalicAngle 0 /Ascent 900 /Descent -250 "
                          f"/CapHeight 700 /StemV 80 /FontFile2 {ff} 0 R >>")
    fx = doc.get_new_xref()
    doc.update_object(fx, f"<< /Type /Font /Subtype /TrueType /BaseFont /ABCDEF+KFProbniSerif-Regular "
                          f"/FirstChar 32 /LastChar 126 /Widths [{' '.join(map(str, widths))}] "
                          f"/Encoding /WinAnsiEncoding /FontDescriptor {fd} 0 R >>")
    doc.xref_set_key(page.xref, "Resources", f"<< /Font << /F9 {fx} 0 R /F8 << /Type /Font /Subtype /Type1 "
                                              "/BaseFont /Helvetica >> >> >>")
    content = (b"BT /F9 44 Tf 60 440 Td (Originalni font Probe) Tj ET "
               b"BT /F8 30 Tf 60 300 Td (V) Tj ET BT /F8 20 Tf 81 292 Td (N) Tj ET "
               b"BT /F8 30 Tf 100 300 Td (endliche Menge) Tj ET")
    cx = doc.get_new_xref()
    doc.update_object(cx, "<<>>")
    doc.update_stream(cx, content)
    page.set_contents(cx)
    doc.save(str(path))


def _test_original_fonts():
    src = WORK / "font.pdf"
    _pdf_with_truetype(src)

    # 1) font iz PDF-a: pravi TrueType sa Unicode mapom, porodica i stil iz imena
    import pdf_fonts

    with pymupdf.open(str(src)) as d:
        faces = pdf_fonts.collect(d)
    key = ("KF Probni Serif", False, False)
    assert key in faces, list(faces)
    face = faces[key]
    assert face.covers("Originalni font Probe"), "slova iz PDF-a nedostaju u fontu"
    print("  font iz PDF-a:", face.family, len(face.cmap), "znakova")

    # 2) .pptx: font ugrađen (ppt/fonts/*.fntdata + embeddedFontLst), tekst u originalnoj porodici
    dst = WORK / "font.pptx"
    rep = pdf_pptx.convert(src, dst)
    assert rep.get("embedded_fonts") == 1, rep
    with zipfile.ZipFile(dst) as z:
        names = z.namelist()
        pres = z.read("ppt/presentation.xml").decode("utf-8")
        data = z.read(next(n for n in names if n.endswith(".fntdata")))
    assert 'typeface="KF Probni Serif"' in pres and "embeddedFontLst" in pres
    assert data[34:36] == b"\x4c\x50", "fntdata nije EOT (MagicNumber)"
    prs = Presentation(str(dst))
    fams = {r.font.name for r in _runs(prs.slides[0]) if "Originalni" in r.text}
    assert fams == {"KF Probni Serif"}, fams
    print("  .pptx: font ugrađen (EOT), tekst u originalnoj porodici")

    # 3) indeks: pomerena osnovna linija, 1,5× veličina (PowerPoint ga crta na 2/3)
    sub = [r for r in _runs(prs.slides[0]) if r.text.strip() == "N"]
    assert sub and int(sub[0].font._rPr.get("baseline") or 0) < 0, "indeks nije spušten"
    assert abs(sub[0].font.size.pt - 20 * pdf_pptx.SUBSCRIPT_SCALE) < 0.2, sub[0].font.size.pt
    print("  indeks V_N: spušten, veličina", sub[0].font.size.pt)

    # 4) „Verni izgled“: jedna slika strane u pozadini, sav tekst izmenjiv, bez oblika
    dst2 = WORK / "verni.pptx"
    pdf_pptx.convert(WORK / "mac.pdf", dst2, mode=pdf_pptx.MODE_EXACT)
    prs2 = Presentation(str(dst2))
    for slide in prs2.slides:
        pics = [sh for sh in slide.shapes if sh.shape_type == 13]
        autos = [sh for sh in slide.shapes if sh.shape_type in (1, 5)]
        assert len(pics) == 1 and pics[0].width >= prs2.slide_width * 0.99, [sh.shape_type for sh in slide.shapes]
        assert not autos, "u vernom izgledu ne sme biti oblika"
    assert any("Grammatiken" in r.text for r in _runs(prs2.slides[3])), "tekst nije izmenjiv"
    print("  verni izgled: pozadina + izmenjiv tekst")

    # 5) provera kroz PowerPoint: prvi red teksta tačno na mestu iz PDF-a
    if os.environ.get("KF_OFFICE"):
        import converter as cv

        dst3 = WORK / "provera.pptx"
        with cv.OfficeSession() as s:
            rep = pdf_pptx.convert(src, dst3, export_pdf=lambda a, b: cv.ppt_to_pdf(s, Path(a), Path(b)))
            cv.ppt_to_pdf(s, dst3, WORK / "provera.pdf")
        with pymupdf.open(str(src)) as a, pymupdf.open(str(WORK / "provera.pdf")) as b:
            k = b[0].rect.width / a[0].rect.width
            want, got = _origins(a[0]), _origins(b[0])
        for t in ("Originalni font Probe", "endliche Menge"):
            dx = got[t][0] / k - want[t][0]
            dy = got[t][1] / k - want[t][1]
            assert abs(dx) < 1 and abs(dy) < 1, (t, dx, dy)
        print("  provera kroz PowerPoint: tekst na mestu (< 1 pt)")
    else:
        print("  provera kroz PowerPoint: preskočena (KF_OFFICE=1)")


def _test_word():
    """PDF -> Word: maskiranje fontova, verni izgled, automatski izbor, tok teksta sa fontovima."""
    import uuid

    import pdf_docx
    import word_fonts

    # 1) maskiranje .odttf je simetrično (XOR) i menja samo prva 32 bajta
    guid = "{" + str(uuid.uuid4()).upper() + "}"
    data = bytes(range(256)) * 4
    ob = word_fonts._obfuscate(data, guid)
    assert ob[32:] == data[32:] and ob[:32] != data[:32] and word_fonts._obfuscate(ob, guid) == data
    print("  .odttf maskiranje: OK")

    # 2) automatski izbor: vodoravni slajdovi sa krupnim tekstom -> verni izgled
    src = WORK / "font.pdf"
    assert pdf_docx.looks_like_slides(src) is True
    portrait = WORK / "uspravno.pdf"
    d = pymupdf.open()
    for _ in range(2):
        d.new_page(width=595, height=842).insert_text((72, 100), "Obican dokument sa tekstom " * 3, fontsize=10)
    d.save(str(portrait))
    assert pdf_docx.looks_like_slides(portrait) is False
    print("  automatski izbor (slajdovi / dokument): OK")

    # 3) verni izgled: strana iste veličine, pozadina, okviri sa originalnim fontom, font ugrađen
    dst = WORK / "verni.docx"
    rep = pdf_docx.convert(src, dst)
    assert rep["pages"] == 1 and rep["frames"] >= 2, rep
    with zipfile.ZipFile(dst) as z:
        xml = z.read("word/document.xml").decode("utf-8")
        ft = z.read("word/fontTable.xml").decode("utf-8")
        names = z.namelist()
    assert 'w:framePr' in xml and 'behindDoc="1"' in xml and 'w:pgSz w:w="19200" w:h="10800"' in xml
    assert 'w:ascii="KF Probni Serif"' in xml, "tekst nije u originalnom fontu"
    assert 'w:name="KF Probni Serif"' in ft and any(n.endswith(".odttf") for n in names)
    assert "Originalni font Probe" in xml
    print("  Word verni izgled: strana, pozadina, okviri, ugrađen font")

    if not os.environ.get("KF_WORD"):
        print("  Word kroz Office: preskočeno (KF_WORD=1)")
        return
    import converter as cv

    # 4) kroz Word: verni izgled sa proverom položaja i tok teksta sa vraćenim fontom
    with cv.OfficeSession() as s:
        dst2 = WORK / "verni2.docx"
        pdf_docx.convert(src, dst2, export_pdf=lambda a, b: cv.word_to_pdf(s, Path(a), Path(b)))
        cv.word_to_pdf(s, dst2, WORK / "verni2.pdf")
        flow = cv.convert(s, src, "docx", out_dir=WORK, word_mode=cv.WORD_FLOW)
        cv.word_to_pdf(s, flow, WORK / "tok.pdf")
    with pymupdf.open(str(src)) as a, pymupdf.open(str(WORK / "verni2.pdf")) as b:
        want, got = _origins(a[0]), _origins(b[0])
        k = b[0].rect.width / a[0].rect.width
    for t in ("Originalni font Probe", "endliche Menge"):
        dx, dy = got[t][0] / k - want[t][0], got[t][1] / k - want[t][1]
        assert abs(dx) < 1 and abs(dy) < 1, (t, dx, dy)
    with pymupdf.open(str(WORK / "tok.pdf")) as b:
        fonts = {sp["font"] for bl in b[0].get_text("dict")["blocks"] for ln in bl.get("lines", [])
                 for sp in ln["spans"] if "Originalni" in sp["text"]}
    assert fonts and all(f.startswith("___WRD_EMBED") for f in fonts), fonts
    print("  kroz Word: verni izgled na mestu (< 1 pt), tok teksta u ugrađenom originalnom fontu")


def _test_quality():
    """Kontrola kvaliteta: poređenje, oznake, mapa razlika, Excel bez Office-a, batch događaj."""
    import queue
    import threading
    from dataclasses import dataclass

    import batch_runner
    import converter as cv
    import quality

    src = WORK / "font.pdf"
    # 1) isti PDF sa samim sobom: 100 %, bez napomena; drugi PDF: nedostaje tekst
    rep = quality.compare(src, src, same_layout=True)
    assert rep["score"] == 100 and not quality.flagged(rep), rep
    other = WORK / "drugi.pdf"
    d = pymupdf.open()
    d.new_page(width=960, height=540).insert_text((60, 100), "Sasvim drugi tekst", fontsize=40)
    d.save(str(other))
    bad = quality.compare(src, other, same_layout=True)
    assert bad["score"] < quality.OK and quality.level(bad) == "bad" and quality.flagged(bad), bad
    imgs = quality.diff_images(src, other, 1, width=300)
    assert imgs and imgs[0].size == imgs[2].size
    print("  kontrola: isti 100 %, drugi", bad["score"], "% (označen), mapa razlika: OK")

    # 2) Excel: brojevi iz PDF tabele u ćelijama (bez Office-a)
    tab = WORK / "tabela.pdf"
    d = pymupdf.open()
    pg = d.new_page(width=595, height=842)
    rows = [("Proizvod", "Kolicina", "Cena"), ("Jabuka", "12", "1.234,50"), ("Kruska", "7", "99,90")]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            x0, y0 = 60 + c * 140, 100 + r * 30
            pg.draw_rect(pymupdf.Rect(x0, y0, x0 + 140, y0 + 30), color=(0, 0, 0), width=0.8)
            pg.insert_text((x0 + 6, y0 + 20), val, fontsize=11)
    d.save(str(tab))
    xlsx = cv.convert(None, tab, cv.EXCEL, out_dir=WORK)
    xr = quality.assess(tab, xlsx, cv.EXCEL)
    assert xr and xr["score"] >= 95, xr
    print("  kontrola Excel:", xr["score"], "%")

    # 3) batch_runner šalje („quality“, stavka, izveštaj) pre „done“
    @dataclass
    class It:
        path: Path
        target: str
        pages: str = ""

    ev = queue.Queue()
    out_dir = WORK / "qa"
    out_dir.mkdir(exist_ok=True)
    opts = batch_runner.Options(out_dir=out_dir, quality=True, mode="thread", convert_kwargs={"opts": None})
    batch_runner.run([It(tab, cv.EXCEL)], opts, ev.put, threading.Event())
    kinds = []
    while not ev.empty():
        e = ev.get()
        kinds.append(e[0])
        if e[0] == "quality":
            assert e[2]["score"] >= 95
    assert "quality" in kinds and kinds.index("quality") < kinds.index("done"), kinds
    print("  batch: događaj kontrole pre „done“: OK")


CHARTS = [
    ("BAR_CLUSTERED", ["Beograd", "Novi Sad", "Nis", "Kragujevac"], [("2024", (12, 19, 7, 15)), ("2025", (8, 11, 5, 9))]),
    ("COLUMN_STACKED", ["Q1", "Q2", "Q3", "Q4"], [("A", (4, 6, 3, 5)), ("B", (2, 3, 4, 1)), ("C", (1, 2, 2, 3))]),
    ("LINE_MARKERS", ["Jan", "Feb", "Mar", "Apr", "Maj", "Jun"], [("Temp", (3, 5, 9, 14, 19, 23)),
                                                                 ("Kisa", (40, 35, 45, 50, 60, 55))]),
    ("PIE", ["Word", "Excel", "PowerPoint", "PDF"], [("Udeo", (40, 25, 20, 15))]),
]


def _test_charts():
    """Vodoravni/naslagani/linijski/pita grafikoni i levo poravnat tekst u obliku (PDF iz PowerPoint-a)."""
    if not os.environ.get("KF_OFFICE"):
        print("  grafikoni i tekst u obliku: preskočeno (KF_OFFICE=1)")
        return
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Emu, Pt

    import converter as cv

    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(960 * 12700), Emu(540 * 12700)
    for kind, cats, series in CHARTS:
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        data = CategoryChartData()
        data.categories = cats
        for n, v in series:
            data.add_series(n, v)
        ch = sl.shapes.add_chart(getattr(XL_CHART_TYPE, kind), Emu(60 * 12700), Emu(40 * 12700), Emu(640 * 12700),
                                 Emu(440 * 12700), data).chart
        ch.font.size = Pt(14)
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        if kind == "PIE":
            ch.plots[0].has_data_labels = True
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    box = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(100 * 12700), Emu(100 * 12700), Emu(500 * 12700), Emu(200 * 12700))
    tf = box.text_frame
    tf.text = "Prvi red levo"
    tf.add_paragraph().text = "Drugi, duzi red teksta levo"
    for p in tf.paragraphs:
        p.alignment = PP_ALIGN.LEFT
    src = WORK / "grafikoni.pptx"
    prs.save(str(src))
    with cv.OfficeSession() as s:
        pdf = WORK / "grafikoni.pdf"
        cv.ppt_to_pdf(s, src, pdf)
        out = WORK / "grafikoni_out.pptx"
        pdf_pptx.convert(pdf, out, export_pdf=lambda a, b: cv.ppt_to_pdf(s, Path(a), Path(b)))
    res = Presentation(str(out))
    for (kind, cats, series), slide in zip(CHARTS, res.slides):
        charts = [sh.chart for sh in slide.shapes if sh.has_chart]
        assert charts, f"{kind}: grafikon nije prepoznat"
        c = charts[0]
        assert getattr(XL_CHART_TYPE, kind) == c.chart_type, (kind, c.chart_type)
        assert list(c.plots[0].categories) == cats, (kind, list(c.plots[0].categories))
        got = [list(se.values) for se in c.plots[0].series]
        assert got == [list(map(float, v)) for _, v in series], (kind, got)
        if kind != "PIE":
            assert [se.name for se in c.plots[0].series] == [n for n, _ in series], kind
    shapes = [sh for sh in res.slides[4].shapes if sh.shape_type == 1 and sh.has_text_frame and sh.text_frame.text.strip()]
    assert shapes and "Prvi red levo" in shapes[0].text_frame.text, "levo poravnat tekst nije u obliku"
    assert shapes[0].text_frame.paragraphs[0].alignment == PP_ALIGN.LEFT
    print("  grafikoni (vodoravni, naslagani, linijski, pita) sa tačnim podacima; levo poravnat tekst u obliku: OK")


OCR_LINES = {
    "latinica": [("Đak čita ćirilicu i latinicu: šuma, žaba, Ćuprija, Džep.", "arial.ttf", 34),
                 ("Ugovor br. 2024/118, iznos 1.234,56 RSD (PDV 20 %).", "times.ttf", 34),
                 ("Podebljan naslov poglavlja", "arialbd.ttf", 44),
                 ("Kurziv za naglasak u rečenici", "ariali.ttf", 34)],
    "cirilica": [("Ђак чита ћирилицу: шума, жаба, Ћуприја и љубав.", "arial.ttf", 34),
                 ("Њива, Љубиша, Јована и Ђорђе су у Београду.", "calibri.ttf", 30)],
}


def _scan(lines, degrade):
    """Veštački sken: 300 dpi, a „loš“ je okrenut 2°, upola manji, zamućen i sa šumom."""
    import random

    from PIL import ImageDraw, ImageFilter, ImageFont

    img = Image.new("L", (2480, 300 + 110 * len(lines)), 255)
    d = ImageDraw.Draw(img)
    y = 150
    for text, font, size in lines:
        d.text((150, y), text, font=ImageFont.truetype(str(FONTS / font), int(size * 300 / 72 / 2.6)), fill=0)
        y += 110
    if degrade:
        img = img.rotate(2.0, resample=Image.BICUBIC, fillcolor=255)
        img = img.resize((img.width // 2, img.height // 2), Image.BILINEAR).filter(ImageFilter.GaussianBlur(0.9))
        rnd, px = random.Random(7), img.load()
        for _ in range(img.width * img.height // 25):
            x, yy = rnd.randrange(img.width), rnd.randrange(img.height)
            px[x, yy] = max(0, min(255, px[x, yy] + rnd.randint(-90, 90)))
    return img


def _cer(ref, hyp):
    a, b = ref.replace(" ", ""), hyp.replace(" ", "")
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1] / max(1, len(a))


def _test_ocr_engine():
    """PP-OCR (ocr_engine): latinica i ćirilica na lošem skenu, nagib, razmaci, podebljano/kurziv."""
    import ocr_models

    if not ocr_models.available():
        print("  PP-OCR: preskočeno (nema modela; py -I -X utf8 konverter\\ocr_models.py)")
        return
    import ocr_engine

    eng = ocr_engine.Engine()
    for name, lines in OCR_LINES.items():
        ref = " ".join(t for t, _, _ in lines)
        img = _scan(lines, degrade=True)
        got, angle = eng.recognize(img)
        text = " ".join(w.text for ln in got for w in ln)
        e = _cer(ref, text)
        assert e < 0.02, (name, e, text)
        assert -3.0 < angle < -1.0, angle                      # sken je okrenut 2° ulevo (PIL rotate)
        # ocr.py ispravlja nagib sa img.rotate(angle): posle toga redovi moraju biti vodoravni
        _, rest = eng.recognize(img.rotate(angle, resample=Image.BICUBIC, fillcolor=255))
        assert abs(rest) < 0.4, ("nagib posle ispravke", angle, rest)
        assert len(text.split()) >= 0.9 * len(ref.split()), ("razmaci", text)
        print(f"  PP-OCR {name}, loš sken: greška {100 * e:.1f} %, nagib {angle:+.1f}°")
    img = _scan(OCR_LINES["latinica"], degrade=False)
    got, _ = eng.recognize(img)
    st = ocr_engine.styles(img, got)
    flags = {" ".join(w.text for w in ln)[:9]: s for ln, s in zip(got, st)}
    assert all(b for b, _ in flags["Podebljan"]) and not any(i for _, i in flags["Podebljan"])
    assert all(i for _, i in flags["Kurziv za"]) and not any(b for b, _ in flags["Ugovor br"])
    print("  PP-OCR stil: podebljano i kurziv prepoznati, običan tekst bez oznaka")


if __name__ == "__main__":
    main()
