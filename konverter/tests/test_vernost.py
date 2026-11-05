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
    arrow = [r for r in _runs(s4) if "\u27a4" in r.text]
    assert arrow and arrow[0].text.endswith(" "), [r.text for r in _runs(s4)]
    assert "Symbol" in arrow[0].font.name, arrow[0].font.name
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
    if not os.environ.get("KF_KEEP"):
        shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
