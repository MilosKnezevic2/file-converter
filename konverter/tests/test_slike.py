"""Test za images.py (slike ↔ PDF). Pokretanje: py -I -X utf8 konverter\\tests\\test_slike.py"""

from __future__ import annotations

import io
import os
import random
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import images  # noqa: E402
import pymupdf  # noqa: E402
from converter import ConversionError  # noqa: E402
from PIL import Image  # noqa: E402

TMP = Path(os.environ["TEMP"]) / "kf_slike"


def near(px, rgb, tol=40):
    return all(abs(a - b) <= tol for a, b in zip(px, rgb))


def raises(fn, text=""):
    try:
        fn()
    except ConversionError as e:
        assert text in str(e), (text, str(e))
        return str(e)
    raise AssertionError("očekivana ConversionError")


def page_pixel(page, fx, fy):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(0.5, 0.5), alpha=False)
    return pix.pixel(int(pix.width * fx), int(pix.height * fy))


def make_inputs(d: Path) -> dict[str, Path]:
    f = {}
    # JPEG 400x200 (levo crveno, desno plavo) sa EXIF orijentacijom 6 → uspravna slika, crveno gore
    im = Image.new("RGB", (400, 200), "red")
    im.paste((0, 0, 255), (200, 0, 400, 200))
    ex = Image.Exif()
    ex[0x0112] = 6
    im.save(d / "rot6.jpg", quality=92, exif=ex, dpi=(72, 72))
    f["rot6"] = d / "rot6.jpg"
    # Ogledalna orijentacija (2) mora da se ponovo kodira
    ex2 = Image.Exif()
    ex2[0x0112] = 2
    im.save(d / "mirror.jpg", quality=92, exif=ex2)
    f["mirror"] = d / "mirror.jpg"
    # Velika „fotografija“ (šum) za proveru veličine PDF-a
    rnd = random.Random(1)
    photo = Image.frombytes("RGB", (1600, 1200), bytes(rnd.getrandbits(8) for _ in range(1600 * 1200 * 3)))
    photo = photo.resize((400, 300)).resize((1600, 1200))
    photo.save(d / "foto.jpg", quality=85)
    f["foto"] = d / "foto.jpg"
    # PNG sa providnošću → providni deo beo
    png = Image.new("RGBA", (300, 200), (0, 0, 0, 0))
    png.paste((0, 128, 0, 255), (0, 0, 150, 200))
    png.save(d / "providno.png")
    f["png"] = d / "providno.png"
    Image.new("RGB", (120, 80), (255, 255, 0)).save(d / "slika.bmp")
    f["bmp"] = d / "slika.bmp"
    # Animirani GIF: prvi kadar zelen, drugi crven
    g1, g2 = Image.new("RGB", (100, 100), (0, 200, 0)), Image.new("RGB", (100, 100), (200, 0, 0))
    g1.save(d / "anim.gif", save_all=True, append_images=[g2], duration=100, loop=0)
    f["gif"] = d / "anim.gif"
    # TIFF sa 3 strane
    pages = [Image.new("RGB", (200, 280), c) for c in ((255, 0, 0), (0, 255, 0), (0, 0, 255))]
    pages[0].save(d / "tri.tif", save_all=True, append_images=pages[1:], compression="tiff_deflate")
    f["tif"] = d / "tri.tif"
    Image.new("1", (500, 300), 1).save(d / "faks.tif", compression="group4")
    f["fax"] = d / "faks.tif"
    Image.new("RGB", (160, 90), (0, 0, 255)).save(d / "slika.webp", quality=80)
    f["webp"] = d / "slika.webp"
    Image.new("I;16", (64, 64), 30000).save(d / "16bit.png")
    f["16bit"] = d / "16bit.png"
    Image.new("CMYK", (100, 100), (0, 255, 255, 0)).save(d / "cmyk.jpg")
    f["cmyk"] = d / "cmyk.jpg"
    if images.heif_available():
        Image.new("RGB", (200, 150), (255, 128, 0)).save(d / "telefon.heic", quality=80)
        f["heic"] = d / "telefon.heic"
    (d / "pokvareno.png").write_bytes(b"ovo nije slika")
    f["bad"] = d / "pokvareno.png"
    return f


def test_images_to_pdf(d: Path, f: dict[str, Path]):
    order = ["rot6", "mirror", "foto", "png", "bmp", "gif", "tif", "fax", "webp", "16bit", "cmyk"] + \
            (["heic"] if "heic" in f else [])
    steps = []
    out = images.images_to_pdf([f[k] for k in order], d / "spojeno.pdf", progress=lambda a, b: steps.append((a, b)))
    assert out == [d / "spojeno.pdf"] and out[0].exists()
    assert steps[-1] == (len(order), len(order))
    doc = pymupdf.open(out[0])
    assert doc.page_count == len(order) + 2, doc.page_count  # TIFF ima 3 strane

    # EXIF 6: uspravna strana (200x400 px na 72 dpi), crveno gore, plavo dole; JPEG nije ponovo kodiran
    p0 = doc[0]
    assert abs(p0.rect.width - 200) < 1 and abs(p0.rect.height - 400) < 1, p0.rect
    assert near(page_pixel(p0, 0.5, 0.15), (255, 0, 0)) and near(page_pixel(p0, 0.5, 0.85), (0, 0, 255))
    xref = p0.get_images()[0][0]
    assert doc.xref_get_key(xref, "Filter")[1] == "/DCTDecode"
    assert doc.xref_stream_raw(xref) == f["rot6"].read_bytes()
    # Ogledalo (EXIF 2): crveno je sada desno
    assert near(page_pixel(doc[1], 0.85, 0.5), (255, 0, 0)) and near(page_pixel(doc[1], 0.15, 0.5), (0, 0, 255))
    # Fotografija: isti JPEG, 96 dpi podrazumevano → 1200x900 tačaka
    assert abs(doc[2].rect.width - 1200) < 1
    xref = doc[2].get_images()[0][0]
    assert doc.xref_stream_raw(xref) == f["foto"].read_bytes()
    # Providni PNG: levo zeleno, desno belo
    assert near(page_pixel(doc[3], 0.2, 0.5), (0, 128, 0)) and near(page_pixel(doc[3], 0.8, 0.5), (255, 255, 255), 5)
    assert near(page_pixel(doc[4], 0.5, 0.5), (255, 255, 0))
    assert near(page_pixel(doc[5], 0.5, 0.5), (0, 200, 0))  # GIF: prvi kadar
    for i, c in zip(range(6, 9), ((255, 0, 0), (0, 255, 0), (0, 0, 255))):
        assert near(page_pixel(doc[i], 0.5, 0.5), c), i
    assert near(page_pixel(doc[9], 0.5, 0.5), (255, 255, 255), 5)  # faks
    assert near(page_pixel(doc[10], 0.5, 0.5), (0, 0, 255))        # WebP
    g = page_pixel(doc[11], 0.5, 0.5)
    assert near(g, (117, 117, 117), 3), g                           # 16-bit: 30000/256
    assert near(page_pixel(doc[12], 0.5, 0.5), (255, 0, 0), 60)     # CMYK
    if "heic" in f:
        assert near(page_pixel(doc[13], 0.5, 0.5), (255, 128, 0))
    doc.close()

    # PDF nije mnogo veći od samih slika
    total = sum(f[k].stat().st_size for k in order)
    size = out[0].stat().st_size
    assert size < total * 1.3 + 60_000, (size, total)


def test_page_sizes(d: Path, f: dict[str, Path]):
    out = images.images_to_pdf([f["rot6"], f["foto"]], d / "a4.pdf", page=images.PAGE_A4, margin_mm=10)[0]
    doc = pymupdf.open(out)
    m = 10 * 72 / 25.4
    p0, p1 = doc[0], doc[1]
    assert abs(p0.rect.width - 595.28) < 0.5 and abs(p0.rect.height - 841.89) < 0.5  # uspravna slika
    assert abs(p1.rect.width - 841.89) < 0.5 and abs(p1.rect.height - 595.28) < 0.5  # položena (auto)
    r = p1.get_image_rects(p1.get_images()[0][0])[0]
    assert r.x0 >= m - 0.5 and r.x1 <= p1.rect.width - m + 0.5 and r.y0 >= m - 0.5
    assert abs((r.x0 + r.x1) / 2 - p1.rect.width / 2) < 0.5  # centrirano
    # Mala slika (200x400 tačaka) se ne uvećava
    r0 = p0.get_image_rects(p0.get_images()[0][0])[0]
    assert abs(r0.width - 200) < 1 and abs(r0.height - 400) < 1, r0
    doc.close()

    out = images.images_to_pdf([f["foto"]], d / "letter.pdf", page=images.PAGE_LETTER,
                               orientation=images.ORIENT_PORTRAIT)[0]
    with pymupdf.open(out) as doc:
        assert abs(doc[0].rect.width - 612) < 0.5 and abs(doc[0].rect.height - 792) < 0.5
        r = doc[0].get_image_rects(doc[0].get_images()[0][0])[0]
        assert abs(r.width - 612) < 1 and abs(r.height - 459) < 1, r  # 4:3 uklopljeno po širini

    out = images.images_to_pdf([f["bmp"]], d / "margina.pdf", margin_mm=5)[0]
    with pymupdf.open(out) as doc:
        m = 5 * 72 / 25.4
        assert abs(doc[0].rect.width - (90 + 2 * m)) < 0.5  # 120 px na 96 dpi = 90 tačaka

    raises(lambda: images.images_to_pdf([f["bmp"]], d / "x.pdf", page=images.PAGE_A4, margin_mm=120),
           "Margine")


def test_separate_files(d: Path, f: dict[str, Path]):
    sep = d / "zasebno"
    out = images.images_to_pdf([f["bmp"], f["tif"], f["png"]], sep, one_file=False)
    assert [p.name for p in out] == ["slika.pdf", "tri.pdf", "providno.pdf"], out
    with pymupdf.open(out[1]) as doc:
        assert doc.page_count == 3
    again = images.images_to_pdf([f["bmp"]], sep, one_file=False)
    assert again[0].name == "slika (1).pdf"  # postojeći se ne prepisuje
    assert images.merged_pdf_path([f["bmp"], f["png"]], d).name == "slika (spojeno 2 slike).pdf"
    assert images.merged_stem([f["bmp"]] * 5) == "slika (spojeno 5 slika)"
    assert images.merged_pdf_path([f["bmp"]], d).name == "slika.pdf"


def test_errors(d: Path, f: dict[str, Path]):
    raises(lambda: images.images_to_pdf([f["bmp"], f["bad"]], d / "lose.pdf"), "pokvareno.png")
    assert not (d / "lose.pdf").exists()
    raises(lambda: images.images_to_pdf([], d / "prazno.pdf"), "nijedna")
    heic = d / "x.heic"
    heic.write_bytes(b"")
    saved = images._heif
    images._heif = False  # kao da pillow-heif nije instaliran
    try:
        raises(lambda: images.images_to_pdf([heic], d / "h.pdf"), "pillow-heif")
    finally:
        images._heif = saved


def test_pdf_to_images(d: Path):
    src = d / "izvor.pdf"
    doc = pymupdf.open()
    for i, c in enumerate(((1, 0, 0), (0, 1, 0), (0, 0, 1))):
        pg = doc.new_page(width=595, height=842)
        pg.draw_rect(pg.rect, color=c, fill=c)
    doc.save(src)
    doc.close()

    steps = []
    out = images.pdf_to_images(src, d / "png", progress=lambda a, b: steps.append((a, b)))
    assert [p.name for p in out] == ["izvor_str-001.png", "izvor_str-002.png", "izvor_str-003.png"]
    assert steps[-1] == (3, 3)
    with Image.open(out[1]) as im:
        assert im.format == "PNG" and abs(im.width - 595 * 150 / 72) < 2 and abs(im.height - 842 * 150 / 72) < 2
        assert near(im.getpixel((50, 50)), (0, 255, 0))
        assert round(im.info["dpi"][0]) == 150

    out = images.pdf_to_images(src, d / "jpg", fmt="jpeg", dpi=72, pages=[3, 1, 3])
    assert [p.name for p in out] == ["izvor_str-001.jpg", "izvor_str-003.jpg"]
    with Image.open(out[1]) as im:
        assert im.format == "JPEG" and im.size == (595, 842) and near(im.getpixel((10, 10)), (0, 0, 255))
    again = images.pdf_to_images(src, d / "jpg", fmt="jpg", dpi=72, pages=[1])
    assert again[0].name == "izvor_str-001 (1).jpg"

    raises(lambda: images.pdf_to_images(src, d / "x", pages=[4]), "3 strana")
    assert not (d / "x").exists() or not any((d / "x").iterdir())
    assert images.parse_pages("1-2, 3", 3) == [1, 2, 3] and images.parse_pages(" ", 3) is None
    assert images.parse_pages("3,1", 5) == [1, 3]
    raises(lambda: images.parse_pages("2-9", 3), "3 strana")
    raises(lambda: images.parse_pages("a", 3), "Neispravan")

    # Ogromna strana: rezolucija se smanjuje umesto da potroši svu memoriju
    big = d / "veliko.pdf"
    doc = pymupdf.open()
    doc.new_page(width=14400, height=14400)
    doc.save(big)
    doc.close()
    out = images.pdf_to_images(big, d / "big", fmt="jpg", dpi=300)
    with Image.open(out[0]) as im:
        assert im.width * im.height <= images.MAX_RENDER_PX * 1.01, im.size

    locked = d / "zakljucan.pdf"
    doc = pymupdf.open()
    doc.new_page()
    doc.save(locked, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="tajna", owner_pw="tajna2")
    doc.close()
    raises(lambda: images.pdf_to_images(locked, d / "z"), "lozink")
    raises(lambda: images.pdf_to_images(d / "pokvareno.png", d / "z"), "PDF")


def test_long_path(d: Path, f: dict[str, Path]):
    deep = Path("\\\\?\\" + str(d)) / ("dugacka_fascikla_" + "x" * 60)
    deep = deep / ("još_jedna_fascikla_" + "y" * 60) / ("i_treća_" + "z" * 60) / ("četvrta_" + "w" * 40)
    os.makedirs(deep, exist_ok=True)
    src = deep / "slika.bmp"
    shutil.copyfile(f["bmp"], src)
    plain = Path(str(src)[4:])
    assert len(str(plain)) > 260
    out = images.images_to_pdf([plain], plain.with_suffix(".pdf"))[0]
    assert Path("\\\\?\\" + str(out)).exists()
    imgs = images.pdf_to_images(out, plain.parent)
    assert Path("\\\\?\\" + str(imgs[0])).exists() and imgs[0].name == "slika_str-001.png"


def main():
    shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        f = make_inputs(TMP)
        print("HEIC:", "da" if "heic" in f else "ne (pillow-heif nije instaliran)")
        test_images_to_pdf(TMP, f)
        test_page_sizes(TMP, f)
        test_separate_files(TMP, f)
        test_errors(TMP, f)
        test_pdf_to_images(TMP)
        test_long_path(TMP, f)
    finally:
        shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)
    assert not TMP.exists()
    print("OK")


if __name__ == "__main__":
    main()
