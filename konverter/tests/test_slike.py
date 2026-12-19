"""Test za images.py (slike ↔ PDF). Pokretanje: py -I -X utf8 konverter\\tests\\test_slike.py"""

from __future__ import annotations

import io
import os
import random
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import converter  # noqa: E402
import images  # noqa: E402
import output_options as oo  # noqa: E402
import paper_layout as pl  # noqa: E402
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

PT_MM = 25.4 / 72


def rect_mm(page_rect_pt):
    return tuple(v * PT_MM for v in page_rect_pt)


def same_rect(a, b, tol=0.1):
    return all(abs(x - y) < tol for x, y in zip(a, b))


def make_tiff(path: Path, pages) -> Path:
    """TIFF sa stranama [(slika, EXIF orijentacija)]; svaka strana ima svoju orijentaciju."""
    from PIL import TiffImagePlugin

    with open(path, "w+b") as fh:
        tf = TiffImagePlugin.AppendingTiffWriter(fh)
        for im, o in pages:
            info = TiffImagePlugin.ImageFileDirectory_v2()
            info[0x0112] = o
            im.save(tf, "TIFF", tiffinfo=info)
            tf.newFrame()
        del tf          # završava fajl dok je još otvoren (kao Pillow-ov save_all)
    return path


def oriented_tiffs(d: Path) -> dict[str, Path]:
    """Sačuvano 300 × 200 (levo crveno, desno plavo): orijentacija 6 -> 200 × 300 crveno gore, 8 -> crveno dole."""
    im = Image.new("RGB", (300, 200), (0, 0, 255))
    im.paste((255, 0, 0), (0, 0, 150, 200))
    return {"t6": make_tiff(d / "o6.tif", [(im, 6)]),
            "t8": make_tiff(d / "o8.tif", [(im, 8)]),
            "mix": make_tiff(d / "mesano.tif", [(im, 6), (im, 1), (im, 8)]),
            "mix1": make_tiff(d / "mesano1.tif", [(im, 1), (im, 6)])}


def png_exif_after_pixels(data: bytes) -> bytes:
    """Isti PNG, ali je eXIf deo premešten iza piksela (pred IEND), kao kod nekih programa."""
    pos, chunks = 8, []
    while pos < len(data):
        n = int.from_bytes(data[pos:pos + 4], "big")
        chunks.append(data[pos:pos + 12 + n])
        pos += 12 + n
    exif = [c for c in chunks if c[4:8] == b"eXIf"]
    rest = [c for c in chunks if c[4:8] != b"eXIf"]
    assert len(exif) == 1 and rest[-1][4:8] == b"IEND"
    return data[:8] + b"".join(rest[:-1] + exif + rest[-1:])


def frame_sizes(path: Path):
    img, data = images._open_image(path)
    try:
        return [(w, h) for _p, w, h, _dpi, _rot in images._frames(img, data)]
    finally:
        img.close()


def test_probe(d: Path, f: dict[str, Path]):
    r = images.probe([f["rot6"]])
    assert len(r) == 1 and (r[0].px_w, r[0].px_h, r[0].frame) == (200, 400, 0) and abs(r[0].dpi - 72) < 1e-6, r
    assert r[0].path == f["rot6"]
    t3 = images.probe([f["tif"]])
    assert [s.frame for s in t3] == [0, 1, 2] and all((s.px_w, s.px_h) == (200, 280) for s in t3)
    assert [(s.frame, s.px_w) for s in images.probe([f["gif"], f["bmp"]])] == [(0, 100), (0, 120)]  # GIF: prvi kadar
    assert images.probe([f["foto"]])[0].dpi == images.DEFAULT_DPI
    assert images.probe([]) == []
    raises(lambda: images.probe([f["foto"], f["bad"]]), "pokvareno.png")
    # PNG: mere bez dekodiranja piksela (Pillow-ov getexif za PNG učita celu sliku); EXIF ispred i iza piksela
    png6 = d / "png6.png"
    ex = Image.Exif()
    ex[0x0112] = 6
    Image.new("RGB", (300, 200), "red").save(png6, exif=ex)
    png6_late = d / "png6_kasno.png"
    png6_late.write_bytes(png_exif_after_pixels(png6.read_bytes()))
    from PIL import PngImagePlugin

    loads = []
    real_load = PngImagePlugin.PngImageFile.load
    PngImagePlugin.PngImageFile.load = lambda self: (loads.append(self), real_load(self))[1]
    try:
        got = [(s.px_w, s.px_h) for s in images.probe([f["png"], png6])]
        assert not loads, "probe ne sme da dekodira PNG"
        got += [(s.px_w, s.px_h) for s in images.probe([png6_late])]
    finally:
        PngImagePlugin.PngImageFile.load = real_load
    assert got == [(300, 200), (200, 300), (200, 300)], got
    assert got[1:] == frame_sizes(png6) + frame_sizes(png6_late)
    # TIFF sa EXIF orijentacijom 5–8: mera je ono što se vidi, po strani, ista kao u PDF-u (_frames)
    tif = oriented_tiffs(d)
    want = {"t6": [(200, 300)], "t8": [(200, 300)], "mix": [(200, 300), (300, 200), (200, 300)],
            "mix1": [(300, 200), (200, 300)]}
    for k, sizes in want.items():
        got = [(s.px_w, s.px_h) for s in images.probe([tif[k]])]
        assert got == sizes == frame_sizes(tif[k]), (k, got, sizes, frame_sizes(tif[k]))


def test_layout_pdf_exact(d: Path, f: dict[str, Path]):
    lay = pl.PaperLayout.create(images.probe([f["foto"], f["bmp"]]), "A4", pl.LANDSCAPE)
    lay.set_width(0, 85)
    lay.set_width(1, 60)
    lay.set_copies(0, 3)
    lay.pack()
    lay.add_page()
    bmp = next(i for i, p in enumerate(lay.placements) if p.picture == 1)
    lay.move_to_page(bmp, 1)
    lay.move(bmp, 20, 30, snap=False)
    foto = [i for i, p in enumerate(lay.placements) if p.picture == 0]
    lay.move(foto[2], 120, 40, snap=False)
    steps = []
    out = images.layout_to_pdf(lay, d / "raspored.pdf", progress=lambda a, b: steps.append((a, b)), title="Naslov")
    assert out == d / "raspored.pdf" and out.exists()
    assert steps[-1] == (4, 4) and len(steps) == 4, steps
    doc = pymupdf.open(out)
    assert doc.page_count == 2 and doc.metadata["title"] == "Naslov"
    for pg in doc:
        assert abs(pg.rect.width - 841.89) < 0.01 and abs(pg.rect.height - 595.28) < 0.01, pg.rect
    for n, pg in enumerate(doc):
        want = [lay.rect(i) for i, p in enumerate(lay.placements) if p.page == n]
        got = [rect_mm(info["bbox"]) for info in pg.get_image_info(xrefs=True)]
        assert len(got) == len(want) == (3 if n == 0 else 1), (n, len(got), len(want))
        for w in want:
            assert any(same_rect(w, g) for g in got), (n, w, got)
    xrefs = {info["xref"] for info in doc[0].get_image_info(xrefs=True)}
    assert len(xrefs) == 1, xrefs                       # foto je ubačena jednom
    x = xrefs.pop()
    assert doc.xref_get_key(x, "Filter")[1] == "/DCTDecode"
    assert doc.xref_stream_raw(x) == f["foto"].read_bytes()
    assert sum(1 for i in range(1, doc.xref_length()) if doc.xref_get_key(i, "Subtype")[1] == "/Image") == 2
    doc.close()

    # Letter uspravno, jedna slika: tačna strana
    lay = pl.PaperLayout.create(images.probe([f["bmp"]]), "Letter", pl.PORTRAIT)
    out = images.layout_to_pdf(lay, d / "letter.pdf")
    with pymupdf.open(out) as doc:
        assert abs(doc[0].rect.width - 612) < 0.1 and abs(doc[0].rect.height - 792) < 0.1, doc[0].rect
    raises(lambda: images.layout_to_pdf(pl.PaperLayout(), d / "prazno.pdf"), "")
    assert not (d / "prazno.pdf").exists()


def sample(page, rect, fx, fy):
    """Boja piksela na (fx, fy) razmera pravougaonika slike (u mm)."""
    pix = page.get_pixmap(alpha=False)
    x = (rect[0] + (rect[2] - rect[0]) * fx) / PT_MM
    y = (rect[1] + (rect[3] - rect[1]) * fy) / PT_MM
    return pix.pixel(int(x), int(y))


def test_layout_pdf_orientation(d: Path, f: dict[str, Path]):
    RED, BLUE, GREEN = (255, 0, 0), (0, 0, 255), (0, 255, 0)
    # rot6 (crveno gore, plavo dole posle EXIF-a) četiri puta: 0, 90, 180, 270 u smeru kazaljke (isti xref)
    lay = pl.PaperLayout.create(images.probe([f["rot6"]] * 4), "A4", pl.LANDSCAPE)
    for i in range(4):
        lay.set_width(i, 30)
        for _ in range(i):
            lay.turn(i)
    lay.pack()
    out = images.layout_to_pdf(lay, d / "okret.pdf")
    with pymupdf.open(out) as doc:
        assert doc.page_count == 1
        pg = doc[0]
        assert len({info["xref"] for info in pg.get_image_info(xrefs=True)}) == 1
        for i in range(4):
            r = lay.rect(i)
            up, right, down, left = (sample(pg, r, .5, .1), sample(pg, r, .9, .5), sample(pg, r, .5, .9),
                                     sample(pg, r, .1, .5))
            red_at = {0: up, 90: right, 180: down, 270: left}[lay.pictures[i].turned]
            blue_at = {0: down, 90: left, 180: up, 270: right}[lay.pictures[i].turned]
            assert near(red_at, RED) and near(blue_at, BLUE), (i, lay.pictures[i].turned, up, right, down, left)

    # obična položena slika (levo zeleno, desno crveno) okrenuta 90: levi deo ide gore
    wide = Image.new("RGB", (300, 150), "red")
    wide.paste((0, 255, 0), (0, 0, 150, 150))
    wide.save(d / "siroka.png")
    lay = pl.PaperLayout.create(images.probe([d / "siroka.png"]), "A4", pl.PORTRAIT)
    lay.set_width(0, 80)
    lay.turn(0)
    out = images.layout_to_pdf(lay, d / "siroka.pdf")
    with pymupdf.open(out) as doc:
        r = lay.rect(0)
        assert r[3] - r[1] > r[2] - r[0]
        assert near(sample(doc[0], r, .5, .2), GREEN) and near(sample(doc[0], r, .5, .8), RED)

    # TIFF: svaka strana je zasebna slika; strana 2 je plava
    lay = pl.PaperLayout.create(images.probe([f["tif"]]), "A4", pl.PORTRAIT)
    for i in range(3):
        lay.set_width(i, 40)
    lay.pack()
    out = images.layout_to_pdf(lay, d / "tif.pdf")
    with pymupdf.open(out) as doc:
        for i, c in enumerate(((255, 0, 0), (0, 255, 0), BLUE)):
            assert near(sample(doc[lay.placements[i].page], lay.rect(i), .5, .5), c), i

    # TIFF sa EXIF orijentacijom 6 i 8 (jedna strana i mešano po stranama): odnos stranica i smer kao na ekranu
    tif = oriented_tiffs(d)
    lay = pl.PaperLayout.create(images.probe([tif["t6"], tif["t8"], tif["mix"]]), "A4", pl.PORTRAIT)
    for i in range(len(lay.pictures)):
        lay.set_width(i, 40)
    lay.pack()
    out = images.layout_to_pdf(lay, d / "tif_okret.pdf")
    red_top = [True, False, True, None, False]           # t6, t8, mix 6/1/8; mix strana 2 (1) je položena
    with pymupdf.open(out) as doc:
        assert doc.page_count == lay.used_page_count()
        for i, pl_ in enumerate(lay.placements):
            r = lay.rect(i)
            w, h = r[2] - r[0], r[3] - r[1]
            want_ratio = 300 / 200 if red_top[i] is not None else 200 / 300
            assert abs(h / w - want_ratio) < 1e-6, (i, w, h)
            got = [rect_mm(info["bbox"]) for info in doc[pl_.page].get_image_info()]
            assert any(same_rect(r, g) for g in got), (i, r, got)
            box = next(g for g in got if same_rect(r, g))
            pix_ratio = (box[3] - box[1]) / (box[2] - box[0])
            assert abs(pix_ratio - want_ratio) < 0.01, (i, pix_ratio)
            pg = doc[pl_.page]
            if red_top[i] is None:                          # bez okretanja: levo crveno, desno plavo
                assert near(sample(pg, r, .2, .5), RED) and near(sample(pg, r, .8, .5), BLUE), i
            else:
                top, bottom = sample(pg, r, .5, .2), sample(pg, r, .5, .8)
                assert near(top, RED if red_top[i] else BLUE) and near(bottom, BLUE if red_top[i] else RED), \
                    (i, top, bottom)

    # prazna strana u sredini se upisuje, prazna na kraju ne
    lay = pl.PaperLayout.create(images.probe([f["bmp"]]), "A4", pl.PORTRAIT)
    lay.add_page()
    lay.add_page()
    lay.add_page()
    lay.move_to_page(0, 2)
    assert lay.page_count == 4
    out = images.layout_to_pdf(lay, d / "prazne.pdf")
    with pymupdf.open(out) as doc:
        assert doc.page_count == 3 and not doc[0].get_image_info() and not doc[1].get_image_info()
        assert len(doc[2].get_image_info()) == 1


def test_merge_with_layout(d: Path, f: dict[str, Path]):
    lay = pl.PaperLayout.create(images.probe([f["foto"], f["bmp"]]), "A4", pl.PORTRAIT)
    lay.set_width(0, 90)
    lay.set_width(1, 50)
    lay.pack()
    out = converter.merge_images([f["foto"], f["bmp"]], d / "izlaz", image_opts={"layout": lay})
    assert out.name == "foto (spojeno 2 slike).pdf" and out.parent == d / "izlaz", out
    with pymupdf.open(out) as doc:
        assert doc.page_count == 1 and abs(doc[0].rect.width - 595.28) < 0.01
        got = [rect_mm(i["bbox"]) for i in doc[0].get_image_info()]
        for i in range(2):
            assert any(same_rect(lay.rect(i), g) for g in got), (i, got)
    out2 = converter.merge_images([f["foto"], f["bmp"]], d / "izlaz", image_opts={"layout": lay},
                                  opts=oo.OutputOptions(name_template="{ime}_r"))
    assert out2.name == "foto (spojeno 2 slike)_r.pdf", out2
    with pymupdf.open(out2) as doc:
        assert doc.page_count == 1 and len(doc[0].get_image_info()) == 2
    # bez rasporeda: isto kao ranije (strana po slici)
    out3 = converter.merge_images([f["foto"], f["bmp"]], d / "izlaz2")
    with pymupdf.open(out3) as doc:
        assert doc.page_count == 2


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
        test_probe(TMP, f)
        test_layout_pdf_exact(TMP, f)
        test_layout_pdf_orientation(TMP, f)
        test_merge_with_layout(TMP, f)
    finally:
        shutil.rmtree("\\\\?\\" + str(TMP), ignore_errors=True)
    assert not TMP.exists()
    print("OK")


if __name__ == "__main__":
    main()
