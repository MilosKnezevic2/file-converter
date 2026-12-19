"""Slike ↔ PDF: slike (JPG, PNG, BMP, GIF, TIFF, WebP, HEIC) u PDF i strane PDF-a u slike.

JPEG se ugrađuje bez ponovnog kodiranja (isti bajtovi, rotacija iz EXIF-a ide
kroz PDF), pa PDF nije veći od samih slika. HEIC/HEIF radi ako je instaliran
pillow-heif. Sve se radi lokalno preko Pillow-a i PyMuPDF-a, bez Office-a.
"""

from __future__ import annotations

import io
import math
import os
from pathlib import Path

from applog import log
from i18n import t, tn
from version import APP_NAME

IMAGE_EXT = {".jpg", ".jpeg", ".jpe", ".jfif", ".png", ".bmp", ".dib", ".gif", ".tif", ".tiff", ".webp",
             ".heic", ".heif"}
HEIF_EXT = {".heic", ".heif"}

IMAGE = "img"       # nova vrsta izvora za converter.kind_of
IMAGES = "images"   # novi cilj za PDF („Slike“)

PAGE_FIT, PAGE_A4, PAGE_LETTER = "prilagodi", "A4", "Letter"
PAGE_SIZES = {PAGE_A4: (595.28, 841.89), PAGE_LETTER: (612.0, 792.0)}  # u tačkama (1/72 inča)
ORIENT_AUTO, ORIENT_PORTRAIT, ORIENT_LANDSCAPE = "auto", "portrait", "landscape"
FMT_PNG, FMT_JPG = "png", "jpg"

JPEG_QUALITY = 90
DEFAULT_DPI = 96        # kad slika ne kaže svoju rezoluciju
MAX_PAGE_PT = 14400     # PDF ne dozvoljava stranu veću od 200 inča
MAX_RENDER_PX = 80_000_000  # ~240 MB u memoriji; preko toga se rezolucija smanjuje

_LOSSY = {"JPEG", "MPO", "WEBP", "HEIF", "AVIF"}       # ponovo se kodiraju kao JPEG
_EXIF_ROTATE = {3: 180, 6: -90, 8: 90}                # EXIF orijentacija → rotacija u PDF-u
_heif: bool | None = None

# Konstante iznad su pre ovog uvoza namerno: converter.py može da uvozi IMAGE_EXT iz ovog modula
from converter import ConversionError  # noqa: E402


def heif_available() -> bool:
    global _heif
    if _heif is None:
        try:
            import pillow_heif

            pillow_heif.register_heif_opener()
            _heif = True
        except Exception:
            _heif = False
    return _heif


def is_image(path: str | Path) -> bool:
    return Path(path).suffix.lower() in IMAGE_EXT


def _long(path: Path) -> str:
    """Putanja koju Windows prihvata i preko 260 znakova."""
    s = os.path.abspath(path)
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


def _mkdir(folder: Path):
    os.makedirs(_long(folder), exist_ok=True)


def _unique(path: Path) -> Path:
    """Kao converter.unique_path, ali radi i sa predugačkim putanjama."""
    if not os.path.exists(_long(path)):
        return path
    n = 1
    while os.path.exists(_long(cand := path.with_name(f"{path.stem} ({n}){path.suffix}"))):
        n += 1
    return cand


# ---------------------------------------------------------------- slike -> PDF

def _open_image(path: Path):
    from PIL import Image

    if path.suffix.lower() in HEIF_EXT and not heif_available():
        raise ConversionError(t("HEIC/HEIF slike ne mogu da se otvore jer nedostaje dodatak pillow-heif."))
    try:
        data = Path(_long(path)).read_bytes()
    except OSError as e:
        raise ConversionError(t("Ne mogu da pročitam „{name}“: {err}", name=path.name, err=e.strerror or e)) from e
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Image.DecompressionBombError as e:
        raise ConversionError(t("Slika „{name}“ je prevelika.", name=path.name)) from e
    except Exception as e:
        raise ConversionError(t("„{name}“ nije ispravna slika ili format nije podržan.", name=path.name)) from e
    return img, data


def _dpi(img) -> float:
    try:
        x = float(img.info.get("dpi", (0, 0))[0])
    except (TypeError, ValueError, IndexError):
        x = 0
    return x if 30 <= x <= 2400 else DEFAULT_DPI


def _flatten(im):
    """U RGB ili sivo; providni delovi postaju beli (kao na papiru)."""
    from PIL import Image

    if im.mode in ("I;16", "I;16B", "I;16L", "I"):
        return im.point(lambda v: v * (1 / 256)).convert("L")
    if im.mode == "F":
        return im.convert("L")
    if im.mode == "P":
        im = im.convert("RGBA" if "transparency" in im.info else "RGB")
    if im.mode in ("RGBA", "LA", "PA", "RGBa", "La"):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, "white")
        bg.paste(rgba, mask=rgba.getchannel("A"))
        return bg.convert("L") if im.mode in ("LA", "La") else bg
    if im.mode in ("1", "L", "RGB"):
        return im
    return im.convert("RGB")


def _frames(img, data: bytes):
    """Strane koje slika daje: (bajtovi za PDF, širina, visina, dpi, rotacija).
    TIFF daje sve strane, GIF samo prvi kadar, ostali jednu sliku."""
    from PIL import ImageOps

    fmt = (img.format or "").upper()
    orientation = img.getexif().get(0x0112, 1)
    if fmt in ("JPEG", "MPO") and img.mode in ("RGB", "L") and orientation in (1, 3, 6, 8):
        # Isti JPEG ulazi u PDF; PDF ga samo okrene kako EXIF kaže
        offsets = getattr(img, "_MpoImageFile__mpoffsets", None)  # MPO (iPhone, 3D): samo prva slika
        if fmt == "MPO" and offsets and len(offsets) > 1:
            data = data[:offsets[1]]
        w, h = img.size
        if orientation in (6, 8):
            w, h = h, w
        yield data, w, h, _dpi(img), _EXIF_ROTATE.get(orientation, 0)
        return

    count = getattr(img, "n_frames", 1) if fmt == "TIFF" else 1
    for i in range(count):
        if count > 1:
            img.seek(i)
            orientation = img.getexif().get(0x0112, 1)     # svaka strana TIFF-a ima svoju orijentaciju
        im = ImageOps.exif_transpose(img) if orientation not in (1, None) else img
        im = _flatten(im)
        lossy = fmt in _LOSSY or (fmt == "TIFF" and img.info.get("compression") == "jpeg")
        buf = io.BytesIO()
        if lossy and im.mode != "1":
            im.save(buf, "JPEG", quality=JPEG_QUALITY, optimize=True)
        else:
            im.save(buf, "PNG", compress_level=6)
        yield buf.getvalue(), im.width, im.height, _dpi(img), 0


def _layout(w_px: int, h_px: int, dpi: float, page: str, orientation: str, margin: float):
    """Veličina strane i pravougaonik slike, u tačkama."""
    iw, ih = w_px * 72 / dpi, h_px * 72 / dpi
    if page == PAGE_FIT:
        s = min(1.0, (MAX_PAGE_PT - 2 * margin) / max(iw, ih))
        iw, ih = iw * s, ih * s
        return (iw + 2 * margin, ih + 2 * margin), (margin, margin, margin + iw, margin + ih)
    pw, ph = PAGE_SIZES[page]
    if orientation == ORIENT_LANDSCAPE or (orientation == ORIENT_AUTO and w_px > h_px):
        pw, ph = ph, pw
    aw, ah = pw - 2 * margin, ph - 2 * margin
    s = min(aw / iw, ah / ih, 1.0)  # smanji da stane, ali ne uvećavaj sitne slike
    iw, ih = iw * s, ih * s
    x, y = (pw - iw) / 2, (ph - ih) / 2
    return (pw, ph), (x, y, x + iw, y + ih)


def images_to_pdf(files, dst, page: str = PAGE_FIT, orientation: str = ORIENT_AUTO, margin_mm: float = 0,
                  one_file: bool = True, progress=None, title: str | None = None) -> list[Path]:
    """Slike u PDF. one_file=True: sve slike u PDF `dst` (redom, TIFF sa svim stranama).
    one_file=False: `dst` je fascikla i svaka slika dobija svoj „<ime>.pdf“.
    Vraća napravljene PDF-ove."""
    import pymupdf

    files = [Path(f) for f in files]
    if not files:
        raise ConversionError(t("Nije izabrana nijedna slika."))
    if page not in (PAGE_FIT, *PAGE_SIZES):
        raise ValueError(f"page={page!r}")
    if orientation not in (ORIENT_AUTO, ORIENT_PORTRAIT, ORIENT_LANDSCAPE):
        raise ValueError(f"orientation={orientation!r}")
    margin = max(0.0, float(margin_mm)) * 72 / 25.4
    if page != PAGE_FIT and min(PAGE_SIZES[page]) - 2 * margin < 72:
        raise ConversionError(t("Margine su prevelike za izabranu veličinu strane."))

    dst = Path(dst)
    if one_file:
        _mkdir(dst.parent)
        groups = [(files, dst)]
    else:
        _mkdir(dst)
        groups = [([f], None) for f in files]

    made: list[Path] = []
    done = 0
    for group, out in groups:
        doc = pymupdf.open()
        try:
            for f in group:
                log.info("Slika u PDF: %s", f)
                img, data = _open_image(f)
                try:
                    for payload, w, h, dpi, rot in _frames(img, data):
                        (pw, ph), rect = _layout(w, h, dpi, page, orientation, margin)
                        pg = doc.new_page(width=pw, height=ph)
                        pg.insert_image(pymupdf.Rect(rect), stream=payload, rotate=rot, keep_proportion=False)
                except ConversionError:
                    raise
                except Exception as e:
                    log.exception("Slika %s", f)
                    raise ConversionError(t("Slika „{name}“ ne može da se ubaci u PDF: {err}",
                                            name=f.name, err=e)) from e
                finally:
                    img.close()
                done += 1
                if progress:
                    progress(done, len(files))
            if out is None:
                out = _unique(dst / f"{group[0].stem}.pdf")
            doc.set_metadata({"title": title or out.stem, "creator": APP_NAME})
            try:
                Path(_long(out)).write_bytes(doc.tobytes(garbage=3, deflate=True))
            except OSError as e:
                _remove([out])
                raise ConversionError(t("Ne mogu da sačuvam „{name}“: {err}", name=out.name,
                                        err=e.strerror or e)) from e
            made.append(out)
        finally:
            doc.close()
    return made


# ---------------------------------------------------------------- raspored na papiru

def _png_meta_after_pixels(fh) -> bool:
    """Da li PNG ima metapodatke (EXIF, XMP) iza piksela: Pillow ih vidi tek kad dekodira celu sliku.
    Čitaju se samo zaglavlja delova (chunk), pikseli se preskaču."""
    fh.seek(8)
    pixels = False
    while True:
        head = fh.read(8)
        if len(head) < 8:
            return False
        n, kind = int.from_bytes(head[:4], "big"), head[4:]
        if kind == b"IDAT":
            pixels = True
        elif kind == b"IEND":
            return False
        elif pixels and kind in (b"eXIf", b"tEXt", b"iTXt", b"zTXt"):
            return True
        fh.seek(n + 4, 1)


def _shown_size(img, fmt: str, fh) -> tuple[int, int]:
    """Mera trenutne strane kako se vidi (posle EXIF okretanja), bez dekodiranja piksela; isto što daje _frames."""
    from PIL import Image

    if fmt == "TIFF":
        # Novije verzije Pillow-a za TIFF već prijavljuju okrenutu meru, starije ne: zato mera iz zaglavlja strane
        tags = img.tag_v2
        w, h = tags.get(256), tags.get(257)
        if not (isinstance(w, int) and isinstance(h, int)):
            w, h = img.size
        orientation = tags.get(0x0112, 1)
    else:
        w, h = img.size
        if fmt == "PNG" and not _png_meta_after_pixels(fh):
            exif = Image.Image.getexif(img)    # PNG-ov getexif bi dekodirao celu sliku; ovde je sve već pročitano
        else:
            exif = img.getexif()
        orientation = exif.get(0x0112, 1)
    return (h, w) if orientation in (5, 6, 7, 8) else (w, h)


def probe(files) -> list:
    """Mere slika bez dekodiranja piksela: jedan paper_layout.Source po slici (TIFF po strani, GIF prvi kadar).
    Mere su posle EXIF okretanja, kao u images_to_pdf."""
    from PIL import Image

    from paper_layout import Source

    out: list[Source] = []
    for path in map(Path, files):
        if path.suffix.lower() in HEIF_EXT and not heif_available():
            raise ConversionError(t("HEIC/HEIF slike ne mogu da se otvore jer nedostaje dodatak pillow-heif."))
        try:
            with open(_long(path), "rb") as fh:
                img = Image.open(fh)     # lazy: čita samo zaglavlje
                try:
                    fmt = (img.format or "").upper()
                    count = getattr(img, "n_frames", 1) if fmt == "TIFF" else 1
                    for i in range(count):
                        if count > 1:
                            img.seek(i)
                        out.append(Source(path, i, *_shown_size(img, fmt, fh), _dpi(img)))
                finally:
                    img.close()
        except ConversionError:
            raise
        except OSError as e:
            if isinstance(e, Image.UnidentifiedImageError) or not e.strerror:
                raise ConversionError(t("„{name}“ nije ispravna slika ili format nije podržan.", name=path.name)) from e
            raise ConversionError(t("Ne mogu da pročitam „{name}“: {err}", name=path.name, err=e.strerror)) from e
        except Image.DecompressionBombError as e:
            raise ConversionError(t("Slika „{name}“ je prevelika.", name=path.name)) from e
        except Exception as e:
            raise ConversionError(t("„{name}“ nije ispravna slika ili format nije podržan.", name=path.name)) from e
    return out


def layout_to_pdf(layout, dst, progress=None, title: str | None = None) -> Path:
    """PDF tačno po rasporedu (paper_layout.PaperLayout): jedna strana papira = jedna strana PDF-a.
    Svaki izvor (fajl, strana) se ubacuje jednom; kopije dele isti objekat. Prazne strane na kraju se izostavljaju."""
    import pymupdf

    mm = 72 / 25.4
    places = list(layout.placements)
    if not places:
        raise ConversionError(t("Nije izabrana nijedna slika."))
    dst = Path(dst)
    _mkdir(dst.parent)
    pw, ph = layout.page_size()
    needed: dict[Path, set[int]] = {}
    for pl_ in places:
        s = layout.pictures[pl_.picture].source
        needed.setdefault(Path(s.path), set()).add(s.frame)

    doc = pymupdf.open()
    try:
        for _ in range(layout.used_page_count()):
            doc.new_page(width=pw * mm, height=ph * mm)
        loaded: dict[tuple[Path, int], bytes] = {}     # (fajl, strana) -> bajtovi, do prvog ubacivanja
        rots: dict[tuple[Path, int], int] = {}        # (fajl, strana) -> rotacija iz EXIF-a
        xrefs: dict[tuple[Path, int], int] = {}
        for n, pl_ in enumerate(places, 1):
            pic = layout.pictures[pl_.picture]
            key = (Path(pic.source.path), pic.source.frame)
            x0, y0, x1, y1 = layout.rect(n - 1)
            rect = pymupdf.Rect(x0 * mm, y0 * mm, x1 * mm, y1 * mm)
            try:
                if key not in rots:
                    log.info("Slika u PDF (raspored): %s", key[0])
                    img, data = _open_image(key[0])
                    try:
                        for i, (payload, _w, _h, _dpi_, rot) in enumerate(_frames(img, data)):
                            if i in needed[key[0]]:
                                loaded[(key[0], i)], rots[(key[0], i)] = payload, rot
                    finally:
                        img.close()
                turn = (rots[key] - pic.turned) % 360        # rotate u PyMuPDF-u ide suprotno od kazaljke
                page = doc[pl_.page]
                if key in xrefs:
                    page.insert_image(rect, xref=xrefs[key], rotate=turn, keep_proportion=False)
                else:
                    xrefs[key] = page.insert_image(rect, stream=loaded.pop(key), rotate=turn, keep_proportion=False)
            except ConversionError:
                raise
            except Exception as e:
                log.exception("Slika %s", key[0])
                raise ConversionError(t("Slika „{name}“ ne može da se ubaci u PDF: {err}",
                                        name=key[0].name, err=e)) from e
            if progress:
                progress(n, len(places))
        doc.set_metadata({"title": title or dst.stem, "creator": APP_NAME})
        try:
            Path(_long(dst)).write_bytes(doc.tobytes(garbage=3, deflate=True))
        except OSError as e:
            _remove([dst])
            raise ConversionError(t("Ne mogu da sačuvam „{name}“: {err}", name=dst.name, err=e.strerror or e)) from e
    finally:
        doc.close()
    return dst


def merged_stem(files) -> str:
    """„<prva slika> (spojeno N slika)“; za jednu sliku samo njeno ime."""
    files = [Path(f) for f in files]
    if len(files) == 1:
        return files[0].stem
    return tn(len(files), "{name} (spojeno {n} sliku)", "{name} (spojeno {n} slike)", "{name} (spojeno {n} slika)",
              name=files[0].stem)


def merged_pdf_path(files, folder) -> Path:
    """Ime za spojeni PDF bez prepisivanja postojećeg."""
    return _unique(Path(folder) / f"{merged_stem(files)}.pdf")


# ---------------------------------------------------------------- PDF -> slike

def parse_pages(text: str, count: int) -> list[int] | None:
    """„1-3, 5“ → [1, 2, 3, 5]; prazno → None (sve strane)."""
    text = (text or "").replace(" ", "")
    if not text:
        return None
    pages: set[int] = set()
    for part in text.split(","):
        try:
            a, _, b = part.partition("-")
            lo, hi = int(a), int(b) if b else int(a)
        except ValueError:
            raise ConversionError(t("Neispravan opseg strana: „{opseg}“.", opseg=part)) from None
        if lo < 1 or hi > count or lo > hi:
            raise ConversionError(t("PDF ima {n} strana, a traženo je „{opseg}“.", n=count, opseg=part))
        pages.update(range(lo, hi + 1))
    return sorted(pages)


def norm_fmt(fmt: str) -> str:
    return {"jpeg": FMT_JPG}.get(fmt.lower(), fmt.lower())


def page_image_paths(out_dir, stem: str, fmt: str, pages, count: int) -> list[Path]:
    """Imena slika koje pdf_to_images pravi za strane `pages` (od 1) PDF-a sa `count` strana."""
    digits = max(3, len(str(count)))
    return [Path(out_dir) / f"{stem}_str-{p:0{digits}d}.{norm_fmt(fmt)}" for p in pages]


def pdf_to_images(src, out_dir, fmt: str = FMT_PNG, dpi: int = 150, pages=None, progress=None,
                  stem: str | None = None, overwrite: bool = False) -> list[Path]:
    """Strane PDF-a u slike „<ime>_str-001.png“. `pages` su brojevi strana od 1 (None = sve).
    stem: osnova imena (podrazumevano ime PDF-a); overwrite: postojeće slike se zamenjuju,
    inače nova slika dobija „ (1)“."""
    import pymupdf

    src, out_dir = Path(src), Path(out_dir)
    fmt = norm_fmt(fmt)
    if fmt not in (FMT_PNG, FMT_JPG):
        raise ValueError(f"fmt={fmt!r}")
    if not 30 <= dpi <= 1200:
        raise ValueError(f"dpi={dpi!r}")
    try:
        doc = pymupdf.open(stream=Path(_long(src)).read_bytes(), filetype="pdf")
    except Exception as e:
        raise ConversionError(t("Ne mogu da otvorim PDF: {err}", err=e)) from e
    made: list[Path] = []
    try:
        if doc.needs_pass:
            raise ConversionError(t("PDF je zaštićen lozinkom."))
        n = doc.page_count
        if n == 0:
            raise ConversionError(t("PDF nema nijednu stranu."))
        nums = list(range(1, n + 1)) if pages is None else sorted(set(int(p) for p in pages))
        bad = [p for p in nums if not 1 <= p <= n]
        if bad or not nums:
            raise ConversionError(t("PDF ima {n} strana, a traženo je „{opseg}“.", n=n,
                                    opseg=", ".join(map(str, bad)) or "-"))
        _mkdir(out_dir)
        names = page_image_paths(out_dir, stem or src.stem, fmt, nums, n)
        for i, (p, name) in enumerate(zip(nums, names), start=1):
            page = doc[p - 1]
            zoom = dpi / 72
            area = page.rect.width * page.rect.height * zoom * zoom
            if area > MAX_RENDER_PX:
                zoom *= math.sqrt(MAX_RENDER_PX / area)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
            eff = round(zoom * 72)
            pix.set_dpi(eff, eff)
            data = pix.tobytes("png") if fmt == FMT_PNG else pix.tobytes("jpg", jpg_quality=JPEG_QUALITY)
            if overwrite and os.path.lexists(_long(name)):
                tmp = name.with_name(f"~kf{os.getpid()}_{name.name}")
                Path(_long(tmp)).write_bytes(data)
                try:
                    os.replace(_long(tmp), _long(name))
                except OSError as e:
                    _remove([tmp])
                    raise ConversionError(t("Fajl „{name}“ je otvoren u drugom programu. Zatvori ga i pokušaj ponovo.",
                                            name=name.name)) from e
                dst = name
            else:
                dst = _unique(name)
                Path(_long(dst)).write_bytes(data)
            made.append(dst)
            if progress:
                progress(i, len(nums))
    except ConversionError:
        _remove(made)
        raise
    except Exception as e:
        log.exception("PDF u slike: %s", src)
        _remove(made)
        raise ConversionError(t("Ne mogu da napravim slike iz PDF-a: {err}", err=e)) from e
    finally:
        doc.close()
    return made


def _remove(paths):
    for p in paths:
        try:
            os.remove(_long(p))
        except OSError:
            pass
