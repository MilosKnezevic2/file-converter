"""Vodeni žig, brojevi strana i zaštita PDF-a lozinkom (PyMuPDF).

    add_text_watermark(src, dst, "POVERLJIVO", position="dijagonalno", opacity=0.3)
    add_image_watermark(src, dst, "logo.png", scale=0.4, position="dole-desno")
    add_page_numbers(src, dst, "Strana {n} od {N}", position="dole-centar")
    protect(src, dst, user_pw=None, owner_pw="vlasnik", allow_print=True)
    unprotect(src, dst, "lozinka")
    apply_after_convert(pdf)          # koraci uključeni u podešavanjima, nad istim fajlom

Strane se broje od 1. Pozicije se računaju u vidljivom (rotiranom i isečenom) okviru
strane, pa žig i brojevi stoje uspravno i na rotiranim stranama i stranama čiji CropBox
ne počinje u (0, 0): sve se crta na uspravnoj strani veličine vidljivog dela, koja se
zatim postavi preko strane (_stamp). Tekst ide sa ugrađenim
Arial fontom (č ć š đ ž); ako je fontTools dostupan, ugrađuje se samo podskup
upotrebljenih slova. Čuvanje ide preko pdf_tools (privremeni fajl pa preimenovanje),
pa radi i src == dst.
"""

from __future__ import annotations

import base64
import io
import json
import logging
import math
import os
from functools import lru_cache
from pathlib import Path
from typing import Callable

import pdf_tools as pt
from applog import log
from i18n import t
from pdf_tools import Cancelled, ToolError  # noqa: F401  (izvoz za pozivaoce)

Progress = Callable[[int, int], None] | None

TEXT_POSITIONS = ("centar", "dijagonalno", "ponovljeno")
IMAGE_POSITIONS = ("centar", "gore-levo", "gore-centar", "gore-desno",
                   "dole-levo", "dole-centar", "dole-desno", "ponovljeno")
NUMBER_POSITIONS = ("dole-centar", "dole-desno", "dole-levo", "gore-centar", "gore-desno", "gore-levo")
DEFAULT_FORMAT = "Strana {n} od {N}"
NUMBER_FORMATS = ("{n}", "{n} / {N}", "Strana {n}", "Strana {n} od {N}", "- {n} -")
MARGIN = 28.0           # pt, oko 1 cm od ivice
_MAX_IMAGE_PX = 2000    # veće slike se smanjuju pre ugrađivanja

_FONT_FILES = {False: ("arial.ttf", "segoeui.ttf", "calibri.ttf"),
               True: ("arialbd.ttf", "segoeuib.ttf", "calibrib.ttf")}


# ---------------------------------------------------------------- pomoćno

def parse_color(color) -> tuple[float, float, float]:
    """„#RRGGBB“, (r, g, b) u 0–1 ili u 0–255."""
    if isinstance(color, str):
        s = color.strip().lstrip("#")
        if len(s) == 3:
            s = "".join(ch * 2 for ch in s)
        try:
            return tuple(int(s[i:i + 2], 16) / 255 for i in (0, 2, 4))
        except ValueError:
            raise ToolError(t("Nepoznata boja: {c}", c=color)) from None
    r, g, b = (float(x) for x in color)
    if max(r, g, b) > 1:
        r, g, b = r / 255, g / 255, b / 255
    return r, g, b


def _font_path(bold: bool) -> Path | None:
    fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    return next((fonts / f for f in _FONT_FILES[bold] if (fonts / f).exists()), None)


@lru_cache(maxsize=32)
def _font_cached(bold: bool, chars: str):
    import pymupdf

    path = _font_path(bold)
    if path is None:
        log.info("Nema Arial/Segoe fonta, koristim ugrađeni Helvetica (bez č ć š đ ž)")
        return pymupdf.Font("hebo" if bold else "helv")
    try:
        from fontTools import subset
        from fontTools.ttLib import TTFont

        logging.getLogger("fontTools").setLevel(logging.ERROR)  # „meta NOT subset“ i slično
        opts = subset.Options()
        opts.name_IDs = ["*"]
        opts.notdef_outline = True
        tt = TTFont(str(path), lazy=False)
        sub = subset.Subsetter(opts)
        sub.populate(text=chars + " ")
        sub.subset(tt)
        buf = io.BytesIO()
        tt.save(buf)
        return pymupdf.Font(fontbuffer=buf.getvalue())
    except ImportError:
        pass
    except Exception:
        log.exception("Podskup fonta nije uspeo, ugrađujem ceo font")
    return pymupdf.Font(fontfile=str(path))


def get_font(text: str, bold: bool = False):
    """Font sa svim slovima iz `text` (podskup kad je fontTools tu)."""
    return _font_cached(bold, "".join(sorted(set(text))))


def _open(src: str | Path):
    """PDF za izmenu; zaštićen PDF (i samo lozinkom vlasnika) se odbija, jer bi rezultat
    bio bez zaštite (vidi pdf_tools._open)."""
    return pt._open(src)


def _pages(doc, pages) -> list[int]:
    """Indeksi strana (od 0); pages su brojevi od 1 ili None za sve."""
    if pages is None:
        return list(range(doc.page_count))
    return [p - 1 for p in dict.fromkeys(pt._check_pages(pages, doc.page_count))]


def _tick(progress: Progress, done: int, total: int):
    if progress:
        progress(done, total)


def _rot_about(c, deg_ccw: float):
    """Rotacija oko tačke c, u smeru suprotnom od kazaljke na ekranu (y raste nadole)."""
    import pymupdf

    return pymupdf.Matrix(1, 0, 0, 1, -c.x, -c.y) * pymupdf.Matrix(-deg_ccw) * pymupdf.Matrix(1, 0, 0, 1, c.x, c.y)


class _Overlays:
    """Uspravne strane (veličine vidljivog dela strane) u jednom pomoćnom PDF-u. Jedan
    dokument za ceo posao: font i slika se u rezultat prenose samo jednom. Prvo se nacrtaju
    sve strane, pa se tek onda postavljaju (PyMuPDF ne dozvoljava izmenu izvora između dva
    show_pdf_page)."""

    def __init__(self):
        import pymupdf

        self.doc = pymupdf.open()

    def new(self, page) -> int:
        self.doc.new_page(width=page.rect.width, height=page.rect.height)
        return self.doc.page_count - 1

    def write(self, pno: int, center, angle: float, pieces, **kw):
        """Tekst složen uspravno, zarotiran za `angle` oko `center`.
        pieces = [(tačka osnovne linije, tekst, font, veličina)]."""
        import pymupdf

        op = self.doc[pno]
        tw = pymupdf.TextWriter(op.rect)
        for pos, text, font, fs in pieces:
            tw.append(pos, text, font=font, fontsize=fs)
        tw.write_text(op, morph=(center, pymupdf.Matrix(angle)), **kw)

    def stamp(self, page, pno: int, behind: bool = False):
        """Postavlja uspravnu stranu preko vidljivog dela strane. PyMuPDF-ove matrice
        (derotation_matrix, TextWriter) ne računaju CropBox koji ne počinje u (0, 0) zajedno sa
        rotacijom, pa se rotacija za to vreme skida: tada su koordinate od ugla CropBox-a."""
        import pymupdf

        rot, cb = page.rotation, page.cropbox
        if rot:
            page.set_rotation(0)
        try:
            page.show_pdf_page(pymupdf.Rect(0, 0, cb.width, cb.height), self.doc, pno, rotate=rot,
                               overlay=not behind)
        finally:
            if rot:
                page.set_rotation(rot)


def _block(font, lines: list[str], fs: float) -> tuple[float, float]:
    width = max(font.text_length(s, fontsize=fs) for s in lines)
    return width, fs * (1 + 1.2 * (len(lines) - 1))


def _block_pieces(font, lines: list[str], fs: float, center) -> list:
    """Redovi centrirani oko tačke center."""
    import pymupdf

    step = 1.2 * fs
    mid = (font.ascender + font.descender) / 2 * fs  # od osnovne linije do sredine slova
    top = center.y - step * (len(lines) - 1) / 2
    return [(pymupdf.Point(center.x - font.text_length(s, fontsize=fs) / 2, top + i * step + mid), s, font, fs)
            for i, s in enumerate(lines)]


# ---------------------------------------------------------------- vodeni žig: tekst

def _text_watermark_page(ov: _Overlays, page, font, lines, font_size, color, opacity, angle, position) -> int:
    """Crta žig za stranu ove veličine na novu stranu u `ov`; vraća njen broj."""
    import pymupdf

    vis = page.rect  # vidljiva strana, (0, 0) gore levo
    w, h = vis.width, vis.height
    c = pymupdf.Point(w / 2, h / 2)
    diag = math.hypot(w, h)
    unit_w, unit_h = _block(font, lines, 1.0)
    if position == "dijagonalno":
        ang = math.degrees(math.atan2(h, w)) if angle is None else angle
        fs = font_size or min(0.75 * diag / unit_w, 0.3 * min(w, h) / unit_h)
    elif position == "ponovljeno":
        ang = 30 if angle is None else angle
        fs = font_size or max(10.0, min(0.045 * min(w, h), 0.4 * w / unit_w))
    else:
        ang = angle or 0
        fs = font_size or min(0.7 * w / unit_w, 0.4 * h / unit_h)
    pieces = []
    if position == "ponovljeno":
        bw, bh = _block(font, lines, fs)
        sx, sy = bw + 2.5 * fs, bh + 3 * fs
        rot = _rot_about(c, ang)
        nx, ny = int(diag / sx) + 2, int(diag / sy) + 2
        area = vis + (-bw / 2, -bh, bw / 2, bh)
        for j in range(-ny, ny + 1):
            off = sx / 2 if j % 2 else 0
            for i in range(-nx, nx + 1):
                p = pymupdf.Point(c.x + i * sx + off, c.y + j * sy)
                if p * rot in area:
                    pieces += _block_pieces(font, lines, fs, p)
    else:
        pieces = _block_pieces(font, lines, fs, c)
    pno = ov.new(page)
    ov.write(pno, c, ang, pieces, color=color, opacity=opacity)
    return pno


def _text_watermark_doc(doc, idx, text, font_size, color, opacity, angle, position, bold, behind, progress=None):
    if position not in TEXT_POSITIONS:
        raise ToolError(t("Nepoznata pozicija: {p}", p=position))
    lines = [s for s in (text or "").replace("\r", "").split("\n") if s.strip()]
    if not lines:
        raise ToolError(t("Upiši tekst vodenog žiga."))
    font = get_font("".join(lines), bold)
    color = parse_color(color)
    opacity = min(1.0, max(0.02, float(opacity)))
    ov, made, plan = _Overlays(), {}, []   # ista veličina strane: isti žig
    for i in idx:
        page = doc[i]
        size = (round(page.rect.width, 2), round(page.rect.height, 2))
        if size not in made:
            made[size] = _text_watermark_page(ov, page, font, lines, font_size, color, opacity, angle, position)
        plan.append((i, made[size]))
    for n, (i, pno) in enumerate(plan, start=1):
        ov.stamp(doc[i], pno, behind)
        _tick(progress, n, len(plan))


def add_text_watermark(src, dst, text: str, font_size: float | None = None, color="#808080",
                       opacity: float = 0.3, angle: float | None = None, position: str = "dijagonalno",
                       pages=None, bold: bool = True, behind: bool = False, progress: Progress = None) -> Path:
    """Tekstualni žig. font_size None = prilagodi strani; angle u stepenima suprotno
    od kazaljke (None: centar 0°, dijagonalno po dijagonali strane, ponovljeno 30°).
    Tekst može imati više redova (\\n). behind=True stavlja žig iza sadržaja."""
    doc = _open(src)
    try:
        _text_watermark_doc(doc, _pages(doc, pages), text, font_size, color, opacity, angle, position,
                            bold, behind, progress)
        return pt._save(doc, dst)
    finally:
        doc.close()


# ---------------------------------------------------------------- vodeni žig: slika

def _prepare_image(image, opacity: float) -> tuple[bytes, int, int]:
    """PNG sa providnošću pomnoženom sa opacity; vraća (bajtovi, širina, visina)."""
    from PIL import Image, ImageOps

    try:
        im = Image.open(io.BytesIO(image) if isinstance(image, (bytes, bytearray)) else str(image))
        im = ImageOps.exif_transpose(im).convert("RGBA")
    except Exception as e:
        raise ToolError(t("Ne mogu da otvorim sliku: {e}", e=e)) from e
    if max(im.size) > _MAX_IMAGE_PX:
        im.thumbnail((_MAX_IMAGE_PX, _MAX_IMAGE_PX), Image.LANCZOS)
    opacity = min(1.0, max(0.02, float(opacity)))
    if opacity < 1:
        im.putalpha(im.getchannel("A").point(lambda v: round(v * opacity)))
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue(), im.width, im.height


def _image_rects(vis, iw: int, ih: int, scale: float, position: str, margin: float):
    import pymupdf

    w = vis.width * min(1.0, max(0.02, float(scale)))
    h = w * ih / iw
    if h > vis.height - 2 * margin:  # previsoka slika: smanji po visini
        h = max(1.0, vis.height - 2 * margin)
        w = h * iw / ih
    if position == "ponovljeno":
        sx, sy = w * 1.5, h * 1.5
        out = []
        y = (vis.height - (int(vis.height // sy) * sy - (sy - h))) / 2
        while y + h <= vis.height + 0.01:
            x = (vis.width - (int(vis.width // sx) * sx - (sx - w))) / 2
            while x + w <= vis.width + 0.01:
                out.append(pymupdf.Rect(x, y, x + w, y + h))
                x += sx
            y += sy
        return out or [pymupdf.Rect(0, 0, w, h)]
    vert, _, horiz = position.partition("-") if position != "centar" else ("centar", "", "centar")
    x = {"levo": margin, "desno": vis.width - margin - w}.get(horiz, (vis.width - w) / 2)
    y = {"gore": margin, "dole": vis.height - margin - h}.get(vert, (vis.height - h) / 2)
    return [pymupdf.Rect(x, y, x + w, y + h)]


def _image_watermark_doc(doc, idx, image, scale, opacity, position, behind, margin=MARGIN, progress=None):
    if position not in IMAGE_POSITIONS:
        raise ToolError(t("Nepoznata pozicija: {p}", p=position))
    data, iw, ih = _prepare_image(image, opacity)
    ov, made, xref, plan = _Overlays(), {}, 0, []   # slika se ugrađuje jednom, ista veličina deli stranu
    for i in idx:
        page = doc[i]
        size = (round(page.rect.width, 2), round(page.rect.height, 2))
        if size not in made:
            made[size] = pno = ov.new(page)
            for r in _image_rects(page.rect, iw, ih, scale, position, margin):
                xref = ov.doc[pno].insert_image(r, stream=None if xref else data, xref=xref, keep_proportion=False)
        plan.append((i, made[size]))
    for n, (i, pno) in enumerate(plan, start=1):
        ov.stamp(doc[i], pno, behind)
        _tick(progress, n, len(plan))


def add_image_watermark(src, dst, image, scale: float = 0.4, opacity: float = 0.3, position: str = "centar",
                        pages=None, behind: bool = False, margin: float = MARGIN, progress: Progress = None) -> Path:
    """Slika kao žig. image = putanja ili bajtovi; scale = širina kao deo širine strane;
    position iz IMAGE_POSITIONS. Slika se ugrađuje jednom i deli među stranama."""
    doc = _open(src)
    try:
        _image_watermark_doc(doc, _pages(doc, pages), image, scale, opacity, position, behind, margin, progress)
        return pt._save(doc, dst)
    finally:
        doc.close()


# ---------------------------------------------------------------- brojevi strana

def page_labels(count: int, fmt: str | None = None, start: int = 1, skip_first: bool = False) -> list[str | None]:
    """Tekst za svaku stranu (None = bez broja). Prva numerisana strana dobija `start`,
    a {N} je broj poslednje numerisane strane."""
    fmt = fmt if fmt and fmt.strip() else DEFAULT_FORMAT
    if fmt in NUMBER_FORMATS or fmt == DEFAULT_FORMAT:
        fmt = t(fmt)   # ponuđeni formati na jeziku interfejsa
    try:
        start = int(start)
    except (TypeError, ValueError):
        raise ToolError(t("Početni broj mora biti ceo broj.")) from None
    if start < 0:
        raise ToolError(t("Početni broj mora biti ceo broj.")) from None
    skip = 1 if skip_first and count > 1 else 0
    last = start + count - skip - 1
    try:
        fmt.format(n=start, N=last)
    except (KeyError, IndexError, ValueError):
        raise ToolError(t("Format sme da sadrži samo {n} (broj strane) i {N} (ukupno).")) from None
    return [None if i < skip else fmt.format(n=start + i - skip, N=last) for i in range(count)]


def _numbers_doc(doc, labels: list[str | None], position, font_size=10, color="#262626", margin=MARGIN,
                 progress=None):
    import pymupdf

    if position not in NUMBER_POSITIONS:
        raise ToolError(t("Nepoznata pozicija: {p}", p=position))
    vert, _, horiz = position.partition("-")
    font = get_font("".join(s for s in labels if s) + "0123456789")
    fs, color = float(font_size), parse_color(color)
    todo = [(i, s) for i, s in enumerate(labels) if s]
    ov, plan = _Overlays(), []
    for i, s in todo:
        page = doc[i]
        vis = page.rect
        w = font.text_length(s, fontsize=fs)
        x = {"levo": margin, "desno": vis.width - margin - w}.get(horiz, (vis.width - w) / 2)
        y = margin + font.ascender * fs if vert == "gore" else vis.height - margin
        pno = ov.new(page)
        ov.write(pno, pymupdf.Point(x, y), 0, [(pymupdf.Point(x, y), s, font, fs)], color=color)
        plan.append((i, pno))
    for n, (i, pno) in enumerate(plan, start=1):
        ov.stamp(doc[i], pno)
        _tick(progress, n, len(todo))


def add_page_numbers(src, dst, fmt: str | None = None, position: str = "dole-centar", start: int = 1,
                     skip_first: bool = False, font_size: float = 10, color="#262626", margin: float = MARGIN,
                     progress: Progress = None) -> Path:
    """Brojevi strana. fmt sa {n} (broj strane) i {N} (ukupno). skip_first: prva strana
    (naslovna) ostaje bez broja, a numerisanje počinje od druge sa brojem `start`."""
    doc = _open(src)
    try:
        _numbers_doc(doc, page_labels(doc.page_count, fmt, start, skip_first), position, font_size, color,
                     margin, progress)
        return pt._save(doc, dst)
    finally:
        doc.close()


# ---------------------------------------------------------------- zaštita

def permissions_flags(allow_print: bool = True, allow_copy: bool = False, allow_edit: bool = False) -> int:
    import pymupdf

    perm = pymupdf.PDF_PERM_ACCESSIBILITY  # čitači ekrana uvek smeju
    if allow_print:
        perm |= pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ
    if allow_copy:
        perm |= pymupdf.PDF_PERM_COPY
    if allow_edit:
        perm |= (pymupdf.PDF_PERM_MODIFY | pymupdf.PDF_PERM_ANNOTATE | pymupdf.PDF_PERM_FORM
                 | pymupdf.PDF_PERM_ASSEMBLE)
    return perm


def protection_info(src) -> dict:
    """{'encrypted', 'needs_pass', 'print', 'copy', 'edit'} za prikaz u interfejsu."""
    import pymupdf

    src = Path(src)
    try:
        doc = pymupdf.open(stream=src.read_bytes())
    except Exception as e:
        raise ToolError(t("Ne mogu da otvorim „{name}“: {err}", name=src.name, err=e)) from e
    with doc:
        enc = bool(doc.needs_pass or (doc.metadata or {}).get("encryption"))
        perm = doc.permissions if not doc.needs_pass else 0
        return {"encrypted": enc, "needs_pass": bool(doc.needs_pass), "pages": doc.page_count,
                "print": bool(perm & pymupdf.PDF_PERM_PRINT), "copy": bool(perm & pymupdf.PDF_PERM_COPY),
                "edit": bool(perm & pymupdf.PDF_PERM_MODIFY)}


def protect(src, dst, user_pw: str | None = None, owner_pw: str | None = None, allow_print: bool = True,
            allow_copy: bool = False, allow_edit: bool = False, progress: Progress = None) -> Path:
    """AES-256. user_pw (opciono) traži se za otvaranje; owner_pw (obavezna) daje pun pristup
    i jedina dozvoljava skidanje ograničenja."""
    import pymupdf

    if not owner_pw:
        raise ToolError(t("Upiši lozinku vlasnika (za dozvole)."))
    if user_pw and user_pw == owner_pw:
        raise ToolError(t("Lozinka za otvaranje i lozinka vlasnika moraju biti različite."))
    doc = pt._open(src, restricted_ok=True)
    try:
        if (doc.metadata or {}).get("encryption"):
            raise ToolError(t("„{name}“ je već zaštićen. Prvo ukloni zaštitu.", name=Path(src).name))
        xmp = doc.get_xml_metadata() or ""
        if "pdfaid:" in xmp:  # PDF/A zabranjuje šifrovanje: fajl više neće tvrditi da je PDF/A
            doc.set_xml_metadata(_strip_pdfaid(xmp))
        _tick(progress, 0, 1)
        out = pt._save(doc, dst, encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw=owner_pw, user_pw=user_pw or "",
                       permissions=permissions_flags(allow_print, allow_copy, allow_edit))
        _tick(progress, 1, 1)
        return out
    finally:
        doc.close()


def unprotect(src, dst, password: str | None, progress: Progress = None) -> Path:
    """Kopija bez šifrovanja i ograničenja. Ako PDF ima ograničenja (štampa, kopiranje,
    izmene), traži se lozinka vlasnika; lozinka za otvaranje je dovoljna samo kad ih nema."""
    import pymupdf

    src = Path(src)
    try:
        doc = pymupdf.open(stream=src.read_bytes())
    except Exception as e:
        raise ToolError(t("Ne mogu da otvorim „{name}“: {err}", name=src.name, err=e)) from e
    try:
        if not (doc.needs_pass or (doc.metadata or {}).get("encryption")):
            raise ToolError(t("„{name}“ nije zaštićen.", name=src.name))
        rc = doc.authenticate(password or "")
        if not rc:
            raise ToolError(t("Lozinka nije tačna.") if password else t("Upiši lozinku."))
        full = permissions_flags(True, True, True)
        if not rc & 4 and doc.permissions & full != full:
            raise ToolError(t("Ova lozinka otvara PDF, ali za uklanjanje ograničenja treba lozinka vlasnika."))
        _tick(progress, 0, 1)
        out = pt._save(doc, dst, encryption=pymupdf.PDF_ENCRYPT_NONE)
        _tick(progress, 1, 1)
        return out
    finally:
        doc.close()


# ---------------------------------------------------------------- pregled uživo

def preview_source(src) -> tuple[bytes, int]:
    """Prve dve strane kao mali PDF u memoriji (za brzi pregled) i ukupan broj strana."""
    import pymupdf

    doc = pt._open(src, restricted_ok=True)
    try:
        small = pymupdf.open()
        small.insert_pdf(doc, from_page=0, to_page=min(1, doc.page_count - 1))
        return small.tobytes(), doc.page_count
    finally:
        doc.close()


def preview_png(data: bytes, op: str, params: dict, size: tuple[int, int], page_count: int = 1) -> bytes:
    """PNG prve strane sa primenjenim korakom op: 'tekst' | 'slika' | 'brojevi' | ''.
    Za brojeve sa preskočenom prvom stranom prikazuje se druga. size = (max širina, max visina)."""
    import pymupdf

    with pymupdf.open(stream=data) as doc:
        i = 0
        if op == "tekst":
            _text_watermark_doc(doc, [0], **params)
        elif op == "slika":
            _image_watermark_doc(doc, [0], **params)
        elif op == "brojevi":
            p = dict(params)
            labels = page_labels(page_count, p.pop("fmt"), p.pop("start"), p.pop("skip_first"))
            i = 1 if labels[0] is None and doc.page_count > 1 else 0
            _numbers_doc(doc, (labels + [None])[:doc.page_count], **p)
        page = doc[i]
        zoom = min(size[0] / page.rect.width, size[1] / page.rect.height)
        return page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False).tobytes("png")


# ---------------------------------------------------------------- posle konverzije u PDF

# Ključevi u podesavanja.json (svi sa prefiksom zig_)
DEFAULTS = {
    "zig_vrsta": "tekst",               # tekst | slika
    "zig_tekst": "POVERLJIVO",
    "zig_pozicija": "dijagonalno",      # TEXT_POSITIONS
    "zig_velicina": 0,                  # pt, 0 = prilagodi strani
    "zig_boja": "#808080",
    "zig_providnost": 70,               # %, 0 = neprovidno
    "zig_ugao": None,                   # None = podrazumevani za poziciju
    "zig_iza": False,                   # žig iza sadržaja
    "zig_slika": "",
    "zig_slika_velicina": 40,           # % širine strane
    "zig_slika_pozicija": "centar",     # IMAGE_POSITIONS
    "zig_brojevi_format": DEFAULT_FORMAT,
    "zig_brojevi_pozicija": "dole-centar",
    "zig_brojevi_od": 1,
    "zig_brojevi_bez_prve": False,
    "zig_brojevi_velicina": 10,
    "zig_zastita_stampa": True,
    "zig_zastita_kopiranje": False,
    "zig_zastita_izmene": False,
    "zig_posle_zig": False,
    "zig_posle_brojevi": False,
    "zig_posle_zastita": False,
    "zig_posle_lozinke": "",            # DPAPI ({"user", "owner"}), samo za ovaj Windows nalog
}


def setting(s: dict, key: str):
    v = s.get(key, DEFAULTS[key])
    return DEFAULTS[key] if v is None and DEFAULTS[key] is not None else v


def text_params(s: dict) -> dict:
    return {"text": setting(s, "zig_tekst"), "font_size": float(setting(s, "zig_velicina") or 0) or None,
            "color": setting(s, "zig_boja"), "opacity": 1 - min(95, max(0, int(setting(s, "zig_providnost")))) / 100,
            "angle": s.get("zig_ugao"), "position": setting(s, "zig_pozicija"), "bold": True,
            "behind": bool(setting(s, "zig_iza"))}


def image_params(s: dict) -> dict:
    return {"image": setting(s, "zig_slika"), "scale": int(setting(s, "zig_slika_velicina")) / 100,
            "opacity": 1 - min(95, max(0, int(setting(s, "zig_providnost")))) / 100,
            "position": setting(s, "zig_slika_pozicija"), "behind": bool(setting(s, "zig_iza"))}


def number_format(s: dict) -> str:
    """Sačuvan format, a podrazumevani i ponuđeni (srpski) prevedeni na jezik interfejsa."""
    fmt = setting(s, "zig_brojevi_format") or DEFAULT_FORMAT
    return t(fmt) if fmt in NUMBER_FORMATS or fmt == DEFAULT_FORMAT else fmt


def number_params(s: dict) -> dict:
    return {"fmt": number_format(s), "position": setting(s, "zig_brojevi_pozicija"),
            "start": setting(s, "zig_brojevi_od"), "skip_first": bool(setting(s, "zig_brojevi_bez_prve")),
            "font_size": float(setting(s, "zig_brojevi_velicina"))}


def seal(data: dict) -> str:
    """Šifruje lozinke za trenutni Windows nalog (DPAPI)."""
    import win32crypt

    blob = win32crypt.CryptProtectData(json.dumps(data).encode("utf-8"), "Konverter", None, None, None, 0)
    return base64.b64encode(blob).decode("ascii")


def unseal(text: str) -> dict | None:
    if not text:
        return None
    try:
        import win32crypt

        return json.loads(win32crypt.CryptUnprotectData(base64.b64decode(text), None, None, None, 0)[1])
    except Exception:
        log.exception("Ne mogu da pročitam sačuvane lozinke")
        return None


def after_convert_steps(s: dict | None = None) -> list[str]:
    """Imena uključenih koraka, redom kojim se primenjuju: 'brojevi', 'zig', 'zastita'."""
    if s is None:
        from ui_common import load_settings

        s = load_settings()
    return [k for k in ("brojevi", "zig", "zastita") if s.get(f"zig_posle_{k}")]


def after_convert_summary(s: dict | None = None) -> str:
    names = {"brojevi": t("brojevi strana"), "zig": t("vodeni žig"), "zastita": t("zaštita lozinkom")}
    return ", ".join(names[k] for k in after_convert_steps(s))


def apply_after_convert(pdf, settings: dict | None = None, progress: Progress = None) -> list[str]:
    """Primenjuje uključene korake nad istim fajlom (brojevi, pa žig, pa zaštita).
    Vraća imena primenjenih koraka; greška (ToolError) ostavlja fajl kakav je bio
    pre koraka koji nije uspeo."""
    if settings is None:
        from ui_common import load_settings

        settings = load_settings()
    pdf = Path(pdf)
    steps = after_convert_steps(settings)
    pdfa = None
    if steps:
        import output_options as oo

        try:
            pdfa = oo.pdfa_info(pdf)
        except Exception:
            pdfa = None
    for step in steps:
        if step == "brojevi":
            add_page_numbers(pdf, pdf, progress=progress, **number_params(settings))
        elif step == "zig":
            if setting(settings, "zig_vrsta") == "slika":
                add_image_watermark(pdf, pdf, progress=progress, **image_params(settings))
            else:
                add_text_watermark(pdf, pdf, progress=progress, **text_params(settings))
        elif step == "zastita":
            pw = unseal(settings.get("zig_posle_lozinke", "")) or {}
            protect(pdf, pdf, pw.get("user") or None, pw.get("owner") or None,
                    allow_print=bool(setting(settings, "zig_zastita_stampa")),
                    allow_copy=bool(setting(settings, "zig_zastita_kopiranje")),
                    allow_edit=bool(setting(settings, "zig_zastita_izmene")), progress=progress)
    if pdfa:
        _fix_pdfa_claim(pdf, pdfa, steps)
    return steps


def _fix_pdfa_claim(pdf: Path, info: tuple[str, str], steps: list[str]):
    """Dorada menja PDF/A: šifrovanje je u PDF/A zabranjeno (oznaka se uklanja), a dodat
    tekst nije tagovan (PDF/A-xa postaje xb). Fajl ne sme da tvrdi nešto što nije."""
    import re

    import pymupdf

    part, conf = info
    if "zastita" in steps:
        log.info("PDF/A i zaštita lozinkom ne idu zajedno: %s više nije PDF/A", pdf)
        return   # oznaka je već uklonjena pre šifrovanja (protect)
    with pymupdf.open(stream=pdf.read_bytes()) as doc:
        xmp = doc.get_xml_metadata() or ""
        if part == "1":   # PDF/A-1 ne dozvoljava providnost žiga
            fixed = _strip_pdfaid(xmp)
        else:
            fixed = re.sub(r"(pdfaid:conformance(?:>|=[\"'])\s*)[Aa]", r"\1B", xmp)
        if fixed == xmp:
            return
        doc.set_xml_metadata(fixed)
        pt._save(doc, pdf)


def _strip_pdfaid(xmp: str) -> str:
    import re

    xmp = re.sub(r"<pdfaid:\w+>[^<]*</pdfaid:\w+>", "", xmp)
    return re.sub(r"\s+pdfaid:\w+=(\"[^\"]*\"|'[^']*')", "", xmp)


def after_convert_post(dst, settings: dict | None = None, progress: Progress = None) -> Path:
    """Za batch_runner.Options.post (i u pomoćnom procesu): dorada samo kad je rezultat PDF."""
    dst = Path(dst)
    if dst.suffix.lower() != ".pdf":
        return dst
    try:
        apply_after_convert(dst, settings, progress=progress)
    except Exception as e:
        if type(e).__name__ in ("_Cancelled", "Cancelled"):
            raise
        log.exception("Korak posle konverzije nije uspeo: %s", dst)
        raise pt.ToolError(t("PDF je napravljen, ali dorada nije uspela: {e}", e=e)) from e
    return dst
