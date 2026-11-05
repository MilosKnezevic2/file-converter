"""PDF alati (PyMuPDF): spajanje, deljenje, izdvajanje, brisanje, rotacija,
promena redosleda i smanjivanje veličine.

Strane se u celom API-ju broje od 1, kao u PDF čitaču. Svaka funkcija čuva u
privremeni fajl pored cilja pa ga tek onda preimenuje, pa i src == dst radi i
neuspelo čuvanje ne ostavlja polovičan fajl. `progress(urađeno, ukupno)` se
poziva iz istog thread-a; ako baci izuzetak (npr. Cancelled), posao se prekida.
"""

from __future__ import annotations

import os
import re
import shutil
from pathlib import Path
from typing import Callable, Iterable, Sequence

from applog import log
from i18n import t

Progress = Callable[[int, int], None] | None

LEVELS = ("niska", "srednja", "jaka")
# nivo -> (slike iznad ovog DPI-ja se smanjuju, ciljni DPI, JPEG kvalitet); None = bez diranja slika
_IMAGE_RULES = {"niska": None, "srednja": (200, 150, 75), "jaka": (120, 96, 55)}


class ToolError(Exception):
    pass


class Cancelled(Exception):
    pass


# ---------------------------------------------------------------- pomoćno

def _open(src: str | Path, restricted_ok: bool = False):
    """PDF za obradu. PDF zaštićen samo lozinkom vlasnika (otvara se, ali zabranjuje štampu,
    kopiranje ili izmene) odbija se, osim kad je restricted_ok: nova kopija bi bila bez
    zaštite, a to je zaobilaženje ograničenja (skidanje traži lozinku vlasnika, kartica Zaštita)."""
    import pymupdf

    src = Path(src)
    try:  # iz memorije, da fajl ne ostane zaključan pa može da se sačuva preko sebe
        doc = pymupdf.open(stream=src.read_bytes())
    except Exception as e:
        raise ToolError(t("Ne mogu da otvorim „{name}“: {err}", name=src.name, err=e)) from e
    if not doc.is_pdf:
        doc.close()
        raise ToolError(t("„{name}“ nije PDF.", name=src.name))
    if doc.needs_pass:
        doc.close()
        raise ToolError(t("„{name}“ je zaštićen lozinkom. Prvo ukloni lozinku.", name=src.name))
    if not restricted_ok and (doc.metadata or {}).get("encryption"):
        doc.close()
        raise ToolError(t("„{name}“ je zaštićen (ograničene su štampa, kopiranje ili izmene), a nova kopija "
                          "bi bila bez te zaštite. Prvo ukloni zaštitu u kartici Zaštita.", name=src.name))
    return doc


def _save(doc, dst: str | Path, **opts) -> Path:
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(f"~kf{os.getpid()}_{dst.name}")
    opts = {"garbage": 3, "deflate": True, **opts}
    try:
        doc.save(tmp, **opts)
        os.replace(tmp, dst)
    except Exception as e:
        tmp.unlink(missing_ok=True)
        if isinstance(e, PermissionError):
            raise ToolError(t("Ne mogu da sačuvam „{name}“. Da li je fajl otvoren u drugom programu?",
                              name=dst.name)) from e
        raise
    return dst


def _tick(progress: Progress, done: int, total: int):
    if progress:
        progress(done, total)


def _check_pages(pages: Iterable[int], count: int) -> list[int]:
    out = [int(p) for p in pages]
    bad = [p for p in out if not 1 <= p <= count]
    if bad:
        raise ToolError(t("Strana {page} ne postoji (dokument ima {count}).", page=bad[0], count=count))
    if not out:
        raise ToolError(t("Nije izabrana nijedna strana."))
    return out


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    n = 1
    while (candidate := path.with_name(f"{path.stem} ({n}){path.suffix}")).exists():
        n += 1
    return candidate


def _fix_levels(toc: list) -> list:
    """Posle izbacivanja stavki nivo sme da raste najviše za 1, inače set_toc puca."""
    prev = 0
    for e in toc:
        e[0] = prev = max(1, min(e[0], prev + 1))
    return toc


def page_count(src: str | Path) -> int:
    doc = _open(src, restricted_ok=True)
    try:
        return doc.page_count
    finally:
        doc.close()


def parse_ranges(spec: str, count: int) -> list[tuple[int, int]]:
    """„1-3, 5, 8-“ -> [(1, 3), (5, 5), (8, count)]. Prihvata i „–“ i „;“."""
    out = []
    for part in re.split(r"[,;]", spec.replace("–", "-").replace("—", "-")):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d*)\s*-\s*(\d*)|(\d+)", part)
        if not m or (m.group(3) is None and not (m.group(1) or m.group(2))):
            raise ToolError(t("Ne razumem „{part}“. Primer: 1-3, 5, 8-", part=part))
        if m.group(3):
            a = b = int(m.group(3))
        else:
            a = int(m.group(1)) if m.group(1) else 1
            b = int(m.group(2)) if m.group(2) else count
        if a > b:
            a, b = b, a
        if a < 1 or b > count:
            raise ToolError(t("Opseg „{part}“ izlazi iz dokumenta (strane 1–{count}).", part=part, count=count))
        out.append((a, b))
    if not out:
        raise ToolError(t("Upiši strane, npr. 1-3, 5, 8-"))
    return out


def parse_pages(spec: str, count: int) -> list[int]:
    """„1-3, 5“ -> [1, 2, 3, 5] (redosled kako je upisan, bez ponavljanja)."""
    seen: dict[int, None] = {}
    for a, b in parse_ranges(spec, count):
        for p in range(a, b + 1):
            seen.setdefault(p)
    return list(seen)


def human_size(n: int) -> str:
    for unit in ("B", "KB", "MB"):
        if n < 1024 or unit == "MB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}".replace(".", ",")
        n /= 1024
    return ""


# ---------------------------------------------------------------- spajanje i deljenje

def merge(files: Sequence[str | Path], dst: str | Path, bookmarks: bool = True,
          progress: Progress = None) -> Path:
    """Spaja PDF-ove redom. Svaki fajl dobija obeleživač sa svojim imenom, a
    njegovi postojeći obeleživači idu ispod njega."""
    import pymupdf

    files = [Path(f) for f in files]
    if len(files) < 2:
        raise ToolError(t("Za spajanje izaberi bar dva PDF-a."))
    out = pymupdf.open()
    toc = []
    try:
        for i, f in enumerate(files):
            src = _open(f)
            try:
                start = out.page_count
                out.insert_pdf(src)
                if bookmarks:
                    toc.append([1, f.stem, start + 1])
                    toc += [[lvl + 1, title, max(page, 1) + start] for lvl, title, page, *_ in src.get_toc()]
            finally:
                src.close()
            _tick(progress, i + 1, len(files))
        if bookmarks:
            out.set_toc(_fix_levels(toc))
        return _save(out, dst)
    finally:
        out.close()


def _write_parts(src: Path, parts: list[list[int]], out_dir: str | Path | None, progress: Progress) -> list[Path]:
    import pymupdf

    out_dir = Path(out_dir) if out_dir else src.parent
    doc = _open(src)
    result = []
    try:
        for i, pages in enumerate(parts):
            part = pymupdf.open()
            try:
                for p in pages:
                    part.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
                label = f"{pages[0]}" if len(pages) == 1 else f"{pages[0]}-{pages[-1]}"
                result.append(_save(part, unique_path(out_dir / f"{src.stem}_{label}.pdf")))
            finally:
                part.close()
            _tick(progress, i + 1, len(parts))
    finally:
        doc.close()
    return result


def split_every(src: str | Path, n: int, out_dir: str | Path | None = None, progress: Progress = None) -> list[Path]:
    """Deli na delove od po n strana: ime_1-3.pdf, ime_4-6.pdf…"""
    src, n = Path(src), int(n)
    if n < 1:
        raise ToolError(t("Broj strana po delu mora biti bar 1."))
    count = page_count(src)
    parts = [list(range(a, min(a + n, count + 1))) for a in range(1, count + 1, n)]
    return _write_parts(src, parts, out_dir, progress)


def split_ranges(src: str | Path, ranges: str | Sequence[tuple[int, int]], out_dir: str | Path | None = None,
                 progress: Progress = None) -> list[Path]:
    """Svaki opseg postaje poseban fajl. ranges je „1-3, 4-8, 9-“ ili [(1, 3), (4, 8)]."""
    src = Path(src)
    count = page_count(src)
    if isinstance(ranges, str):
        ranges = parse_ranges(ranges, count)
    parts = []
    for a, b in ranges:
        _check_pages((a, b), count)
        parts.append(list(range(min(a, b), max(a, b) + 1)))
    return _write_parts(src, parts, out_dir, progress)


# ---------------------------------------------------------------- strane

def rebuild(src: str | Path, plan: Sequence[tuple[int, int]], dst: str | Path, progress: Progress = None) -> Path:
    """Opšti alat za mrežu strana: plan je lista (strana, dodatna rotacija) u
    novom redosledu. Strane koje nisu u planu se izbacuju."""
    doc = _open(src)
    try:
        pages = _check_pages((p for p, _ in plan), doc.page_count)
        doc.select([p - 1 for p in pages])
        seen: set[int] = set()
        for i in range(doc.page_count):  # ponovljena strana je isti objekat: pravimo pravu kopiju
            if doc[i].xref in seen:
                doc.fullcopy_page(i, i)
                doc.delete_page(i + 1)
            seen.add(doc[i].xref)
        for i, (_, angle) in enumerate(plan):
            if angle % 360:
                page = doc[i]
                page.set_rotation((page.rotation + angle) % 360)
            _tick(progress, i + 1, len(plan))
        # posle select-a obeleživači mogu da pokazuju na nepostojeće strane
        try:
            doc.set_toc(_fix_levels([e for e in doc.get_toc() if 1 <= e[2] <= doc.page_count]))
        except Exception:
            log.exception("Obeleživači nisu sačuvani")
        return _save(doc, dst)
    finally:
        doc.close()


def extract(src: str | Path, pages: Sequence[int], dst: str | Path, progress: Progress = None) -> Path:
    return rebuild(src, [(p, 0) for p in pages], dst, progress)


def reorder(src: str | Path, order: Sequence[int], dst: str | Path, progress: Progress = None) -> Path:
    return rebuild(src, [(p, 0) for p in order], dst, progress)


def delete_pages(src: str | Path, pages: Iterable[int], dst: str | Path | None = None,
                 progress: Progress = None) -> Path:
    """Bez dst menja sam src."""
    count = page_count(src)
    drop = set(_check_pages(pages, count))
    keep = [p for p in range(1, count + 1) if p not in drop]
    if not keep:
        raise ToolError(t("Ne mogu da obrišem sve strane."))
    return rebuild(src, [(p, 0) for p in keep], dst or src, progress)


def rotate_pages(src: str | Path, pages: Iterable[int] | None, angle: int, dst: str | Path | None = None,
                 progress: Progress = None) -> Path:
    """Rotira strane za angle (90, -90, 180…). pages=None znači sve. Bez dst menja src."""
    if angle % 90:
        raise ToolError(t("Rotacija mora biti umnožak od 90°."))
    count = page_count(src)
    chosen = set(_check_pages(pages, count)) if pages is not None else set(range(1, count + 1))
    plan = [(p, angle if p in chosen else 0) for p in range(1, count + 1)]
    return rebuild(src, plan, dst or src, progress)


def thumbnail_png(doc, page_no: int, width: int, rotation: int = 0) -> bytes:
    """PNG sličica strane (page_no od 1) za mrežu; doc je već otvoren pymupdf.Document."""
    import pymupdf

    page = doc[page_no - 1]
    rect = page.rect  # već uzima u obzir rotaciju strane
    zoom = width / max(rect.width, rect.height)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom).prerotate(rotation), alpha=False)
    return pix.tobytes("png")


# ---------------------------------------------------------------- smanjivanje

def compress(src: str | Path, dst: str | Path, level: str = "srednja", progress: Progress = None) -> tuple[int, int]:
    """Smanjuje PDF i vraća (stara, nova) veličina u bajtovima. Ako ne uspe da
    ga smanji, u dst kopira original, pa je nova veličina jednaka staroj."""
    if level not in LEVELS:
        raise ToolError(t("Nepoznat nivo smanjivanja: {level}", level=level))
    src, dst = Path(src), Path(dst)
    old = src.stat().st_size
    doc = _open(src)
    tmp = dst.with_name(f"~kfc{os.getpid()}_{dst.name}")
    try:
        _tick(progress, 0, 3)
        rule = _IMAGE_RULES[level]
        if rule:
            threshold, target, quality = rule
            try:
                _shrink_images(doc, threshold, target, quality)
            except Exception:  # npr. nema Pillow-a: MuPDF ume bar na pola, četvrtinu…
                log.exception("Ručno smanjivanje slika nije uspelo, koristim rewrite_images")
                doc.rewrite_images(dpi_threshold=threshold, dpi_target=target, quality=quality, bitonal=False)
        _tick(progress, 1, 3)
        if level != "niska":
            try:
                doc.subset_fonts()
            except Exception:
                log.exception("subset_fonts nije uspeo")
        if level == "jaka":  # ugrađene sličice strana su višak
            try:
                doc.scrub(metadata=False, xml_metadata=False, javascript=False, attached_files=False,
                          embedded_files=False, thumbnails=True, reset_fields=False, reset_responses=False,
                          clean_pages=False, hidden_text=False, redactions=False, remove_links=False)
            except Exception:
                log.exception("scrub nije uspeo")
        _tick(progress, 2, 3)
        _save(doc, tmp, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True,
              use_objstms=1)
    finally:
        doc.close()
    new = tmp.stat().st_size
    if new >= old:
        tmp.unlink(missing_ok=True)
        if src.resolve() != dst.resolve():
            shutil.copyfile(src, dst)
        new = old
    else:
        os.replace(tmp, dst)
    _tick(progress, 3, 3)
    return old, new


def _shrink_images(doc, threshold: int, target: int, quality: int) -> int:
    """Slike koje se prikazuju gušće od threshold dpi umanjuje tačno na target dpi
    (rewrite_images ume samo dvostruko, četvorostruko…) i čuva kao JPEG. Slike sa
    providnošću i crno-bele maske ne dira. Vraća broj promenjenih slika."""
    import io
    import math

    import pymupdf
    from PIL import Image

    dpi: dict[int, float] = {}       # xref -> najmanja gustina na kojoj se slika prikazuje
    where: dict[int, int] = {}       # xref -> strana na kojoj je
    skip: set[int] = set()
    for page in doc:
        for xref, smask, _w, _h, bpc, *_ in page.get_images(full=True):
            if smask or bpc == 1:
                skip.add(xref)
        for info in page.get_image_info(xrefs=True):
            xref = info.get("xref", 0)
            a, b, c, d = info["transform"][:4]
            sx, sy = math.hypot(a, b), math.hypot(c, d)
            if not xref or sx < 1 or sy < 1:
                continue
            here = min(info["width"] * 72 / sx, info["height"] * 72 / sy)
            dpi[xref] = min(dpi.get(xref, here), here)
            where.setdefault(xref, page.number)
    changed = 0
    for xref, d in dpi.items():
        if xref in skip or d <= threshold:
            continue
        pix = pymupdf.Pixmap(doc, xref)
        if pix.alpha:
            continue
        if pix.n == 4:
            pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
        if pix.n not in (1, 3):
            continue
        f = target / d
        size = (max(1, round(pix.width * f)), max(1, round(pix.height * f)))
        img = Image.frombytes("RGB" if pix.n == 3 else "L", (pix.width, pix.height), pix.samples)
        buf = io.BytesIO()
        img.resize(size, Image.LANCZOS).save(buf, "JPEG", quality=quality, optimize=True)
        if buf.tell() >= len(doc.xref_stream_raw(xref) or b""):
            continue  # ništa ne bi uštedeli
        doc[where[xref]].replace_image(xref, stream=buf.getvalue())
        changed += 1
    return changed
