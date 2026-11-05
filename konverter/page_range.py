"""Izbor strana: „1-5, 8, 10-“ -> indeksi strana, i isecanje PDF-a na te strane.

    parse_range("1-3, 8", 10)        -> [0, 1, 2, 7]   (indeksi od 0, sortirani, bez duplikata)
    check("1-3, x")                  -> poruka o grešci ili None
    extract_pages(pdf, [0, 2], dst)  -> dst

Brojevi strana se uvek odnose na strane PDF-a: za Word/PowerPoint/Excel to su
strane PDF-a koji nastaje konverzijom (skriveni slajdovi se ne broje).
"""

from __future__ import annotations

import contextlib
import os
import re
import shutil
import tempfile
from pathlib import Path

from i18n import t

_ALL_WORDS = {"", "sve", "all", "*"}
_DASH = "-–—"
_PART = re.compile(rf"^(\d+)?\s*[{_DASH}]\s*(\d+)?$|^(\d+)$")


class PageRangeError(ValueError):
    pass


def is_all(text: str | None) -> bool:
    return text is None or text.strip().lower() in _ALL_WORDS | {t("sve").lower()}


def parse_spec(text: str | None) -> list[tuple[int | None, int | None]] | None:
    """Samo sintaksa, bez broja strana: [(od, do)], gde je None otvoren kraj. None = sve strane."""
    if is_all(text):
        return None
    parts = [p.strip() for p in re.split(r"[,;]", text) if p.strip()]
    if not parts:
        raise PageRangeError(t("Upiši strane, npr. 1-5, 8, 10-"))
    spec = []
    for part in parts:
        m = _PART.match(part)
        if not m or (m.group(3) is None and m.group(1) is None and m.group(2) is None):
            raise PageRangeError(t("„{part}“ nije broj strane ni opseg. Primer: 1-5, 8, 10-", part=part))
        if m.group(3) is not None:
            a = b = int(m.group(3))
        else:
            a = int(m.group(1)) if m.group(1) else None
            b = int(m.group(2)) if m.group(2) else None
        if a == 0 or b == 0:
            raise PageRangeError(t("Strane se broje od 1."))
        if a is not None and b is not None and a > b:
            raise PageRangeError(t("Opseg „{part}“ je obrnut. Napiši „{b}-{a}“.", part=part, a=a, b=b))
        spec.append((a, b))
    return spec


def parse_range(text: str | None, page_count: int) -> list[int]:
    """Indeksi strana (od 0), sortirani i bez duplikata. Prazno ili „sve“ = sve strane."""
    spec = parse_spec(text)
    if spec is None:
        return list(range(page_count))
    pages: set[int] = set()
    for a, b in spec:
        first, last = a or 1, b or page_count
        if first > page_count or last > page_count:
            bad = first if first > page_count else last
            raise PageRangeError(t("Strana {n} ne postoji, poslednja je {count}.", n=bad, count=page_count))
        pages.update(range(first - 1, last))
    if not pages:
        raise PageRangeError(t("Dokument nema nijednu stranu."))
    return sorted(pages)


def check(text: str | None, page_count: int | None = None) -> str | None:
    """Poruka o grešci za polje u interfejsu ili None kad je unos ispravan."""
    try:
        if page_count is None:
            parse_spec(text)
        else:
            parse_range(text, page_count)
    except PageRangeError as e:
        return str(e)
    return None


def format_range(pages: list[int], page_count: int | None = None) -> str:
    """[0, 1, 2, 7] -> „1-3, 8“; sve strane -> „sve“."""
    pages = sorted(set(pages))
    if not pages or (page_count is not None and pages == list(range(page_count))):
        return t("sve")
    runs, start = [], pages[0]
    for prev, cur in zip(pages, pages[1:] + [None]):
        if cur != prev + 1:
            runs.append(f"{start + 1}" if start == prev else f"{start + 1}-{prev + 1}")
            start = cur
    return ", ".join(runs)


def normalize(text: str | None) -> str:
    """Uredan zapis za kolonu u listi: „8,1-3“ -> „1-3, 8“, „sve“ -> "". Greška -> PageRangeError."""
    spec = parse_spec(text)
    if spec is None:
        return ""
    if any(a is None or b is None for a, b in spec):
        return ", ".join(f"{a or ''}-{b or ''}" if a != b else str(a) for a, b in spec)
    return format_range([i for a, b in spec for i in range(a - 1, b)])


# ---------------------------------------------------------------- PDF

def _long(path: Path) -> str:
    s = str(Path(path).resolve())
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


def _open(pdf: str | Path):
    import pymupdf

    # Čitamo bajtove: radi i sa dugim putanjama, a fajl ostaje slobodan za zamenu
    try:
        with open(_long(Path(pdf)), "rb") as f:
            doc = pymupdf.open(stream=f.read(), filetype="pdf")
    except Exception as e:
        raise PageRangeError(t("Ne mogu da otvorim PDF: {err}", err=e)) from e
    if doc.needs_pass:
        doc.close()
        raise PageRangeError(t("PDF je zaštićen lozinkom."))
    return doc


def pdf_page_count(pdf: str | Path) -> int:
    doc = _open(pdf)
    try:
        return doc.page_count
    finally:
        doc.close()


def extract_pages(pdf: str | Path, pages: list[int], dst: str | Path) -> Path:
    """Novi PDF samo sa stranama `pages` (indeksi od 0). Linkovi i obeleživači koji
    vode na zadržane strane ostaju; oni ka izbačenim stranama nestaju. dst sme biti isti
    fajl kao pdf."""
    dst = Path(dst)
    doc = _open(pdf)
    try:
        n = doc.page_count
        pages = sorted(set(pages))
        if not pages:
            raise PageRangeError(t("Nije izabrana nijedna strana."))
        if pages[0] < 0 or pages[-1] >= n:
            bad = pages[-1] + 1 if pages[-1] >= n else pages[0] + 1
            raise PageRangeError(t("Strana {n} ne postoji, poslednja je {count}.", n=bad, count=n))
        if pages != list(range(n)):
            keep = _catalog_keys(doc)
            doc.select(pages)  # zadržava obeleživače i linkove ka preostalim stranama
            _restore_catalog(doc, keep)
        data = doc.tobytes(garbage=3, deflate=True)
    finally:
        doc.close()
    os.makedirs(_long(dst.parent), exist_ok=True)
    tmp = dst.with_name(f"~{os.getpid()}_{dst.name}")
    try:
        with open(_long(tmp), "wb") as f:
            f.write(data)
        os.replace(_long(tmp), _long(dst))
    except OSError:
        with contextlib.suppress(OSError):
            os.remove(_long(tmp))
        raise
    return dst


_KEPT = ("Metadata", "OutputIntents", "Lang", "ViewerPreferences")


def _catalog_keys(doc) -> dict:
    """Ključevi kataloga koje select() izbacuje, a nose PDF/A (XMP, OutputIntents) i jezik."""
    cat = doc.pdf_catalog()
    out = {}
    for key in _KEPT:
        kind, val = doc.xref_get_key(cat, key)
        if kind != "null":
            out[key] = val
    return out


def _restore_catalog(doc, keep: dict):
    cat = doc.pdf_catalog()
    for key, val in keep.items():
        if doc.xref_get_key(cat, key)[0] == "null":
            doc.xref_set_key(cat, key, val)
    # Struktura (tagovi) ne preživljava isecanje, pa PDF/A-xa postaje PDF/A-xb
    xmp = doc.get_xml_metadata() or ""
    fixed = re.sub(r"(pdfaid:conformance(?:>|=[\"'])\s*)[Aa]", r"\1B", xmp)
    if fixed != xmp:
        doc.set_xml_metadata(fixed)


def trim_pdf(pdf: str | Path, text: str | None) -> Path:
    """Office -> PDF: posle konverzije zadrži samo izabrane strane (na istom mestu)."""
    pdf = Path(pdf)
    if is_all(text):
        return pdf
    return extract_pages(pdf, parse_range(text, pdf_page_count(pdf)), pdf)


@contextlib.contextmanager
def selected_copy(src: str | Path, text: str | None):
    """PDF -> Word/PowerPoint/Excel: privremeni PDF samo sa izabranim stranama.
    Kad su izabrane sve strane, daje sam src."""
    src = Path(src)
    if is_all(text):
        yield src
        return
    work = Path(tempfile.mkdtemp(prefix="kf_str_"))
    try:
        # Isto ime kao original, za slučaj da ga konverzija upiše kao naslov dokumenta
        yield extract_pages(src, parse_range(text, pdf_page_count(src)), work / f"{src.stem[:80]}.pdf")
    finally:
        shutil.rmtree(work, ignore_errors=True)
