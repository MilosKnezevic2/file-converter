"""PDF -> Excel: tabele sa linijama i bez njih, tabele preko više strana.

    tables = list_tables(pdf)                     # pregled za izbor
    export(pdf, dst, selected=[0, 2], one_sheet=True)
    pdf_to_excel(src, dst, progress)              # isti potpis kao converter.pdf_to_excel

Tabele sa linijama nalazi PyMuPDF (find_tables). Tabele bez linija traže se po
poravnatim kolonama teksta, uz proveru da to nije običan pasus. Tabela koja se
nastavlja na sledećoj strani (iste kolone, ponovljeno zaglavlje) postaje jedna.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field, replace
from pathlib import Path
from statistics import median

from applog import log
from converter import ConversionError, _detect_decimal, _long, _to_number
from i18n import t

os.environ.setdefault("PYMUPDF_SUGGEST_LAYOUT_ANALYZER", "0")

_EDGE_ZONE = 0.08        # gornjih/donjih 8 % strane: zaglavlje i podnožje dokumenta
_MIN_TEXT_ROWS = 3       # tabela bez linija mora imati bar ovoliko redova sa 2+ ćelije
_LIST_MARK = re.compile(r"^([•◦▪▫■□●○·\-–—*]|\d{1,2}[.)]|[a-zA-Z][.)])$")
_LABEL = re.compile(r"^[^\d:]{1,25}:(\s+\S.*)?$")   # „Datum: 12.03.2024.“, „Broj:“
_PROSE_CHARS = 30        # red van tabele sa bar ovoliko znakova je tekst dokumenta (pasus)


@dataclass
class Table:
    pages: list[int]                     # strane od 1
    rows: list[list[str]]
    cols: list[tuple[float, float]]      # x-opseg svake kolone
    kind: str                            # "lines" | "text"
    top: float                           # y početka na prvoj strani
    bottom: float                        # y kraja na poslednjoj strani
    page_h: float = 842.0


@dataclass
class _Seg:
    x0: float
    x1: float
    text: str


@dataclass
class _Line:
    y0: float
    y1: float
    h: float
    segs: list[_Seg] = field(default_factory=list)

    @property
    def x0(self):
        return self.segs[0].x0

    @property
    def x1(self):
        return self.segs[-1].x1


# ---------------------------------------------------------------- javni ulaz

def list_tables(pdf: str | Path, progress=None) -> list[dict]:
    """Pregled pronađenih tabela: [{index, page, pages, rows, cols, kind, preview}]."""
    tables, _ = _analyze(Path(pdf), progress)
    return [{"index": i, "page": tb.pages[0], "pages": list(tb.pages), "rows": len(tb.rows),
             "cols": len(tb.cols), "kind": tb.kind, "preview": [list(r) for r in tb.rows[:4]]}
            for i, tb in enumerate(tables)]


def export(pdf: str | Path, dst: str | Path, selected: list[int] | None = None, one_sheet: bool = False,
           progress=None, page_numbers: list[int] | None = None) -> Path:
    """Upiše tabele u .xlsx. selected = indeksi iz list_tables (None = sve).
    Ako PDF nema nijednu tabelu, tekst svake strane ide u svoj list, podeljen u kolone.
    page_numbers: pravi broj strane originala za svaku stranu ovog PDF-a (kad je pdf
    kopija samo sa izabranim stranama), da imena listova odgovaraju originalu."""
    from openpyxl import Workbook

    src, dst = Path(pdf), Path(dst)
    tables, page_lines = _analyze(src, progress)
    if page_numbers:
        real = lambda p: page_numbers[p - 1] if 0 < p <= len(page_numbers) else p
        tables = [replace(tb, pages=[real(p) for p in tb.pages], rows=tb.rows) for tb in tables]
        page_lines = {real(p): lines for p, lines in page_lines.items()}
    if selected is not None:
        chosen = [tables[i] for i in dict.fromkeys(selected) if 0 <= i < len(tables)]
        if not chosen:
            raise ConversionError(t("Nije izabrana nijedna tabela."))
    else:
        chosen = tables

    wb = Workbook()
    wb.remove(wb.active)
    if chosen:
        decimal = _detect_decimal([c for tb in chosen for r in tb.rows for c in r])
        if one_sheet:
            _write_one_sheet(wb, chosen, decimal)
        else:
            _write_sheets(wb, chosen, decimal)
    elif not _write_text_pages(wb, page_lines):
        raise ConversionError(t("PDF ne sadrži tekst (verovatno je skeniran kao slika), "
                                "pa nema šta da se prebaci u Excel."))
    wb.save(_long(dst))
    log.info("PDF -> Excel: %s, tabela %d, jedan list: %s", src.name, len(chosen), one_sheet)
    return dst


def pdf_to_excel(src: Path, dst: Path, progress=None):
    """Zamena za converter.pdf_to_excel (isti potpis): sve tabele, svaka u svoj list."""
    export(src, dst, progress=progress)


# ---------------------------------------------------------------- analiza PDF-a

_cache: dict[tuple, tuple[list[Table], dict[int, list[_Line]]]] = {}


def _analyze(src: Path, progress=None):
    """Tabele i redovi teksta po stranama. Rezultat se pamti, pa export() posle
    list_tables() ne čita PDF ponovo."""
    try:
        st = os.stat(_long(src))
        key = (str(src.resolve()), st.st_mtime_ns, st.st_size)
    except OSError as e:
        raise ConversionError(t("Fajl ne postoji.")) from e
    if key in _cache:
        return _cache[key]

    doc = _open(src)
    try:
        import ocr

        scanned = set(ocr.structure_for(src))   # strane skena sa mrežom tabela iz strukture strane
    except Exception:
        scanned = set()
    tables: list[Table] = []
    page_lines: dict[int, list[_Line]] = {}
    free_lines: dict[int, list[_Line]] = {}
    sizes: dict[int, tuple[float, float]] = {}
    try:
        n = doc.page_count
        for i in range(n):
            page = doc[i]
            found, lines, free = _scan_page(page, i + 1, own_grid=i in scanned)
            tables += found
            page_lines[i + 1], free_lines[i + 1] = lines, free
            sizes[i + 1] = (page.rect.width, page.rect.height)
            if progress:
                progress(i + 1, n)
    finally:
        doc.close()

    tables = _merge_across_pages(tables, free_lines, sizes)
    _attach_continuations(tables, free_lines, sizes)
    _attach_headers(tables, free_lines, sizes)
    if _text_document(tables, free_lines):
        tables = []   # pismo, CV, sadržaj: „tabela“ od dve kolone je samo deo teksta
    if len(_cache) >= 4:
        _cache.pop(next(iter(_cache)))
    _cache[key] = (tables, page_lines)
    return tables, page_lines


def _open(src: Path):
    import pymupdf

    try:
        path = _long(src)
        doc = pymupdf.open(path) if path == str(src) else pymupdf.open(stream=Path(path).read_bytes(), filetype="pdf")
    except Exception as e:
        raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=e)) from e
    if doc.needs_pass:
        doc.close()
        raise ConversionError(t("PDF je zaštićen lozinkom."))
    if doc.page_count == 0:
        doc.close()
        raise ConversionError(t("PDF nema nijednu stranu."))
    return doc


def _scan_page(page, pno: int, own_grid: bool = False):
    """Vraća (tabele, svi redovi teksta, redovi teksta van tabela). own_grid: mrežu tabela je
    nacrtao OCR iz strukture strane (zaglavlje je već u njoj; red iznad je natpis, ne zaglavlje)."""
    import pymupdf

    W, H = page.rect.width, page.rect.height
    tables: list[Table] = []
    boxes: list = []
    try:
        found = page.find_tables(use_layout=False).tables
    except Exception:
        log.exception("find_tables nije uspeo na strani %d", pno)
        found = []
    for tab in found:
        rows = [[_cell(c) for c in r] for r in tab.extract()]
        cols = _lined_cols(tab)
        bbox = pymupdf.Rect(tab.bbox)
        hd = tab.header
        # Zaglavlje iznad linija koristimo samo ako se poklapa sa kolonama
        if not own_grid and hd.external and hd.names and len(hd.names) == len(cols) and sum(bool(_cell(x)) for x in hd.names) >= 2:
            rows.insert(0, [_cell(x) for x in hd.names])
            bbox |= pymupdf.Rect(hd.bbox)
        rows, cols = _drop_empty(rows, cols)
        if len(rows) < 2 or len(cols) < 2:
            continue
        boxes.append(bbox)
        tables.append(Table([pno], rows, cols, "lines", bbox.y0, bbox.y1, H))

    words = []
    for w in page.get_text("words"):
        cx, cy = (w[0] + w[2]) / 2, (w[1] + w[3]) / 2
        if not any(b.x0 <= cx <= b.x1 and b.y0 <= cy <= b.y1 for b in boxes):
            words.append(w)
    lines = _group_lines(words)
    text_tables, used = _text_tables(lines, pno, W, H)
    tables += text_tables
    tables.sort(key=lambda tb: (tb.top, tb.cols[0][0]))
    free = [ln for k, ln in enumerate(lines) if k not in used]
    return tables, lines, free


def _cell(value) -> str:
    if value is None:
        return ""
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in str(value).splitlines()]
    return "\n".join(ln for ln in lines if ln)


def _lined_cols(tab) -> list[tuple[float, float]]:
    spans: dict[int, tuple[float, float]] = {}
    for row in tab.rows:
        for j, c in enumerate(row.cells):
            if c:
                lo, hi = spans.get(j, (c[0], c[2]))
                spans[j] = (min(lo, c[0]), max(hi, c[2]))
    ncol = tab.col_count
    return [spans.get(j, (0.0, 0.0)) for j in range(ncol)]


def _drop_empty(rows, cols):
    rows = [r + [""] * (len(cols) - len(r)) for r in rows if any(r)]
    keep = [j for j in range(len(cols)) if any(r[j] for r in rows)]
    return [[r[j] for j in keep] for r in rows], [cols[j] for j in keep]


# ---------------------------------------------------------------- tabele bez linija

def _group_lines(words) -> list[_Line]:
    """Reči u vizuelne redove (po visini), a red u segmente razdvojene širokim razmakom."""
    words = sorted(words, key=lambda w: ((w[1] + w[3]) / 2, w[0]))
    rows: list[list] = []
    for w in words:
        mid, h = (w[1] + w[3]) / 2, w[3] - w[1]
        if rows:
            last = rows[-1]
            lmid = sum((x[1] + x[3]) / 2 for x in last) / len(last)
            lh = min(x[3] - x[1] for x in last)
            if abs(mid - lmid) <= 0.5 * min(h, lh):
                last.append(w)
                continue
        rows.append([w])

    lines: list[_Line] = []
    for ws in rows:
        ws.sort(key=lambda w: w[0])
        h = median(w[3] - w[1] for w in ws)
        gap = max(0.55 * h, 3.0)  # razmak između reči je ~0,3 visine slova, između kolona više
        ln = _Line(min(w[1] for w in ws), max(w[3] for w in ws), h)
        for w in ws:
            if ln.segs and w[0] - ln.segs[-1].x1 <= gap:
                s = ln.segs[-1]
                s.x1, s.text = max(s.x1, w[2]), f"{s.text} {w[4]}"
            else:
                ln.segs.append(_Seg(w[0], w[2], w[4]))
        lines.append(ln)
    return lines


def _text_tables(lines: list[_Line], pno: int, W: float, H: float):
    """Nizovi uzastopnih redova sa 2+ segmenta čije se kolone poklapaju."""
    tables: list[Table] = []
    used: set[int] = set()
    k = 0
    while k < len(lines):
        if len(lines[k].segs) < 2:
            k += 1
            continue
        region = [k]
        j = k + 1
        while j < len(lines):
            prev, ln = lines[region[-1]], lines[j]
            if ln.y0 - prev.y1 > 1.6 * max(prev.h, ln.h):
                break
            if len(ln.segs) < 2:
                core = [lines[i] for i in region if len(lines[i].segs) >= 2]
                left, right = min(c.x0 for c in core), max(c.x1 for c in core)
                # uzak red unutar tabele (prelomljena ćelija, naslov grupe) sme, pasus ne
                if ln.x1 - ln.x0 > 0.45 * (right - left) or ln.x0 < left - 2 or ln.x1 > right + 2:
                    break
            region.append(j)
            j += 1
        while len(lines[region[-1]].segs) < 2:
            region.pop()
        tb = _region_table([lines[i] for i in region], pno, H)
        if tb is None and len(region) > _MIN_TEXT_ROWS:
            tb = _region_table([lines[i] for i in region[1:]], pno, H)  # prvi red je možda naslov/pasus
            if tb is not None:
                region = region[1:]
        if tb is not None:
            tables.append(tb)
            used.update(region)
            k = region[-1] + 1
        else:
            k += 1
    return tables, used


def _columns(core: list[_Line]) -> list[tuple[float, float]]:
    """Kolone = x-opsezi koje pokriva bar jedan segment; između njih je razmak u svim redovima."""
    spans = sorted((s.x0, s.x1) for ln in core for s in ln.segs)
    cols: list[list[float]] = []
    for x0, x1 in spans:
        if cols and x0 <= cols[-1][1] + 0.5:
            cols[-1][1] = max(cols[-1][1], x1)
        else:
            cols.append([x0, x1])
    return [(a, b) for a, b in cols]


def _region_table(region: list[_Line], pno: int, H: float) -> Table | None:
    core = [ln for ln in region if len(ln.segs) >= 2]
    if len(core) < _MIN_TEXT_ROWS:
        return None
    cols = _columns(core)
    if len(core) >= 4:  # zaglavlje sa ćelijom preko dve kolone ne sme da ih spoji
        alt = _columns(core[1:])
        if len(alt) > len(cols):
            cols = alt
    if len(cols) < 2:
        return None

    rows: list[list[str]] = []
    for ln in region:
        cells = [""] * len(cols)
        for s in ln.segs:
            j = _col_of(s, cols)
            cells[j] = f"{cells[j]} {s.text}".strip()
        filled = [j for j, c in enumerate(cells) if c]
        # nastavak prelomljene ćelije ide u red iznad
        if (len(ln.segs) == 1 and rows and filled and filled[0] > 0 and rows[-1][filled[0]]
                and _to_number(cells[filled[0]], ".") is None and _to_number(rows[-1][filled[0]], ".") is None):
            rows[-1][filled[0]] += "\n" + cells[filled[0]]
            continue
        rows.append(cells)
    rows, cols = _drop_empty(rows, cols)
    if len(cols) < 2 or not _looks_like_table(rows):
        return None
    return Table([pno], rows, cols, "text", region[0].y0, region[-1].y1, H)


def _col_of(s: _Seg, cols) -> int:
    best, best_ov = 0, -1.0
    for j, (a, b) in enumerate(cols):
        ov = min(b, s.x1) - max(a, s.x0)
        if ov > best_ov:
            best, best_ov = j, ov
    if best_ov > 0:
        return best
    mid = (s.x0 + s.x1) / 2
    return min(range(len(cols)), key=lambda j: abs((cols[j][0] + cols[j][1]) / 2 - mid))


def _is_numeric(s: str) -> bool:
    s = s.strip().rstrip("%").strip()
    return bool(s) and (_to_number(s, ",") is not None or _to_number(s, ".") is not None)


def _looks_like_table(rows: list[list[str]]) -> bool:
    """Odbacuje pasuse i tekst u dve kolone (novinski prelom): u tabeli su ćelije
    kratke, popunjene i često brojevi."""
    multi = [r for r in rows if sum(bool(c) for c in r) >= 2]
    if len(multi) < _MIN_TEXT_ROWS:
        return False
    cells = [c for r in rows for c in r]
    filled = [c for c in cells if c]
    if len(filled) < 0.5 * len(cells):
        return False
    numeric = sum(_is_numeric(c) for c in filled) / len(filled)
    words = sum(len(c.split()) for c in filled) / len(filled)
    if words > 4 and numeric < 0.1:
        return False
    ncols = len(rows[0])
    # Nabrajanje: kolona samih oznaka („•“, „1.“, „a)“), bez zaglavlja i bez brojeva
    for j in range(ncols):
        col = [r[j] for r in rows if r[j]]
        if numeric < 0.15 and col and all(_LIST_MARK.match(c) for c in col):
            return False
    if ncols == 2:
        cols = [[r[j] for r in rows if r[j]] for j in range(2)]
        # Kolona „Oznaka: vrednost“ (zaglavlje pisma: „Datum: …“, „Broj: …“) je spisak, ne tabela
        if any(col and sum(bool(_LABEL.match(c)) for c in col) >= 0.6 * len(col) for col in cols):
            return False
        # Kratka oznaka levo i rečenica desno (CV: godine pa opis) bez brojeva je tekst
        avg = [sum(len(c.split()) for c in col) / max(1, len(col)) for col in cols]
        if max(avg) >= 4 and numeric < 0.15:
            return False
    return numeric >= 0.15 or ncols >= 3 or len(multi) >= 4


def _text_document(tables: list[Table], free: dict[int, list[_Line]]) -> bool:
    """Dokument je tekst (pismo, CV, sadržaj + poglavlja) kad su sve „tabele“ bez linija,
    sa dve kolone, a van njih ima više redova pasusa nego redova tabela. Tada se
    izvozi sav tekst, umesto da se sve osim te „tabele“ izgubi."""
    if not tables or any(tb.kind != "text" or len(tb.cols) > 2 for tb in tables):
        return False
    prose = sum(1 for lines in free.values() for ln in lines
                if len(" ".join(s.text for s in ln.segs)) >= _PROSE_CHARS)
    return prose >= sum(len(tb.rows) for tb in tables)


# ---------------------------------------------------------------- tabela preko više strana

def _merge_across_pages(tables: list[Table], free: dict[int, list[_Line]], sizes) -> list[Table]:
    out: list[Table] = []
    by_page: dict[int, list[Table]] = {}
    for tb in tables:
        by_page.setdefault(tb.pages[0], []).append(tb)
    for tb in tables:
        prev = out[-1] if out else None
        if (prev is not None and tb.pages[0] == prev.pages[-1] + 1
                and tb is min(by_page[tb.pages[0]], key=lambda x: x.top)
                and _continues(prev, tb, free, sizes)):
            body = tb.rows[1:] if _norm(tb.rows[0]) == _norm(prev.rows[0]) else tb.rows
            prev.rows.extend(body)
            prev.pages.append(tb.pages[0])
            prev.bottom = tb.bottom
            continue
        out.append(tb)
    return out


def _continues(a: Table, b: Table, free, sizes) -> bool:
    if len(a.cols) != len(b.cols):
        return False
    H_a, H_b = sizes[a.pages[-1]][1], sizes[b.pages[0]][1]
    if a.bottom < 0.6 * H_a or b.top > 0.4 * H_b:
        return False
    # između kraja jedne i početka druge sme da stoji samo zaglavlje/podnožje strane
    if any(ln.y0 > a.bottom - 1 and ln.y1 < H_a * (1 - _EDGE_ZONE) for ln in free[a.pages[-1]]):
        return False
    if any(ln.y1 < b.top + 1 and ln.y0 > H_b * _EDGE_ZONE for ln in free[b.pages[0]]):
        return False
    for (a0, a1), (b0, b1) in zip(a.cols, b.cols):
        ov = min(a1, b1) - max(a0, b0)
        if ov < 0.3 * max(1.0, min(a1 - a0, b1 - b0)):
            return False
    return True


def _fit_row(ln: _Line, cols) -> list[str] | None:
    """Red teksta raspoređen po kolonama tabele ili None ako ne liči na red te tabele
    (izlazi van tabele ili jedan segment prekriva više kolona, kao pasus)."""
    left, right = cols[0][0], cols[-1][1]
    if ln.x0 < left - 12 or ln.x1 > right + 40:
        return None
    cells = [""] * len(cols)
    for s in ln.segs:
        spans = [j for j, (a, b) in enumerate(cols) if min(b, s.x1) - max(a, s.x0) > 0.3 * min(b - a, s.x1 - s.x0)]
        if len(spans) > 1:
            return None
        j = spans[0] if spans else _col_of(s, cols)
        cells[j] = f"{cells[j]} {s.text}".strip()
    return cells


def _attach_continuations(tables: list[Table], free: dict[int, list[_Line]], sizes):
    """Poslednji redovi tabele preneti na sledeću stranu (1–2 reda nisu dovoljni da se
    tu prepoznaju kao tabela) dodaju se tabeli, umesto da tiho nestanu."""
    for tb in tables:
        last, nxt = tb.pages[-1], tb.pages[-1] + 1
        if nxt not in free:
            continue
        H_a, H_b = sizes[last][1], sizes[nxt][1]
        if tb.bottom < 0.6 * H_a:
            continue
        if any(o is not tb and o.pages[-1] == last and o.bottom > tb.bottom for o in tables):
            continue   # ispod nje na istoj strani ima još jedna tabela
        if any(ln.y0 > tb.bottom - 1 and ln.y1 < H_a * (1 - _EDGE_ZONE) for ln in free[last]):
            continue
        first_top = min((o.top for o in tables if o.pages[0] == nxt), default=H_b)
        cands = sorted((ln for ln in free[nxt] if ln.y1 <= first_top + 1 and ln.y0 > H_b * _EDGE_ZONE),
                       key=lambda ln: ln.y0)
        rows: list[tuple[_Line, list[str]]] = []
        for ln in cands:
            if rows and ln.y0 - rows[-1][0].y1 > 1.6 * max(rows[-1][0].h, ln.h):
                break
            cells = _fit_row(ln, tb.cols)
            if cells is None:
                break
            rows.append((ln, cells))
        if not rows or rows[0][0].y0 > 0.4 * H_b or sum(bool(c) for c in rows[0][1]) < min(2, len(tb.cols)):
            continue
        for ln, cells in rows:
            filled = [j for j, c in enumerate(cells) if c]
            # nastavak prelomljene ćelije (jedan segment, tekst) ide u red iznad
            if (len(filled) == 1 and filled[0] > 0 and tb.rows and tb.rows[-1][filled[0]]
                    and not _is_numeric(cells[filled[0]])):
                tb.rows[-1][filled[0]] += "\n" + cells[filled[0]]
            else:
                tb.rows.append(cells)
            free[nxt].remove(ln)
        tb.pages.append(nxt)
        tb.bottom = rows[-1][0].y1


def _attach_headers(tables: list[Table], free: dict[int, list[_Line]], sizes):
    """Word često ostavi red zaglavlja na dnu strane, a podatke prenese na sledeću:
    takvo zaglavlje (1 red, ne prepoznaje se kao tabela) postaje prvi red tabele."""
    for tb in tables:
        p, prev = tb.pages[0], tb.pages[0] - 1
        if prev not in free or not tb.rows:
            continue
        H_a, H_b = sizes[prev][1], sizes[p][1]
        if tb.top > 0.4 * H_b or any(ln.y1 < tb.top + 1 and ln.y0 > H_b * _EDGE_ZONE for ln in free[p]):
            continue
        if not any(_is_numeric(c) for c in tb.rows[0] if c):
            continue   # tabela već ima zaglavlje
        above = max((o.bottom for o in tables if o.pages[-1] == prev), default=0.0)
        body = sorted((ln for ln in free[prev] if ln.y1 < H_a * (1 - _EDGE_ZONE) and ln.y0 > above),
                      key=lambda ln: ln.y0)
        tail: list[tuple[_Line, list[str]]] = []
        for ln in reversed(body[-3:]):
            if tail and tail[0][0].y0 - ln.y1 > 1.6 * max(tail[0][0].h, ln.h):
                break
            cells = _fit_row(ln, tb.cols)
            if cells is None:
                break
            tail.insert(0, (ln, cells))
        while tail and (sum(bool(c) for c in tail[0][1]) < 2 or any(_is_numeric(c) for c in tail[0][1] if c)):
            tail.pop(0)   # prvi red mora biti zaglavlje: bar dve ćelije, bez brojeva
        if not tail or tail[0][0].y0 < 0.6 * H_a:
            continue
        tb.rows[0:0] = [cells for _, cells in tail]
        for ln, _ in tail:
            free[prev].remove(ln)
        tb.pages.insert(0, prev)
        tb.top = tail[0][0].y0


def _has_header(tb: Table) -> bool:
    """Prvi red je zaglavlje samo ako u njemu nema brojeva (inače je to red podataka)."""
    return bool(tb.rows) and not any(_is_numeric(c) for c in tb.rows[0] if c)


def _norm(row: list[str]) -> str:
    return "|".join(re.sub(r"\s+", " ", c).strip().lower() for c in row)


# ---------------------------------------------------------------- upis u Excel

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="BFBFBF")
    return {
        "head_font": Font(bold=True, color="FFFFFF"),
        "head_fill": PatternFill("solid", fgColor="2F5597"),
        "border": Border(left=thin, right=thin, top=thin, bottom=thin),
        "align": Alignment(vertical="top", wrap_text=True),
        "title_font": Font(bold=True, size=12, color="1F2D4D"),
    }


def _sheet_name(base: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "-", base)[:31].strip() or "List"
    name, n = base, 2
    while name.lower() in used:
        suffix = f" ({n})"
        name = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(name.lower())
    return name


def _table_label(tb: Table) -> str:
    if len(tb.pages) == 1:
        return t("strana {p}", p=tb.pages[0])
    return t("strane {a}–{b}", a=tb.pages[0], b=tb.pages[-1])


def _write_table(ws, tb: Table, start_row: int, decimal: str, st) -> int:
    """Upiše tabelu od reda start_row; vraća prvi slobodan red."""
    r = start_row
    header = _has_header(tb)
    for i, row in enumerate(tb.rows):
        head = i == 0 and header
        for j, val in enumerate(row, start=1):
            cell = ws.cell(row=r, column=j)
            num = _number(val, decimal) if not head else None
            if num is None:
                cell.value = val
            else:
                cell.value, fmt = num
                if fmt:
                    cell.number_format = fmt
            cell.border, cell.alignment = st["border"], st["align"]
            if head:
                cell.font, cell.fill = st["head_font"], st["head_fill"]
        r += 1
    return r


def _write_sheets(wb, tables: list[Table], decimal: str):
    st = _styles()
    used: set[str] = set()
    per_page: dict[int, int] = {}
    for tb in tables:
        p = tb.pages[0]
        per_page[p] = per_page.get(p, 0) + 1
        if len(tb.pages) == 1:
            base = t("Strana {p} - T{n}", p=p, n=per_page[p])
        else:
            base = t("Strane {a}-{b} - T{n}", a=p, b=tb.pages[-1], n=per_page[p])
        ws = wb.create_sheet(_sheet_name(base, used))
        _write_table(ws, tb, 1, decimal, st)
        if _has_header(tb):
            ws.freeze_panes = "A2"
        _autofit(ws)


def _write_one_sheet(wb, tables: list[Table], decimal: str):
    st = _styles()
    ws = wb.create_sheet(_sheet_name(t("Tabele"), set()))
    titles: set[int] = set()
    r = 1
    for n, tb in enumerate(tables, start=1):
        if n > 1:
            r += 1  # prazan red između tabela
        ws.cell(row=r, column=1, value=t("Tabela {n} — {gde}", n=n, gde=_table_label(tb))).font = st["title_font"]
        titles.add(r)
        r = _write_table(ws, tb, r + 1, decimal, st)
    _autofit(ws, skip_rows=titles)


def _write_text_pages(wb, page_lines: dict[int, list[_Line]]) -> bool:
    """Bez tabela: svaka strana u svoj list, segmenti reda u susedne ćelije."""
    any_text = False
    used: set[str] = set()
    for pno, lines in page_lines.items():
        rows = [[s.text for s in ln.segs] for ln in lines if ln.segs]
        if not rows:
            continue
        ws = wb.create_sheet(_sheet_name(t("Strana {p}", p=pno), used))
        decimal = _detect_decimal([c for r in rows for c in r])
        for r_idx, row in enumerate(rows, start=1):
            for c_idx, val in enumerate(row, start=1):
                num = _number(val, decimal)
                cell = ws.cell(row=r_idx, column=c_idx)
                if num is None:
                    cell.value = val
                else:
                    cell.value, fmt = num
                    if fmt:
                        cell.number_format = fmt
        _autofit(ws)
        any_text = True
    return any_text


def _number(value: str, decimal: str):
    """(broj, format) ili None. Format čuva izgled: hiljade i broj decimala, procenat."""
    s = value.strip()
    if not s or "\n" in s:
        return None
    percent = s.endswith("%")
    if percent:
        s = s[:-1].strip()
    num = _to_number(s, decimal)
    if num is None:
        return None
    digits = s.replace(" ", "").replace(" ", "")
    dec_sep, thou_sep = (",", ".") if decimal == "," else (".", ",")
    decimals = len(digits.rsplit(dec_sep, 1)[1]) if isinstance(num, float) and dec_sep in digits else 0
    fmt = ("#,##0" if thou_sep in digits else "0") + ("." + "0" * decimals if decimals else "")
    if percent:
        return num / 100, fmt + "%"
    if fmt == "0":
        return num, None
    return num, fmt


def _autofit(ws, skip_rows: set[int] = frozenset()):
    from openpyxl.utils import get_column_letter

    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and cell.row not in skip_rows:
                longest = max(len(part) for part in str(cell.value).split("\n"))
                widths[cell.column] = max(widths.get(cell.column, 0), longest)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(max(8, w + 2), 60)


if __name__ == "__main__":
    # py pdf_excel.py fajl.pdf [--lista] [--jedan-list] [--tabele 1,3]
    import sys

    args = sys.argv[1:]
    if not args:
        print("Upotreba: py pdf_excel.py fajl.pdf [--lista] [--jedan-list] [--tabele 1,3]")
        sys.exit(1)
    pdf_path = Path(args[0])
    if "--lista" in args:
        for info in list_tables(pdf_path):
            print(f"{info['index'] + 1}. strane {info['pages']}  {info['rows']}x{info['cols']}  {info['kind']}")
            for r in info["preview"]:
                print("     ", " | ".join(r))
        sys.exit(0)
    sel = None
    if "--tabele" in args:
        sel = [int(x) - 1 for x in args[args.index("--tabele") + 1].split(",")]
    from converter import unique_path

    out = unique_path(pdf_path.with_suffix(".xlsx"))
    print(export(pdf_path, out, selected=sel, one_sheet="--jedan-list" in args))
