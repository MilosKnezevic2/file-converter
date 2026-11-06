"""Struktura skenirane strane, lokalno (onnxruntime, bez OpenCV-a): raspored, tabele, formule.

    an = doc_structure.analyzer()                 # None ako modeli nisu tu
    blocks = an.analyze(rgb, lines)               # rgb: PIL slika strane, lines: OCR reči (pikseli)

* raspored: PP-DocLayoutV3 — naslov, podnaslov, pasus, tabela, formula, slika, zaglavlje/podnožje,
  broj strane, sa redosledom čitanja;
* tabele: PP-LCNet (sa ivicama / bez ivica) + SLANet-plus (redovi, kolone, spojene ćelije).
  Granice ćelija: linije sa skena kad tabela ima ivice, inače praznine između reči;
* formule (izdvojene, „display“): PP-FormulaNet-plus S -> LaTeX. Model nije u zvaničnom ONNX
  obliku; pravi ga tools\\formule_onnx.py (bez njega formule ostaju slike).

Svi modeli su Apache 2.0 (PaddlePaddle / PaddleOCR); spisak i SHA-256 su u ocr_models.py.
"""

from __future__ import annotations

import json
import re
import threading
from bisect import bisect_right
from dataclasses import dataclass, field

import numpy as np

import ocr_models

LAYOUT_SIZE = 800
LAYOUT_SCORE = 0.45
TABLE_SIZE = 488
FORMULA_SIZE = 384
FORMULA_SCALES = (1.0, 2 / 3, 4 / 3)     # razmere isečka za glasanje (vidi Analyzer._formula)

LAYOUT_LABELS = ["abstract", "algorithm", "aside_text", "chart", "content", "display_formula", "doc_title",
                 "figure_title", "footer", "footer_image", "footnote", "formula_number", "header",
                 "header_image", "image", "inline_formula", "number", "paragraph_title", "reference",
                 "reference_content", "seal", "table", "text", "vertical_text", "vision_footnote"]
KIND = {"doc_title": "title", "paragraph_title": "heading", "table": "table", "display_formula": "formula",
        "formula_number": "formula_number", "image": "figure", "chart": "figure", "seal": "figure",
        "header_image": "figure", "footer_image": "figure", "header": "header", "footer": "footer",
        "number": "page_number", "figure_title": "caption", "vision_footnote": "caption",
        "inline_formula": "inline_formula"}            # ostalo je „text“

_TABLE_TOKENS = (["<thead>", "</thead>", "<tbody>", "</tbody>", "<tr>", "</tr>", "<td", ">", "</td>"]
                 + [f' colspan="{i}"' for i in range(2, 21)] + [f' rowspan="{i}"' for i in range(2, 21)]
                 + ["<td></td>"])
_TABLE_CHARS = ["sos"] + _TABLE_TOKENS + ["eos"]

_lock = threading.RLock()
_shared: dict = {}


@dataclass
class Cell:
    row: int
    col: int
    rowspan: int = 1
    colspan: int = 1
    text: str = ""
    words: list = field(default_factory=list)


@dataclass
class Table:
    rows: list            # granice redova (pikseli), len = broj redova + 1
    cols: list            # granice kolona
    cells: list           # Cell, redom po redovima
    wired: bool = True    # tabela na skenu ima ivice
    line_width: float = 2.0
    line_color: tuple = (0, 0, 0)

    @property
    def shape(self) -> tuple[int, int]:
        return len(self.rows) - 1, len(self.cols) - 1

    def grid(self) -> list[list[str]]:
        """Tekst po redovima i kolonama (spojene ćelije: tekst u gornjoj levoj, ostalo prazno)."""
        nr, nc = self.shape
        out = [[""] * nc for _ in range(nr)]
        for c in self.cells:
            out[c.row][c.col] = c.text
        return out

    def segments(self) -> list[tuple[float, float, float, float]]:
        """Ivice svih ćelija (spojene ćelije bez unutrašnjih linija), bez ponavljanja."""
        seen, out = set(), []
        for c in self.cells:
            x0, x1 = self.cols[c.col], self.cols[c.col + c.colspan]
            y0, y1 = self.rows[c.row], self.rows[c.row + c.rowspan]
            for seg in ((x0, y0, x1, y0), (x0, y1, x1, y1), (x0, y0, x0, y1), (x1, y0, x1, y1)):
                key = tuple(round(v) for v in seg)
                if key not in seen:
                    seen.add(key)
                    out.append(seg)
        return out


@dataclass
class Block:
    kind: str                     # title, heading, text, caption, table, formula, figure, header, footer…
    bbox: tuple                   # (x0, y0, x1, y1) u pikselima strane
    order: int = 0
    score: float = 1.0
    label: str = ""
    table: Table | None = None
    latex: str | None = None
    number: str = ""              # broj formule, npr. „(1)“
    words: list = field(default_factory=list)

    def contains(self, cx, cy, pad=0.0) -> bool:
        x0, y0, x1, y1 = self.bbox
        return x0 - pad <= cx <= x1 + pad and y0 - pad <= cy <= y1 + pad


# ---------------------------------------------------------------------- modeli

def available() -> bool:
    return all(ocr_models.path(k).is_file() for k in ("layout", "table", "table_cls"))


def formula_available() -> bool:
    return ocr_models.path("formula").is_file() and ocr_models.path("formula_tokenizer").is_file()


def _session(key):
    import onnxruntime as ort

    p = str(ocr_models.path(key))
    with _lock:
        if p not in _shared:
            opts = ort.SessionOptions()
            opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
            opts.log_severity_level = 3                       # paddle2onnx ostavlja nekorišćene konstante
            _shared[p] = ort.InferenceSession(p, sess_options=opts, providers=["CPUExecutionProvider"])
        return _shared[p]


_analyzer = None


def analyzer():
    """Deljeni Analyzer ili None kad modeli rasporeda/tabela nisu instalirani."""
    global _analyzer
    if not available():
        return None
    with _lock:
        if _analyzer is None:
            _analyzer = Analyzer()
    return _analyzer


class Analyzer:
    def __init__(self):
        self.layout = _session("layout")
        self.table = _session("table")
        self.table_cls = _session("table_cls")
        self.formula = _session("formula") if formula_available() else None
        self.tokens = _Tokenizer(ocr_models.path("formula_tokenizer")) if self.formula else None

    # ------------------------------------------------------------------ javno

    def analyze(self, rgb, lines, formulas: bool = True) -> list[Block]:
        """rgb: PIL slika strane; lines: redovi OCR reči (x0, y0, x1, y1 u pikselima te slike).
        Vraća blokove po redosledu čitanja; reči su raspoređene po blokovima (i ćelijama)."""
        rgb = rgb.convert("RGB")
        blocks = self._layout(rgb)
        words = [w for ln in lines for w in ln]
        _assign(blocks, words)
        _figures_without_text(blocks, rgb.size)
        gray = np.asarray(rgb.convert("L"))
        for b in blocks:
            if b.kind == "table":
                b.table = self._table(rgb, gray, b)
                if b.table is None:
                    b.kind = "text"                         # nije pouzdana tabela: običan tekst
            elif b.kind == "formula" and formulas and self.formula is not None:
                b.latex = self._formula(rgb, b)
        _attach_numbers(blocks)
        return sorted(blocks, key=lambda b: b.order)

    # ------------------------------------------------------------------ raspored

    def _layout(self, rgb) -> list[Block]:
        from PIL import Image

        w, h = rgb.size
        x = np.asarray(rgb.resize((LAYOUT_SIZE, LAYOUT_SIZE), Image.BICUBIC), np.float32) / 255.0
        out = self.layout.run(None, {"image": x.transpose(2, 0, 1)[None],
                                     "im_shape": np.array([[LAYOUT_SIZE, LAYOUT_SIZE]], np.float32),
                                     "scale_factor": np.array([[LAYOUT_SIZE / h, LAYOUT_SIZE / w]], np.float32)})[0]
        raw = []
        for row in out:
            cls, score = int(row[0]), float(row[1])
            if score < LAYOUT_SCORE or not 0 <= cls < len(LAYOUT_LABELS):
                continue
            x0, y0, x1, y1 = (float(v) for v in row[2:6])
            x0, y0, x1, y1 = max(0, x0), max(0, y0), min(w, x1), min(h, y1)
            if x1 - x0 < 4 or y1 - y0 < 4:
                continue
            label = LAYOUT_LABELS[cls]
            order = float(row[6]) if len(row) > 6 else y0
            raw.append(Block(KIND.get(label, "text"), (x0, y0, x1, y1), order, score, label))
        return _dedupe(raw)

    # ------------------------------------------------------------------ tabele

    def _table(self, rgb, gray, block: Block) -> Table | None:
        from PIL import Image

        x0, y0, x1, y1 = block.bbox
        pad = 0.01 * max(rgb.size)
        box = (max(0, int(x0 - pad)), max(0, int(y0 - pad)), min(rgb.width, int(x1 + pad)),
               min(rgb.height, int(y1 + pad)))
        crop = rgb.crop(box)
        cw, ch = crop.size
        k = TABLE_SIZE / max(cw, ch)
        rw, rh = max(1, round(cw * k)), max(1, round(ch * k))
        a = np.asarray(crop.resize((rw, rh), Image.BILINEAR), np.float32)[:, :, ::-1] / 255.0   # BGR
        a = (a - np.array([0.485, 0.456, 0.406], np.float32)) / np.array([0.229, 0.224, 0.225], np.float32)
        x = np.zeros((TABLE_SIZE, TABLE_SIZE, 3), np.float32)
        x[:rh, :rw] = a
        loc, struct = self.table.run(None, {"x": x.transpose(2, 0, 1)[None]})
        tokens, boxes = [], []
        for i, c in enumerate(struct[0].argmax(1)):
            tok = _TABLE_CHARS[int(c)]
            if i > 0 and tok == "eos":
                break
            if tok in ("sos", "eos"):
                continue
            tokens.append(tok)
            if tok in ("<td", "<td></td>"):
                q = loc[0, i].reshape(4, 2) * (TABLE_SIZE / k)
                boxes.append((q[:, 0].min() + box[0], q[:, 1].min() + box[1],
                              q[:, 0].max() + box[0], q[:, 1].max() + box[1]))
        cells = _parse_cells(tokens)
        if not cells or len(boxes) != len(cells):
            return None
        nr = max(c.row + c.rowspan for c in cells)
        nc = max(c.col + c.colspan for c in cells)
        if nr < 2 or nc < 2:
            return None
        rows, cols = _bounds(cells, boxes, nr, nc, block.bbox)
        wired = self._wired(crop)
        lw, color = 2.0, (0, 0, 0)
        if wired:
            found = _ruled_lines(gray, box)
            if found:
                rows, cols, lw, color = _snap(rows, cols, found, rgb)
        table = Table(rows, cols, cells, wired, lw, color)
        _fill(table, block.words, refine=not wired)
        if not _plausible(table, block.words):
            return None
        return table

    def _wired(self, crop) -> bool:
        from PIL import Image

        w, h = crop.size
        s = 256 / min(w, h)
        im = crop.resize((max(224, round(w * s)), max(224, round(h * s))), Image.BILINEAR)
        left, top = (im.width - 224) // 2, (im.height - 224) // 2
        a = np.asarray(im.crop((left, top, left + 224, top + 224)), np.float32) / 255.0
        a = (a - np.array([0.485, 0.456, 0.406], np.float32)) / np.array([0.229, 0.224, 0.225], np.float32)
        p = self.table_cls.run(None, {"x": a.transpose(2, 0, 1)[None]})[0][0]
        return bool(p[0] >= p[1])

    # ------------------------------------------------------------------ formule

    def _formula(self, rgb, block: Block) -> str | None:
        """LaTeX formule; model je osetljiv na razmeru isečka (300 dpi ume da da besmislicu koju
        200 i 400 dpi čitaju tačno), pa se čita u tri razmere i glasa — kod nerešenog, prednost
        ima zapis koji se ispravno pretvara u jednačinu."""
        from PIL import Image

        crop = rgb.crop(tuple(int(round(v)) for v in block.bbox))
        votes: dict[str, int] = {}
        for scale in FORMULA_SCALES:
            img = crop if scale == 1 else crop.resize(
                (max(1, round(crop.width * scale)), max(1, round(crop.height * scale))), Image.LANCZOS)
            x = _formula_input(img)
            if x is None:
                continue
            latex = self.tokens.decode(self.formula.run(None, {"x": x})[0].reshape(-1))
            if _balanced(latex):
                votes[latex] = votes.get(latex, 0) + 1
        if not votes:
            return None
        return max(votes, key=lambda s: (votes[s], -_oddity(s), -abs(len(s) - _median_len(votes))))


# ---------------------------------------------------------------------- raspored: pomoćno

def _iou(a, b) -> float:
    ix = max(0.0, min(a[2], b[2]) - max(a[0], b[0]))
    iy = max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
    inter = ix * iy
    small = min((a[2] - a[0]) * (a[3] - a[1]), (b[2] - b[0]) * (b[3] - b[1]))
    return inter / small if small > 0 else 0.0


def _dedupe(blocks: list[Block]) -> list[Block]:
    """Preklopljeni okviri: ostaje sigurniji (tabela i formula imaju prednost nad tekstom u sebi)."""
    rank = {"table": 3, "formula": 2, "figure": 1}
    keep: list[Block] = []
    for b in sorted(blocks, key=lambda b: (-rank.get(b.kind, 0), -b.score)):
        if b.kind == "inline_formula":
            continue                       # formula u redu teksta ostaje deo pasusa (OCR tekst)
        if any(_iou(b.bbox, k.bbox) > 0.8 for k in keep):
            continue
        if b.kind not in rank and any(k.kind in ("table", "formula") and _iou(b.bbox, k.bbox) > 0.5 for k in keep):
            continue                       # tekst unutar tabele/formule
        keep.append(b)
    return keep


def _assign(blocks: list[Block], words) -> None:
    """Svaka reč ide u najmanji blok koji sadrži njen centar (tabela/formula imaju prednost)."""
    for w in words:
        cx, cy = (w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2
        best, area = None, None
        for b in blocks:
            if b.contains(cx, cy, pad=2):
                a = (b.bbox[2] - b.bbox[0]) * (b.bbox[3] - b.bbox[1])
                pri = 0 if b.kind in ("table", "formula") else 1
                if best is None or (pri, a) < area:
                    best, area = b, (pri, a)
        if best is None:
            # znak nabrajanja ili broj levo od bloka: blok u istoj visini, blizu desno
            h = max(1.0, w.y1 - w.y0)
            near = [b for b in blocks if b.kind not in ("table", "formula", "figure")
                    and b.bbox[1] - 2 <= cy <= b.bbox[3] + 2 and 0 <= b.bbox[0] - w.x1 <= 4 * h]
            if near:
                best = min(near, key=lambda b: b.bbox[0] - w.x1)
                x0, y0, x1, y1 = best.bbox
                best.bbox = (min(x0, w.x0), y0, x1, y1)
        if best is not None:
            best.words.append(w)


def _figures_without_text(blocks: list[Block], size) -> None:
    """Model ponekad grafikon označi kao naslov ili pasus; blok tekstualne vrste u kome reči
    pokrivaju sasvim mali deo površine (a nije sitan) je slika."""
    page = size[0] * size[1]
    for b in blocks:
        if b.kind not in ("title", "heading", "text", "caption", "header", "footer"):
            continue
        x0, y0, x1, y1 = b.bbox
        area = (x1 - x0) * (y1 - y0)
        if area < 0.01 * page:
            continue
        ink = sum((w.x1 - w.x0) * (w.y1 - w.y0) for w in b.words)
        if ink < 0.08 * area:
            b.kind = "figure"


def _attach_numbers(blocks: list[Block]) -> None:
    """Broj formule „(1)“ pripada formuli u istom redu."""
    for n in [b for b in blocks if b.kind == "formula_number"]:
        cy = (n.bbox[1] + n.bbox[3]) / 2
        same = [f for f in blocks if f.kind == "formula" and f.bbox[1] <= cy <= f.bbox[3]]
        if same:
            f = min(same, key=lambda f: abs(f.bbox[2] - n.bbox[0]))
            f.number = " ".join(w.text for w in sorted(n.words, key=lambda w: w.x0))
            n.kind = "absorbed"


# ---------------------------------------------------------------------- tabele: pomoćno

def _parse_cells(tokens) -> list[Cell]:
    """HTML tokeni SLANet-a -> ćelije sa (red, kolona, raspon); kolone po zauzetosti mreže."""
    cells: list[Cell] = []
    taken: set = set()
    row = -1
    cur = None
    for tok in tokens:
        if tok == "<tr>":
            row += 1
            col = 0
        elif tok in ("<td", "<td></td>"):
            if row < 0:
                row, col = 0, 0
            while (row, col) in taken:
                col += 1
            cur = Cell(row, col)
            cells.append(cur)
            if tok == "<td></td>":
                _occupy(taken, cur)
                col += 1
                cur = None
        elif cur is not None and tok.startswith(" colspan"):
            cur.colspan = int(re.findall(r"\d+", tok)[0])
        elif cur is not None and tok.startswith(" rowspan"):
            cur.rowspan = int(re.findall(r"\d+", tok)[0])
        elif tok == ">" and cur is not None:
            _occupy(taken, cur)
            col = cur.col + cur.colspan
            cur = None
    return cells


def _occupy(taken: set, c: Cell) -> None:
    for r in range(c.row, c.row + c.rowspan):
        for k in range(c.col, c.col + c.colspan):
            taken.add((r, k))


def _bounds(cells, boxes, nr, nc, bbox):
    """Granice redova i kolona iz okvira ćelija (medijane krajeva ćelija po granici)."""
    def edges(n, start_of, end_of, lo_i, hi_i, outer):
        cand = [[] for _ in range(n + 1)]
        for c, b in zip(cells, boxes):
            s, e = start_of(c), end_of(c)
            cand[s].append(b[lo_i])
            cand[e].append(b[hi_i])
        out = []
        for i, vals in enumerate(cand):
            out.append(float(np.median(vals)) if vals else None)
        out[0] = min(out[0], outer[0]) if out[0] is not None else outer[0]
        out[-1] = max(out[-1], outer[1]) if out[-1] is not None else outer[1]
        for i in range(1, n):                                     # rupe: linearno između suseda
            if out[i] is None:
                j = next(j for j in range(i + 1, n + 1) if out[j] is not None)
                out[i] = out[i - 1] + (out[j] - out[i - 1]) / (j - i + 1)
        for i in range(1, n + 1):
            out[i] = max(out[i], out[i - 1] + 1)
        return out

    rows = edges(nr, lambda c: c.row, lambda c: c.row + c.rowspan, 1, 3, (bbox[1], bbox[3]))
    cols = edges(nc, lambda c: c.col, lambda c: c.col + c.colspan, 0, 2, (bbox[0], bbox[2]))
    return rows, cols


def _ruled_lines(gray, box):
    """Vodoravne i uspravne linije u isečku tabele (pikseli strane): (h, v, debljina)."""
    x0, y0, x1, y1 = box
    a = gray[y0:y1, x0:x1]
    if a.size == 0:
        return None
    dark = a < min(150, int(np.median(a)) - 60)
    h_lines = _runs(dark, axis=1, min_frac=0.35)
    v_lines = _runs(dark, axis=0, min_frac=0.35)
    if len(h_lines) < 2 or len(v_lines) < 2:
        return None
    thick = float(np.median([t for _, t in h_lines + v_lines]))
    return ([y0 + p for p, _ in h_lines], [x0 + p for p, _ in v_lines], thick)


def _runs(dark, axis: int, min_frac: float):
    """Pozicije linija: redovi (axis=1) ili kolone (axis=0) sa dugim nizom tamnih piksela."""
    m = dark if axis == 1 else dark.T
    length = m.shape[1]
    # najduži neprekinut niz po redu (dozvoljen prekid do 3 piksela: sken, spojevi ćelija)
    from scipy import ndimage

    closed = ndimage.binary_closing(m, structure=np.ones((1, 5), bool))
    best = np.zeros(m.shape[0])
    for i, row in enumerate(closed):
        if not row.any():
            continue
        d = np.diff(np.concatenate(([0], row.view(np.int8), [0])))
        starts, ends = np.flatnonzero(d == 1), np.flatnonzero(d == -1)
        best[i] = (ends - starts).max()
    hits = np.flatnonzero(best >= min_frac * length)
    groups = []
    for i in hits:
        if groups and i - groups[-1][-1] <= 2:
            groups[-1].append(i)
        else:
            groups.append([i])
    return [(float(np.mean(g)), float(len(g))) for g in groups]


def _snap(rows, cols, found, rgb):
    """Granice sa linija na skenu: tačan broj linija -> te linije; inače najbliža u blizini."""
    h_lines, v_lines, thick = found

    def snap(bounds, lines):
        if len(lines) == len(bounds):
            return list(lines)
        step = np.median(np.diff(bounds)) if len(bounds) > 1 else 10
        out = []
        for b in bounds:
            near = min(lines, key=lambda p: abs(p - b))
            out.append(near if abs(near - b) < 0.45 * step else b)
        return out

    rows, cols = snap(rows, h_lines), snap(cols, v_lines)
    rows = sorted(rows)
    cols = sorted(cols)
    # boja linije: medijana tamnih piksela na gornjoj ivici
    y = int(round(rows[0]))
    strip = np.asarray(rgb.crop((int(cols[0]), max(0, y - 1), int(cols[-1]), y + 2)))
    px = strip.reshape(-1, 3)
    px = px[px.sum(1) < px.sum(1).mean()] if len(px) else px
    color = tuple(float(v) / 255 for v in np.median(px, 0)) if len(px) else (0, 0, 0)
    if sum(color) / 3 > 0.45:
        color = (0.0, 0.0, 0.0)
    return rows, cols, max(1.0, thick), color


def _fill(table: Table, words, refine: bool) -> None:
    """Reči u ćelije (po centru); tabela bez ivica: granice kolona/redova u praznine između reči."""
    if refine and words:
        for _ in range(2):
            table.cols = _gaps(table, words, axis=0)
            table.rows = _gaps(table, words, axis=1)
    owner = {}
    for c in table.cells:
        c.words, c.text = [], ""
        for r in range(c.row, c.row + c.rowspan):
            for k in range(c.col, c.col + c.colspan):
                owner[(r, k)] = c
    nr, nc = table.shape
    for w in words:
        cx, cy = (w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2
        r = min(nr - 1, max(0, bisect_right(table.rows, cy) - 1))
        k = min(nc - 1, max(0, bisect_right(table.cols, cx) - 1))
        c = owner.get((r, k))
        if c is not None:
            c.words.append(w)
    for c in table.cells:
        c.text = " ".join(" ".join(x.text for x in ln) for ln in lines_of(c.words))


def _gaps(table: Table, words, axis: int) -> list:
    """Unutrašnje granice pomerene u prazninu između reči susednih kolona (redova)."""
    bounds = list(table.cols if axis == 0 else table.rows)
    lo = (lambda w: w.x0) if axis == 0 else (lambda w: w.y0)
    hi = (lambda w: w.x1) if axis == 0 else (lambda w: w.y1)
    ctr = (lambda w: (w.x0 + w.x1) / 2) if axis == 0 else (lambda w: (w.y0 + w.y1) / 2)
    n = len(bounds) - 1
    idx = [min(n - 1, max(0, bisect_right(bounds, ctr(w)) - 1)) for w in words]
    for i in range(1, n):
        left = [hi(w) for w, j in zip(words, idx) if j == i - 1]
        right = [lo(w) for w, j in zip(words, idx) if j == i]
        if left and right:
            a, b = max(left), min(right)
            if a < b:
                bounds[i] = (a + b) / 2
    return bounds


def lines_of(words) -> list[list]:
    """Reči grupisane u redove (preklapanje po visini), sleva nadesno."""
    rows: list[list] = []
    for w in sorted(words, key=lambda w: (w.y0 + w.y1) / 2):
        cy, h = (w.y0 + w.y1) / 2, w.y1 - w.y0
        for row in rows:
            ry = sum((q.y0 + q.y1) / 2 for q in row) / len(row)
            rh = max(q.y1 - q.y0 for q in row)
            if abs(cy - ry) < 0.5 * max(h, rh):
                row.append(w)
                break
        else:
            rows.append([w])
    for row in rows:
        row.sort(key=lambda w: w.x0)
    rows.sort(key=lambda r: min(w.y0 for w in r))
    return rows


def _plausible(table: Table, words) -> bool:
    """Tabela ima smisla: bar dve kolone sa tekstom i bar polovina ćelija nije prazna
    (ili ima ivice) — inače je to verovatno pasus koji je model pogrešno video kao tabelu."""
    if not words:
        return table.wired
    nr, nc = table.shape
    used_cols = {c.col for c in table.cells if c.text}
    filled = sum(1 for c in table.cells if c.text) / max(1, len(table.cells))
    return len(used_cols) >= 2 and (table.wired or filled >= 0.5)


# ---------------------------------------------------------------------- formule: pomoćno

def _formula_input(crop):
    from PIL import Image, ImageOps

    g = np.asarray(crop.convert("L")).astype(np.float32)
    lo, hi = g.min(), g.max()
    if hi - lo < 1:
        return None
    from scipy import ndimage

    ink = (g - lo) / (hi - lo) * 255 < 200
    labels, n = ndimage.label(ink, structure=np.ones((3, 3), bool))
    if n:
        sizes = np.bincount(labels.ravel())
        keep = sizes >= max(4, 0.0005 * ink.size)          # šum skenera (tačkice) nije deo formule
        keep[0] = False
        ink = keep[labels]
    ys, xs = np.nonzero(ink)
    if not len(xs):
        return None
    img = crop.convert("RGB").crop((int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1))
    w, h = img.size
    if w <= h:
        nw, nh = FORMULA_SIZE, max(1, int(FORMULA_SIZE * h / w))
    else:
        nw, nh = max(1, int(FORMULA_SIZE * w / h)), FORMULA_SIZE
    img = img.resize((nw, nh), Image.BILINEAR)
    img.thumbnail((FORMULA_SIZE, FORMULA_SIZE))
    dw, dh = FORMULA_SIZE - img.width, FORMULA_SIZE - img.height
    img = ImageOps.expand(img, (dw // 2, dh // 2, dw - dw // 2, dh - dh // 2))
    a = (np.asarray(img).astype(np.float32) / 255.0 - 0.7931) / 0.1738
    gray = a[:, :, 0] * 0.114 + a[:, :, 1] * 0.587 + a[:, :, 2] * 0.299   # kao cv2 BGR2GRAY u PaddleX-u
    return gray[None, None].astype(np.float32)


_KNOWN: set | None = None


def _oddity(latex: str) -> int:
    """Koliko zapis liči na grešku modela: nepoznate komande (npr. „\\E“), indeks bez osnove
    („{_{“), prelom reda u jednoj formuli, a i zapis koji se ne pretvara u MathML."""
    global _KNOWN
    try:
        import latex2mathml.commands as cmds
        from latex2mathml.converter import convert
        from latex2mathml.symbols_parser import convert_symbol

        if _KNOWN is None:
            _KNOWN = {v for v in vars(cmds).values() if isinstance(v, str) and v.startswith("\\")}
        bad = sum(1 for c in re.findall(r"\\[A-Za-z]+", latex) if c not in _KNOWN and convert_symbol(c) is None)
        try:
            convert(latex)
        except Exception:
            bad += 3
    except Exception:
        bad = 0
    return bad + len(re.findall(r"\{[_^]", latex)) + 2 * latex.count("\\\\")


def _median_len(votes: dict) -> float:
    lens = sorted(len(s) for s in votes)
    return lens[len(lens) // 2]


def _balanced(latex: str | None) -> bool:
    if not latex or not latex.strip():
        return False
    depth = 0
    for ch in latex.replace("\\{", "").replace("\\}", ""):
        depth += (ch == "{") - (ch == "}")
        if depth < 0:
            return False
    return depth == 0


class _Tokenizer:
    """BPE (bajtovski, GPT-2) dekoder za PP-FormulaNet: id -> LaTeX."""

    def __init__(self, path):
        tok = json.loads(open(path, encoding="utf-8").read())
        self.inv = {i: t for t, i in tok["model"]["vocab"].items()}
        for a in tok.get("added_tokens", []):
            self.inv[a["id"]] = a["content"]
        bs = (list(range(ord("!"), ord("~") + 1)) + list(range(ord("¡"), ord("¬") + 1))
              + list(range(ord("®"), ord("ÿ") + 1)))
        cs, n = bs[:], 0
        for b in range(256):
            if b not in bs:
                bs.append(b)
                cs.append(256 + n)
                n += 1
        self.byte_of = {chr(c): b for b, c in zip(bs, cs)}

    def decode(self, ids) -> str:
        out = []
        for i in ids:
            i = int(i)
            if i == 2:
                break
            if i in (0, 1):
                continue
            out.append(self.inv.get(i, ""))
        raw = bytearray(self.byte_of.get(ch, 32) for ch in "".join(out)).decode("utf-8", "replace")
        return _tidy_latex(raw)


def _tidy_latex(s: str) -> str:
    """Razmaci između tokena („x ^ { 2 }“) nisu deo formule; čuva se razmak posle komandi."""
    s = s.strip()
    s = re.sub(r"(\\[A-Za-z]+) (?=[A-Za-z])", lambda m: m.group(1) + "\x00", s)   # \alpha x: razmak treba
    s = s.replace(" ", "").replace("\x00", " ")
    return s


def page_scale(blocks: list[Block], k: float) -> list[dict]:
    """Blokovi u poenima PDF-a (k = poena po pikselu) — oblik koji pamti ocr.STRUCT."""
    out = []
    for b in blocks:
        d = {"kind": b.kind, "bbox": tuple(v * k for v in b.bbox), "order": b.order}
        if b.table is not None:
            t = b.table
            d["table"] = {"rows": [v * k for v in t.rows], "cols": [v * k for v in t.cols], "wired": t.wired,
                          "cells": [(c.row, c.col, c.rowspan, c.colspan, c.text) for c in t.cells],
                          "line_width": t.line_width * k, "line_color": t.line_color}
        if b.latex:
            d["latex"] = b.latex
            d["number"] = b.number
        out.append(d)
    return out

