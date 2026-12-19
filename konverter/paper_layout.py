"""Raspored slika na papiru: čist model, bez Tk-a i PIL-a.

Sve mere su u milimetrima, a položaj je gornji levi ugao slike na strani.
Veličine su realni brojevi; zaokružuje se samo položaj (na 1 mm) pri pomeranju mišem.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from pathlib import Path

PAPERS: dict[str, tuple[float, float]] = {"A4": (210, 297), "Letter": (215.9, 279.4)}  # uspravno
PORTRAIT, LANDSCAPE = "portrait", "landscape"

SAFE_MM = 5.0      # sigurna ivica
GAP_MM = 5.0       # razmak između slika
SNAP_MM = 2.0      # lepljenje
MIN_MM = 5.0       # najmanja mera
MAX_COPIES = 50

DEFAULT_DPI = 96.0
_EPS = 1e-6

# (ključ, srpski naziv za t(), mera u mm uspravno ili None za celu stranu).
# Nazive prevodi prozor kroz t(naziv); prevodi moraju postojati u i18n_en/es/de.
PRESETS: list[tuple[str, str, tuple[float, float] | None]] = [
    ("vizitkarta", "Vizitkarta", (85, 55)),  # i18n: ne
    ("pasos", "Pasoš", (35, 45)),  # i18n: ne
    ("9x13", "9×13", (90, 130)),
    ("10x15", "10×15", (100, 150)),
    ("13x18", "13×18", (130, 180)),
    ("cela", "Cela strana", None),  # i18n: ne
]
_PRESET_MM = {k: mm for k, _, mm in PRESETS}


@dataclass
class Source:
    """Jedna slika (ili strana TIFF-a); px_w/px_h su posle EXIF okretanja."""
    path: Path
    frame: int
    px_w: int
    px_h: int
    dpi: float

    @property
    def natural_mm(self) -> tuple[float, float]:
        dpi = self.dpi if self.dpi and self.dpi > 0 else DEFAULT_DPI
        return self.px_w / dpi * 25.4, self.px_h / dpi * 25.4


@dataclass
class Picture:
    """Slika u rasporedu; veličina i okretanje važe za sve njene kopije.

    user_size: veličinu je zadao korisnik (upis, strelica, brza mera, „Primeni na sve“). Takvu meru
    pack() ne dira, i kad je veća od sigurne površine; „Cela strana“ dobija samo početna veličina."""
    source: Source
    width_mm: float
    turned: int = 0     # 0, 90, 180 ili 270 stepeni u smeru kazaljke
    copies: int = 1
    user_size: bool = False

    def _px(self) -> tuple[int, int]:
        w, h = self.source.px_w, self.source.px_h
        return (h, w) if self._sideways() else (w, h)

    def _sideways(self) -> bool:
        return self.turned % 180 == 90

    @property
    def size_mm(self) -> tuple[float, float]:
        w, h = self._px()
        return self.width_mm, self.width_mm * h / w

    @property
    def enlarged(self) -> bool:
        nw, nh = self.source.natural_mm
        return self.width_mm > (nh if self._sideways() else nw) + _EPS


@dataclass
class Placement:
    picture: int    # indeks u PaperLayout.pictures
    x: float        # gornji levi ugao, mm
    y: float
    page: int


def _round_mm(v: float) -> float:
    return float(math.floor(v + 0.5))


class PaperLayout:
    def __init__(self, paper: str = "A4", orientation: str = PORTRAIT):
        _check_paper(paper, orientation)
        self.paper = paper
        self.orientation = orientation
        self.pictures: list[Picture] = []
        self.placements: list[Placement] = []
        self.page_count = 1
        self.manually_moved = False

    @classmethod
    def create(cls, sources, paper: str = "A4", orientation: str = PORTRAIT, preset: str = "") -> PaperLayout:
        """preset: zapamćena brza mera za sve slike; "" = prirodna veličina ako staje, inače „Cela strana“."""
        lay = cls(paper, orientation)
        lay.pictures = [Picture(s, 1.0) for s in sources]
        for i in range(len(lay.pictures)):
            if preset:
                lay.apply_preset(i, preset, by_hand=False)
            else:
                lay._start_size(i)
        lay.pack()
        return lay

    def _start_size(self, pic: int) -> None:
        """Prirodna veličina (iz dpi) ako staje u sigurnu površinu, inače „Cela strana“."""
        nw, nh = self.pictures[pic].source.natural_mm
        pw, ph = self.page_size()
        if nw <= pw - 2 * SAFE_MM + _EPS and nh <= ph - 2 * SAFE_MM + _EPS:
            self._set_size(pic, nw)
        else:
            self.apply_preset(pic, "cela", by_hand=False)

    # --- papir ---

    def page_size(self) -> tuple[float, float]:
        w, h = PAPERS[self.paper]
        return (h, w) if self.orientation == LANDSCAPE else (w, h)

    def set_paper(self, paper: str, orientation: str) -> None:
        """Novi papir: mere ostaju tačne (smanjene samo ako su veće od papira), pa se sve ponovo složi."""
        _check_paper(paper, orientation)
        self.paper, self.orientation = paper, orientation
        for i, p in enumerate(self.pictures):
            self._set_size(i, p.width_mm)
        self.pack()

    # --- veličina slike ---

    def rect(self, i: int) -> tuple[float, float, float, float]:
        p = self.placements[i]
        w, h = self.pictures[p.picture].size_mm
        return p.x, p.y, p.x + w, p.y + h

    def _set_size(self, pic: int, width: float) -> None:
        """Širina uz granice: obe mere ≥ MIN_MM i ≤ papir; papir ima prednost."""
        p = self.pictures[pic]
        w, h = p._px()
        r = h / w
        pw, ph = self.page_size()
        lo = max(MIN_MM, MIN_MM / r)
        hi = min(pw, ph / r)
        p.width_mm = min(max(float(width), lo), hi)
        for i, pl in enumerate(self.placements):
            if pl.picture == pic:
                self._clamp(i)

    def set_width(self, pic: int, mm: float) -> None:
        self._set_size(pic, mm)
        self.pictures[pic].user_size = True

    def set_height(self, pic: int, mm: float) -> None:
        w, h = self.pictures[pic]._px()
        self._set_size(pic, float(mm) * w / h)
        self.pictures[pic].user_size = True

    def apply_preset(self, pic: int, key: str, by_hand: bool = True) -> None:
        """Brza mera: okreće se da prati sliku, a slika se uklapa cela.
        by_hand=False: oznaka user_size ostaje kakva je (početna veličina, „cela“ koja prati papir ili okret)."""
        if key and key not in _PRESET_MM:
            raise ValueError(f"preset={key!r}")
        if by_hand:
            self.pictures[pic].user_size = True
        mm = _PRESET_MM.get(key)
        if mm is None:
            pw, ph = self.page_size()
            w, h = self.pictures[pic]._px()
            bw, bh = pw - 2 * SAFE_MM, ph - 2 * SAFE_MM
            self._set_size(pic, w * min(bw / w, bh / h))
        else:
            self._fit_box(pic, mm)

    def _fit_box(self, pic: int, box: tuple[float, float]) -> None:
        """Slika se uklapa cela u okvir koji se okreće da prati sliku (uspravna slika -> uspravan okvir)."""
        w, h = self.pictures[pic]._px()
        lo, hi = sorted(box)
        bw, bh = (lo, hi) if h > w else (hi, lo)
        self._set_size(pic, w * min(bw / w, bh / h))

    def apply_to_all(self, pic: int, key: str | None) -> None:
        """„Primeni na sve“: brza mera `key` svim slikama; key=None: tačna mera slike `pic` kao okvir
        (okrenut da prati svaku sliku), pa svaka slika zadržava svoj odnos stranica. Ne slaže ponovo."""
        if key is None:
            box = self.pictures[pic].size_mm
            for i in range(len(self.pictures)):
                if i != pic:
                    self._fit_box(i, box)
                    self.pictures[i].user_size = True
        else:
            if key not in _PRESET_MM:
                raise ValueError(f"preset={key!r}")
            for i in range(len(self.pictures)):
                self.apply_preset(i, key)

    def turn(self, pic: int) -> None:
        """Okreni 90° u smeru kazaljke: gornji levi ugao ostaje, slika se vraća na papir."""
        p = self.pictures[pic]
        old_h = p.size_mm[1]
        p.turned = (p.turned + 90) % 360
        self._set_size(pic, old_h)

    # --- kopije ---

    def set_copies(self, pic: int, n: int) -> None:
        n = max(1, min(MAX_COPIES, int(n)))
        mine = [i for i, p in enumerate(self.placements) if p.picture == pic]
        if n < len(mine):
            drop = set(mine[n:])        # poslednje dodate
            self.placements = [p for i, p in enumerate(self.placements) if i not in drop]
        else:
            w, h = self.pictures[pic].size_mm
            start = 0                   # strane pre ove su već pune za ovu meru
            for _ in range(n - len(mine)):
                x, y, start = self._free_spot(w, h, start)
                self.placements.append(Placement(pic, x, y, start))
        self.pictures[pic].copies = n

    def _free_spot(self, w: float, h: float, start: int) -> tuple[float, float, int]:
        """Prvi slobodan prostor (uz GAP_MM) u sigurnoj površini, od strane start; inače nova strana."""
        pw, ph = self.page_size()
        xmax, ymax = pw - SAFE_MM - w, ph - SAFE_MM - h
        if xmax >= SAFE_MM - _EPS and ymax >= SAFE_MM - _EPS:
            by_page: dict[int, list[tuple[float, float, float, float]]] = {}
            for i, p in enumerate(self.placements):
                if p.page >= start:
                    by_page.setdefault(p.page, []).append(self.rect(i))
            for page in range(start, self.page_count):
                rects = by_page.get(page, [])
                xs = sorted({SAFE_MM, *(r[2] + GAP_MM for r in rects)})
                ys = sorted({SAFE_MM, *(r[3] + GAP_MM for r in rects)})
                for y in ys:
                    if y > ymax + _EPS:
                        break
                    for x in xs:
                        if x > xmax + _EPS:
                            break
                        if all(x + w + GAP_MM <= r[0] + _EPS or r[2] + GAP_MM <= x + _EPS
                               or y + h + GAP_MM <= r[1] + _EPS or r[3] + GAP_MM <= y + _EPS
                               for r in rects):
                            return x, y, page
        page = self.page_count
        self.page_count += 1
        x = min(SAFE_MM, max(0.0, pw - w))
        y = min(SAFE_MM, max(0.0, ph - h))
        return x, y, page

    # --- slaganje ---

    def pack(self) -> None:
        """Police: redom iz liste, sleva nadesno pa red po red; nova strana kad ne stane.

        Početna veličina veća od sigurne površine postaje „Cela strana“, sama na strani. Mera koju je
        zadao korisnik (user_size) ostaje: slika se slaže kao ostale i na kraju vraća na papir (_clamp),
        pa prelazi sigurnu ivicu do ivice papira. Šira od sigurne površine je uvek prva u svom redu
        (x = SAFE_MM), a viša je u prvom redu strane (y = SAFE_MM), pa je _clamp pomera samo ka praznom."""
        pw, ph = self.page_size()
        right, bottom = pw - SAFE_MM, ph - SAFE_MM
        placements: list[Placement] = []
        page, x, y, row_h = 0, SAFE_MM, SAFE_MM, 0.0
        used = after_alone = False      # ima li nečega na strani; da li je poslednja bila sama
        for pic, p in enumerate(self.pictures):
            w, h = p.size_mm
            alone = not p.user_size and (w > right - SAFE_MM + _EPS or h > bottom - SAFE_MM + _EPS)
            if alone:                   # početna veličina veća od sigurne površine: cela strana, sama na strani
                self.apply_preset(pic, "cela", by_hand=False)
                w, h = p.size_mm
            for _ in range(p.copies):
                if used and (alone or after_alone):
                    page, x, y, row_h = page + 1, SAFE_MM, SAFE_MM, 0.0
                else:
                    if x > SAFE_MM and x + w > right + _EPS:
                        x, y, row_h = SAFE_MM, y + row_h + GAP_MM, 0.0
                    if y > SAFE_MM and y + h > bottom + _EPS:
                        page, x, y, row_h = page + 1, SAFE_MM, SAFE_MM, 0.0
                placements.append(Placement(pic, x, y, page))
                used, after_alone = True, alone
                x += w + GAP_MM
                row_h = max(row_h, h)
        self.placements = placements
        for i in range(len(placements)):   # ručna mera ili izdužena slika (MIN_MM) može preći sigurnu površinu
            self._clamp(i)
        self.page_count = max([p.page for p in placements], default=0) + 1
        self.manually_moved = False

    # --- pomeranje ---

    def _clamp(self, i: int) -> None:
        p = self.placements[i]
        w, h = self.pictures[p.picture].size_mm
        pw, ph = self.page_size()
        p.x = min(max(p.x, 0.0), max(0.0, pw - w))
        p.y = min(max(p.y, 0.0), max(0.0, ph - h))

    def _snap_lines(self, i: int, axis: int) -> list[float]:
        size = self.page_size()[axis]
        lines = [SAFE_MM, size - SAFE_MM, size / 2]
        page = self.placements[i].page
        for j, p in enumerate(self.placements):
            if j != i and p.page == page:
                r = self.rect(j)
                a, b = r[axis], r[axis + 2]
                lines += [a, b, a - GAP_MM, b + GAP_MM]
        return lines

    def _snap(self, i: int, axis: int, v: float, size: float) -> tuple[float, float] | None:
        """Najbliža linija unutar SNAP_MM za ivice slike (i sredinu prema sredini papira)."""
        best = None
        for c in self._snap_lines(i, axis):
            for off in (0.0, size):
                d = abs(v + off - c)
                if d < SNAP_MM and (best is None or d < best[0]):
                    best = (d, c - off, c)
        mid = self.page_size()[axis] / 2
        d = abs(v + size / 2 - mid)
        if d < SNAP_MM and (best is None or d < best[0]):
            best = (d, mid - size / 2, mid)
        return None if best is None else (best[1], best[2])

    def move(self, i: int, x: float, y: float, snap: bool = True) -> list[tuple[str, float]]:
        """Pomeranje mišem: lepljenje ili zaokruživanje na 1 mm, pa ograničenje na papir. Vraća vodilice."""
        p = self.placements[i]
        size = self.pictures[p.picture].size_mm
        guides: list[tuple[str, float]] = []
        for axis, name, v in ((0, "x", x), (1, "y", y)):
            hit = self._snap(i, axis, v, size[axis]) if snap else None
            new = hit[0] if hit else _round_mm(v)
            if axis == 0:
                p.x = new
            else:
                p.y = new
            self._clamp(i)
            if hit and (p.x, p.y)[axis] == new:
                guides.append((name, hit[1]))
        self.manually_moved = True
        return guides

    def nudge(self, i: int, dx: float, dy: float) -> None:
        p = self.placements[i]
        p.x += dx
        p.y += dy
        self._clamp(i)
        self.manually_moved = True

    # --- strane ---

    def move_to_page(self, i: int, page: int) -> None:
        if not 0 <= page < self.page_count:
            raise ValueError(f"page={page!r}")
        self.placements[i].page = page
        self.manually_moved = True

    def add_page(self) -> None:
        self.page_count += 1

    def overlaps(self) -> set[int]:
        by_page: dict[int, list[int]] = {}
        for i, p in enumerate(self.placements):
            by_page.setdefault(p.page, []).append(i)
        out: set[int] = set()
        for idx in by_page.values():
            rects = [self.rect(i) for i in idx]
            for a in range(len(idx)):
                ax0, ay0, ax1, ay1 = rects[a]
                for b in range(a + 1, len(idx)):
                    bx0, by0, bx1, by1 = rects[b]
                    if ax0 < bx1 - _EPS and bx0 < ax1 - _EPS and ay0 < by1 - _EPS and by0 < ay1 - _EPS:
                        out.update((idx[a], idx[b]))
        return out

    def used_page_count(self) -> int:
        """Broj strana za PDF: bez praznih na kraju, prazne u sredini se broje."""
        return max([p.page for p in self.placements], default=-1) + 1

    # --- čuvanje u memoriji aplikacije ---

    def to_dict(self) -> dict:
        return {
            "paper": self.paper,
            "orientation": self.orientation,
            "page_count": self.page_count,
            "manually_moved": self.manually_moved,
            "pictures": [{"width_mm": p.width_mm, "turned": p.turned, "copies": p.copies, "user_size": p.user_size}
                         for p in self.pictures],
            "placements": [{"picture": p.picture, "x": p.x, "y": p.y, "page": p.page} for p in self.placements],
        }

    @classmethod
    def from_dict(cls, d: dict, sources) -> PaperLayout:
        sources = list(sources)
        if len(sources) != len(d["pictures"]):
            raise ValueError(f"sources={len(sources)}, pictures={len(d['pictures'])}")
        lay = cls(d["paper"], d["orientation"])
        lay.pictures = [Picture(s, float(p["width_mm"]), _turned(p["turned"]), int(p["copies"]),
                                bool(p.get("user_size", False)))
                        for s, p in zip(sources, d["pictures"])]
        lay.placements = [Placement(int(p["picture"]), float(p["x"]), float(p["y"]), int(p["page"]))
                          for p in d["placements"]]
        bad = [p for p in lay.placements if not 0 <= p.picture < len(lay.pictures) or p.page < 0]
        if bad:
            raise ValueError(f"placement={bad[0]!r}")
        lay.page_count = max(int(d["page_count"]), lay.used_page_count(), 1)
        lay.manually_moved = bool(d["manually_moved"])
        # Ista pravila kao pri upisu mere: slika je mogla da se promeni (drugi odnos stranica), a ne sme izaći sa papira
        for i, p in enumerate(lay.pictures):
            lay._set_size(i, p.width_mm)
        for i in range(len(lay.placements)):
            lay._clamp(i)
        return lay


def _turned(v) -> int:
    """Okretanje iz zapisa; stari bool: True = 90."""
    if isinstance(v, bool):
        return 90 if v else 0
    return int(v) // 90 * 90 % 360


def _check_paper(paper: str, orientation: str) -> None:
    if paper not in PAPERS:
        raise ValueError(f"paper={paper!r}")
    if orientation not in (PORTRAIT, LANDSCAPE):
        raise ValueError(f"orientation={orientation!r}")


def settings_defaults(s: dict) -> tuple[str, str, str]:
    """(papir, orijentacija, mera) iz podešavanja; neispravno -> podrazumevano."""
    def pick(key, allowed, default):
        v = s.get(key)
        return v if isinstance(v, str) and v in allowed else default
    return (pick("raspored_papir", PAPERS, "A4"),
            pick("raspored_orijentacija", (PORTRAIT, LANDSCAPE), PORTRAIT),
            pick("raspored_mera", _PRESET_MM, ""))
