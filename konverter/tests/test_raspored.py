"""Test za paper_layout.py (raspored slika na papiru). Pokretanje: py -I -X utf8 konverter\\tests\\test_raspored.py"""

from __future__ import annotations

import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import paper_layout as pl  # noqa: E402
from paper_layout import LANDSCAPE, PORTRAIT, PaperLayout, Picture, Source  # noqa: E402


def close(a, b, tol=1e-6):
    if isinstance(a, (tuple, list)):
        return len(a) == len(b) and all(close(x, y, tol) for x, y in zip(a, b))
    return abs(a - b) <= tol


def src(w=400, h=200, dpi=100.0, name="a.jpg", frame=0):
    return Source(Path(name), frame, w, h, dpi)


def card_layout(n=3, paper="A4", orientation=PORTRAIT):
    """n slika odnosa 85:55, svaka postavljena na 85 × 55 mm."""
    lay = PaperLayout.create([src(850, 550, name=f"{i}.jpg") for i in range(n)], paper, orientation)
    for i in range(n):
        lay.set_width(i, 85)
    lay.pack()
    return lay


def inside_paper(lay, i):
    pw, ph = lay.page_size()
    x0, y0, x1, y1 = lay.rect(i)
    e = 1e-6
    return x0 >= -e and y0 >= -e and x1 <= pw + e and y1 <= ph + e


def test_paper_sizes():
    assert pl.PAPERS["A4"] == (210, 297) and close(pl.PAPERS["Letter"], (215.9, 279.4))
    lay = PaperLayout.create([src()], "A4", PORTRAIT)
    assert lay.page_size() == (210, 297)
    lay = PaperLayout.create([src()], "A4", LANDSCAPE)
    assert lay.page_size() == (297, 210)
    assert close(PaperLayout.create([src()], "Letter").page_size(), (215.9, 279.4))
    for bad in (("A3", PORTRAIT), ("A4", "auto")):
        try:
            PaperLayout.create([src()], *bad)
        except ValueError:
            pass
        else:
            raise AssertionError(bad)


def test_size_locked_aspect():
    s = src(400, 200, 100.0)
    assert close(s.natural_mm, (101.6, 50.8))
    assert close(src(400, 200, 0).natural_mm, (400 / 96 * 25.4, 200 / 96 * 25.4))  # bez dpi -> 96
    lay = PaperLayout.create([s])
    lay.set_width(0, 85)
    assert close(lay.pictures[0].size_mm, (85, 42.5))
    lay.set_height(0, 20)
    assert close(lay.pictures[0].size_mm, (40, 20))
    # obe mere ≥ MIN_MM: širina 2 se diže dok visina (kraća strana) ne bude MIN_MM
    lay.set_width(0, 2)
    assert close(lay.pictures[0].size_mm, (2 * pl.MIN_MM, pl.MIN_MM))
    lay.set_height(0, 1)
    assert close(lay.pictures[0].size_mm, (2 * pl.MIN_MM, pl.MIN_MM))
    # najviše mera papira
    lay.set_width(0, 400)
    assert close(lay.pictures[0].size_mm, (210, 105))
    lay.set_height(0, 999)
    assert close(lay.pictures[0].size_mm, (210, 105))
    # veoma izdužena slika: papir ima prednost nad MIN_MM
    lay = PaperLayout.create([src(10000, 10)])
    lay.set_width(0, 1)
    assert close(lay.pictures[0].size_mm, (210, 0.21))
    # uspravna 1:2 na A4: visina 297 je granica
    lay = PaperLayout.create([src(200, 400)])
    lay.set_height(0, 500)
    assert close(lay.pictures[0].size_mm, (148.5, 297))


def test_presets():
    keys = [k for k, _, _ in pl.PRESETS]
    assert keys == ["vizitkarta", "pasos", "9x13", "10x15", "13x18", "cela"]
    assert dict((k, mm) for k, _, mm in pl.PRESETS)["cela"] is None
    assert dict((k, mm) for k, _, mm in pl.PRESETS)["vizitkarta"] == (85, 55)
    lay = PaperLayout.create([src(300, 400), src(300, 200), src(300, 200)])
    lay.apply_preset(0, "vizitkarta")          # uspravna 3:4 -> mera 55 × 85
    assert close(lay.pictures[0].size_mm, (55, 220 / 3))
    lay.apply_preset(1, "10x15")               # položena 3:2 -> mera 150 × 100
    assert close(lay.pictures[1].size_mm, (150, 100))
    lay.apply_preset(2, "cela")                # 3:2 u 200 × 287
    assert close(lay.pictures[2].size_mm, (200, 400 / 3))
    lay.apply_preset(0, "cela")                # 3:4 u 200 × 287
    assert close(lay.pictures[0].size_mm, (200, 800 / 3))
    lay.apply_preset(0, "")                    # bez mere = cela strana
    assert close(lay.pictures[0].size_mm, (200, 800 / 3))
    try:
        lay.apply_preset(0, "x")
    except ValueError:
        pass
    else:
        raise AssertionError("nepoznata mera")
    # početna mera iz create, i „cela“ na položenom papiru (287 × 200)
    lay = PaperLayout.create([src(300, 400)], preset="pasos")
    assert close(lay.pictures[0].size_mm, (33.75, 45))
    lay = PaperLayout.create([src(300, 200)], "A4", LANDSCAPE, "cela")
    assert close(lay.pictures[0].size_mm, (287, 287 * 2 / 3))
    lay = PaperLayout.create([src(200, 400)], "A4", LANDSCAPE, "cela")
    assert close(lay.pictures[0].size_mm, (100, 200))
    # okrenuta slika prati novu orijentaciju
    lay = PaperLayout.create([src(300, 200)])
    lay.turn(0)
    lay.apply_preset(0, "10x15")
    assert close(lay.pictures[0].size_mm, (100, 150))
    lay.turn(0)                                # 180°: opet položena
    lay.apply_preset(0, "10x15")
    assert close(lay.pictures[0].size_mm, (150, 100))


def test_enlarged():
    lay = PaperLayout.create([src(100, 100, 96.0)])
    assert close(lay.pictures[0].source.natural_mm, (26.4583333, 26.4583333), 1e-4)
    lay.set_width(0, 85)
    assert lay.pictures[0].enlarged is True
    lay.set_width(0, 20)
    assert lay.pictures[0].enlarged is False
    # uz okretanje se poredi sa zamenjenom prirodnom merom
    lay = PaperLayout.create([src(200, 100, 96.0)])   # 52.9 × 26.5 mm
    lay.turn(0)
    lay.set_width(0, 26)
    assert lay.pictures[0].enlarged is False
    lay.set_width(0, 30)
    assert lay.pictures[0].enlarged is True
    lay.turn(0)                                       # 180°: opet 52.9 × 26.5 mm
    lay.set_width(0, 52)
    assert lay.pictures[0].enlarged is False
    lay.set_width(0, 54)
    assert lay.pictures[0].enlarged is True


def test_turn():
    lay = PaperLayout.create([src(400, 200)])
    lay.set_width(0, 100)
    lay.move(0, 20, 30, snap=False)
    assert close(lay.pictures[0].size_mm, (100, 50))
    lay.turn(0)
    assert lay.pictures[0].turned == 90
    assert close(lay.pictures[0].size_mm, (50, 100))
    assert close(lay.rect(0), (20, 30, 70, 130))
    lay.turn(0)                                # dva puta = 180°, prvobitna mera
    assert lay.pictures[0].turned == 180 and close(lay.pictures[0].size_mm, (100, 50))
    assert close(lay.rect(0), (20, 30, 120, 80))
    lay.turn(0)
    assert lay.pictures[0].turned == 270 and close(lay.pictures[0].size_mm, (50, 100))
    lay.turn(0)                                # četiri puta = 0°
    assert lay.pictures[0].turned == 0 and close(lay.pictures[0].size_mm, (100, 50))
    assert Picture(src(400, 200), 100, 180).size_mm == (100, 50)
    assert close(Picture(src(400, 200), 50, 270).size_mm, (50, 100))
    # uz desnu ivicu: posle okretanja i dalje cela na papiru, y isti
    lay = PaperLayout.create([src(200, 400)])
    lay.set_width(0, 50)
    lay.move(0, 160, 40, snap=False)
    assert close(lay.rect(0), (160, 40, 210, 140))
    lay.turn(0)
    assert close(lay.pictures[0].size_mm, (100, 50))
    assert inside_paper(lay, 0) and close(lay.rect(0), (110, 40, 210, 90))
    # velika slika na položenom papiru: posle okretanja staje u papir
    lay = PaperLayout.create([src(400, 200)], "A4", LANDSCAPE)
    lay.set_width(0, 290)
    lay.turn(0)
    w, h = lay.pictures[0].size_mm
    assert close(h, 210) and close(w, 105) and inside_paper(lay, 0)


def test_pack():
    lay = card_layout(3)
    assert [(p.x, p.y, p.page) for p in lay.placements] == [(5, 5, 0), (95, 5, 0), (5, 65, 0)]
    assert lay.page_count == 1 and lay.manually_moved is False
    assert close(lay.rect(2), (5, 65, 90, 120))
    # početna veličina šira od sigurne površine -> „cela“, na svojoj strani
    lay = PaperLayout.create([src(850, 550), src(400, 200), src(850, 550)])
    lay.set_width(0, 85)
    lay.set_width(2, 85)
    lay.pictures[1].width_mm = 208             # kao početna veličina: korisnik je nije zadao
    lay.pack()
    assert close(lay.pictures[1].size_mm, (200, 100))
    assert [(p.x, p.y, p.page) for p in lay.placements] == [(5, 5, 0), (5, 5, 1), (5, 5, 2)]
    assert lay.page_count == 3
    # ista mera upisana rukom ostaje tačna: slaže se kao ostale, uz ivicu papira
    lay.set_width(1, 208)
    lay.pack()
    assert close(lay.pictures[1].size_mm, (208, 104))
    assert [(p.x, p.y, p.page) for p in lay.placements] == [(5, 5, 0), (2, 65, 0), (5, 174, 0)]
    assert lay.page_count == 1 and not lay.overlaps() and all_on_paper(lay)
    # slika koja ne stane prelazi na stranu 1
    lay = PaperLayout.create([src(200, 300) for _ in range(3)])
    for i in range(3):
        lay.set_width(i, 95)                   # 95 × 142,5
    lay.pack()
    # 5..100 i 105..200; treća: novi red na y = 152,5, a 152,5 + 142,5 > 292 -> strana 1
    assert [(p.x, p.y, p.page) for p in lay.placements] == [(5, 5, 0), (105, 5, 0), (5, 5, 1)]
    assert lay.page_count == 2 and not lay.overlaps()
    # kopije idu redom, odmah posle svoje slike
    lay = card_layout(2)
    lay.pictures[0].copies = 2
    lay.pack()
    assert [p.picture for p in lay.placements] == [0, 0, 1]
    assert [(p.x, p.y) for p in lay.placements] == [(5, 5), (95, 5), (5, 65)]


def test_pack_many():
    lay = card_layout(5)
    t0 = time.perf_counter()
    for i in range(5):
        lay.set_copies(i, 50)
    lay.pack()
    took = time.perf_counter() - t0
    assert len(lay.placements) == 250
    assert [p.picture for p in lay.placements] == [i for i in range(5) for _ in range(50)]
    assert not lay.overlaps()
    pw, ph = lay.page_size()
    for i, p in enumerate(lay.placements):
        x0, y0, x1, y1 = lay.rect(i)
        assert x0 >= pl.SAFE_MM - 1e-6 and y0 >= pl.SAFE_MM - 1e-6, (i, p)
        assert x1 <= pw - pl.SAFE_MM + 1e-6 and y1 <= ph - pl.SAFE_MM + 1e-6, (i, p)
    assert lay.page_count >= 25 and lay.used_page_count() == lay.page_count
    assert took <= 0.5, took
    # i samo dodavanje kopija (bez pack) ostaje bez preklapanja i brzo
    lay = card_layout(5)
    t0 = time.perf_counter()
    for i in range(5):
        lay.set_copies(i, 50)
    took = time.perf_counter() - t0
    assert len(lay.placements) == 250 and not lay.overlaps()
    assert all(inside_paper(lay, i) for i in range(250))
    assert took <= 0.5, took


def test_copies():
    lay = card_layout(2)
    lay.move(1, 60, 70, snap=False)
    assert close(lay.rect(1), (60, 70, 145, 125))
    lay.set_copies(0, 3)
    assert lay.pictures[0].copies == 3
    mine = [i for i, p in enumerate(lay.placements) if p.picture == 0]
    assert len(mine) == 3 and mine[0] == 0
    assert not lay.overlaps()
    pw, ph = lay.page_size()
    s, g = pl.SAFE_MM, pl.GAP_MM
    other = lay.rect(1)
    for i in mine[1:]:
        x0, y0, x1, y1 = lay.rect(i)
        assert lay.placements[i].page == 0
        assert x0 >= s and y0 >= s and x1 <= pw - s and y1 <= ph - s
        # razmak GAP_MM od ručno pomerene slike
        assert x1 + g <= other[0] or other[2] + g <= x0 or y1 + g <= other[1] or other[3] + g <= y0
    assert [(lay.placements[i].x, lay.placements[i].y) for i in mine[1:]] == [(95, 5), (5, 130)]
    # smanjenje uklanja poslednje dodate
    lay.set_copies(0, 1)
    assert lay.pictures[0].copies == 1
    assert [(p.picture, p.x, p.y) for p in lay.placements] == [(0, 5, 5), (1, 60, 70)]
    lay.set_copies(0, 0)
    assert lay.pictures[0].copies == 1 and len(lay.placements) == 2
    lay.set_copies(0, 99)
    assert lay.pictures[0].copies == pl.MAX_COPIES
    assert sum(p.picture == 0 for p in lay.placements) == pl.MAX_COPIES and not lay.overlaps()
    assert lay.page_count > 1
    # nema mesta (cela strana 200 × 266,7) -> nova strana
    lay = PaperLayout.create([src(300, 400)])
    lay.apply_preset(0, "cela")
    lay.set_copies(0, 2)
    assert [(p.x, p.y, p.page) for p in lay.placements] == [(5, 5, 0), (5, 5, 1)]
    assert lay.page_count == 2


def test_move_snap_clamp():
    lay = card_layout(2)
    lay.move(1, 100, 160, snap=False)          # druga slika: 100..185 × 160..215
    assert close(lay.rect(1), (100, 160, 185, 215))
    # zaokruživanje na 1 mm, ništa blizu
    guides = lay.move(0, 33.4, 90.6)
    assert (lay.placements[0].x, lay.placements[0].y) == (33, 91) and guides == []
    assert lay.manually_moved is True
    # x = 3,4: bez lepljenja daje 3 (sa lepljenjem bi se zalepila za sigurnu ivicu 5)
    assert lay.move(0, 3.4, 90.6, snap=False) == [] and lay.placements[0].x == 3
    assert lay.move(0, 3.4, 90.6) == [("x", 5)] and lay.placements[0].x == 5
    # 1,2 mm od leve ivice druge slike (x0 = 100): desna ivica se lepi tačno uz nju
    guides = lay.move(0, 100 - 85 - 1.2, 30)
    assert lay.placements[0].x == 15 and ("x", 100) in guides
    # razmak GAP_MM: desna ivica na 100 - 5 = 95
    guides = lay.move(0, 95 - 85 + 1.0, 30)
    assert lay.placements[0].x == 10 and ("x", 95) in guides
    # gornja ivica 1,2 mm ispod donje ivice druge slike (y1 = 215)
    guides = lay.move(0, 40, 216.2)
    assert (lay.placements[0].x, lay.placements[0].y) == (40, 215) and guides == [("y", 215)]
    # sredina papira: sredina slike (42,5) na 105 ± 1,5
    guides = lay.move(0, 105 - 42.5 + 1.5, 30)
    assert lay.placements[0].x == 62.5 and ("x", 105) in guides
    # sredina papira po y: 148,5; gornja ivica na 147,7 -> 148,5
    lay.move(1, 150, 240, snap=False)          # x se ograničava na 210 - 85
    assert close(lay.rect(1), (125, 240, 210, 295))
    guides = lay.move(0, 20, 147.7)
    assert lay.placements[0].y == 148.5 and ("y", 148.5) in guides
    # snap=False ne lepi
    assert lay.move(0, 105 - 42.5 + 1.5, 147.7, snap=False) == []
    assert (lay.placements[0].x, lay.placements[0].y) == (64, 148)
    # izlazak s papira se ograničava
    assert lay.move(0, -30, -40, snap=False) == []
    assert (lay.placements[0].x, lay.placements[0].y) == (0, 0)
    assert lay.move(0, 500, 500) == []
    assert (lay.placements[0].x, lay.placements[0].y) == (210 - 85, 297 - 55)
    assert inside_paper(lay, 0)
    # nudge: bez lepljenja, ograničeno
    lay.move(0, 40, 40)
    lay.nudge(0, 1, 0)
    lay.nudge(0, 0, -10)
    assert (lay.placements[0].x, lay.placements[0].y) == (41, 30)
    lay.nudge(0, -100, 0)
    assert lay.placements[0].x == 0
    lay.nudge(0, 1, 0)
    assert lay.placements[0].x == 1      # bez lepljenja za sigurnu ivicu
    # druge strane se ne gledaju pri lepljenju
    lay.add_page()
    lay.move_to_page(1, 1)
    guides = lay.move(0, 100 - 85 - 1.2, 100)
    assert lay.placements[0].x == 14 and guides == []


def all_on_paper(lay):
    return all(inside_paper(lay, i) for i in range(len(lay.placements)))


def test_always_on_paper():
    # izdužene trake (~1:42 i 1:100): kraća strana MIN_MM, duža do papira, a ipak na papiru
    for paper, orient in (("A4", PORTRAIT), ("A4", LANDSCAPE), ("Letter", PORTRAIT)):
        lay = PaperLayout.create([src(4200, 100), src(10, 1000), src(6000, 100)], paper, orient)
        assert all_on_paper(lay), [(p.x, p.y, p.page) for p in lay.placements]
        assert lay.used_page_count() == 3 and not lay.overlaps()
        for i in range(3):
            lay.set_copies(i, 3)
        assert len(lay.placements) == 9 and all_on_paper(lay)
        lay.pack()
        assert all_on_paper(lay) and not lay.overlaps()
        lay.set_paper("Letter" if paper == "A4" else "A4", LANDSCAPE)
        assert all_on_paper(lay)
    lay = PaperLayout.create([src(4200, 100)])
    pw, _ = lay.page_size()
    assert close(lay.pictures[0].size_mm, (pw, pl.MIN_MM)) and close(lay.rect(0)[::2], (0, pw))
    lay = PaperLayout.create([src(10, 1000)])
    _, ph = lay.page_size()
    assert close(lay.rect(0)[1::2], (0, ph))
    # promena veličine uz ivicu: slika se vraća na papir (sve kopije)
    lay = card_layout(1)
    lay.set_copies(0, 2)
    lay.move(0, 125, 242, snap=False)          # donji desni ugao (210 - 85, 297 - 55)
    lay.move(1, 0, 242, snap=False)            # donja ivica
    lay.set_width(0, 150)
    assert all_on_paper(lay) and close(lay.rect(0), (60, 297 - 150 * 55 / 85, 210, 297))
    lay.set_height(0, 200)
    assert all_on_paper(lay)
    lay.set_width(0, 85)
    lay.move(0, 125, 242, snap=False)
    lay.apply_preset(0, "cela")
    assert all_on_paper(lay)
    lay.apply_preset(0, "13x18")
    lay.move(0, 500, 500, snap=False)
    lay.turn(0)
    assert all_on_paper(lay)
    lay.turn(0)
    assert all_on_paper(lay)
    # nudge i move izvan papira
    lay.nudge(0, 999, 999)
    lay.nudge(1, -999, -999)
    assert all_on_paper(lay)


def test_overlaps():
    lay = card_layout(3)
    assert lay.overlaps() == set()
    lay.move(2, 5, 200, snap=False)            # treća daleko
    lay.move(1, 50, 30, snap=False)            # seče sliku 0 (5..90, 5..60)
    assert lay.overlaps() == {0, 1}
    lay.move(1, 90, 5, snap=False)             # samo dodiruje ivicom
    assert lay.overlaps() == set()
    lay.move(2, 5, 60, snap=False)             # dodiruje donju ivicu slike 0
    assert lay.overlaps() == set()
    lay.move(2, 30, 40, snap=False)            # seče 0 i 1
    assert lay.overlaps() == {0, 1, 2}
    lay.add_page()
    lay.move_to_page(2, 1)
    assert lay.overlaps() == set()
    lay.move(1, 50, 30, snap=False)
    lay.move_to_page(1, 1)
    assert lay.overlaps() == {1, 2}


def test_pages():
    lay = card_layout(2)
    assert lay.page_count == 1 and lay.used_page_count() == 1
    lay.add_page()
    assert lay.page_count == 2 and lay.used_page_count() == 1
    lay.add_page()
    assert lay.page_count == 3 and lay.used_page_count() == 1
    lay.move_to_page(1, 2)
    assert lay.placements[1].page == 2 and lay.manually_moved is True
    assert lay.used_page_count() == 3              # prazna strana 1 u sredini se broji
    lay.add_page()
    assert lay.page_count == 4 and lay.used_page_count() == 3
    for bad in (-1, 4):
        try:
            lay.move_to_page(0, bad)
        except ValueError:
            pass
        else:
            raise AssertionError(bad)


def test_set_paper_repacks():
    lay = card_layout(3)
    assert lay.manually_moved is False
    lay.move(0, 100, 200)
    assert lay.manually_moved is True
    lay.set_paper("Letter", LANDSCAPE)
    assert lay.paper == "Letter" and lay.orientation == LANDSCAPE
    assert close(lay.page_size(), (279.4, 215.9))
    assert lay.manually_moved is False
    assert [(p.x, p.y, p.page) for p in lay.placements] == [(5, 5, 0), (95, 5, 0), (185, 5, 0)]
    # mera veća od novog papira se smanji na papir (ne na sigurnu površinu)
    lay = PaperLayout.create([src(400, 200)], "A4", LANDSCAPE)
    lay.set_width(0, 290)
    lay.set_paper("A4", PORTRAIT)
    assert close(lay.pictures[0].size_mm, (210, 105)) and inside_paper(lay, 0)
    try:
        lay.set_paper("A5", PORTRAIT)
    except ValueError:
        pass
    else:
        raise AssertionError("A5")


def test_settings_defaults():
    assert pl.settings_defaults({}) == ("A4", "portrait", "")
    assert pl.settings_defaults({"raspored_papir": "A3", "raspored_mera": "x"}) == ("A4", "portrait", "")
    assert pl.settings_defaults({"raspored_papir": "Letter", "raspored_orijentacija": "landscape",
                                 "raspored_mera": "10x15"}) == ("Letter", "landscape", "10x15")
    assert pl.settings_defaults({"raspored_orijentacija": 5, "raspored_mera": None}) == ("A4", "portrait", "")


def test_round_trip():
    sources = [src(850, 550, name="a.jpg"), src(300, 400, name="b.tif", frame=2)]
    lay = PaperLayout.create(sources, "Letter", LANDSCAPE)
    lay.set_width(0, 85)
    lay.turn(0)
    lay.turn(0)                                # 180°
    lay.turn(1)                                # 90°
    lay.apply_preset(1, "10x15")
    lay.set_copies(0, 3)
    lay.move(1, 120.4, 60.2, snap=False)
    lay.add_page()
    lay.move_to_page(2, 1)
    d = json.loads(json.dumps(lay.to_dict()))
    back = PaperLayout.from_dict(d, sources)
    assert (back.paper, back.orientation, back.page_count, back.manually_moved) == \
        (lay.paper, lay.orientation, lay.page_count, lay.manually_moved)
    assert [(p.source, p.width_mm, p.turned, p.copies, p.user_size) for p in back.pictures] == \
        [(p.source, p.width_mm, p.turned, p.copies, p.user_size) for p in lay.pictures]
    assert [p.user_size for p in back.pictures] == [True, True]
    assert PaperLayout.from_dict(lay.to_dict(), sources).pictures[0].user_size is True
    assert [p.turned for p in back.pictures] == [180, 90]
    # stari zapis sa bool: True = 90, False = 0
    old = json.loads(json.dumps(d))
    old["pictures"][0]["turned"], old["pictures"][1]["turned"] = False, True
    assert [p.turned for p in PaperLayout.from_dict(old, sources).pictures] == [0, 90]
    for p in old["pictures"]:                  # zapis bez user_size: mera nije zadata rukom
        del p["user_size"]
    assert [p.user_size for p in PaperLayout.from_dict(old, sources).pictures] == [False, False]
    assert back.placements == lay.placements
    assert [back.rect(i) for i in range(len(back.placements))] == [lay.rect(i) for i in range(len(lay.placements))]
    try:
        PaperLayout.from_dict(d, sources[:1])
    except ValueError:
        pass
    else:
        raise AssertionError("broj izvora")


def test_start_size():
    """Bez zapamćene mere: prirodna veličina (iz dpi) ako staje u sigurnu površinu, inače „Cela strana“."""
    card = src(1004, 650, 300.0)                     # vizitkarta skenirana na 300 dpi
    lay = PaperLayout.create([card])
    assert close(lay.pictures[0].size_mm, (1004 / 300 * 25.4, 650 / 300 * 25.4)), lay.pictures[0].size_mm
    assert close(lay.pictures[0].size_mm, (85, 55), 0.05) and lay.pictures[0].enlarged is False
    tiny = src(100, 100, 96.0)
    lay = PaperLayout.create([tiny])
    assert close(lay.pictures[0].size_mm, tiny.natural_mm) and not lay.pictures[0].enlarged
    # telefon (4032 × 3024 na 72 dpi = 1422 mm): ne staje -> cela strana
    lay = PaperLayout.create([src(4032, 3024, 72.0)])
    assert close(lay.pictures[0].size_mm, (200, 150)), lay.pictures[0].size_mm
    # 250 × 150 mm: ne staje na uspravan A4 (200 mm), staje na položen (287 × 200)
    wide = src(round(250 / 25.4 * 100), round(150 / 25.4 * 100), 100.0)
    assert close(PaperLayout.create([wide]).pictures[0].size_mm[0], 200)
    assert close(PaperLayout.create([wide], "A4", LANDSCAPE).pictures[0].size_mm, wide.natural_mm)
    # tačno sigurna površina staje
    edge = src(round(200 / 25.4 * 254), round(100 / 25.4 * 254), 254.0)
    assert close(PaperLayout.create([edge]).pictures[0].size_mm, edge.natural_mm)
    # zapamćena brza mera ima prednost
    lay = PaperLayout.create([card, tiny], preset="10x15")
    assert close(lay.pictures[0].size_mm[0], 150) and close(lay.pictures[1].size_mm, (100, 100))
    # dve vizitkarte od 300 dpi odmah stoje jedna pored druge na prvoj strani
    lay = PaperLayout.create([card, card])
    assert [(p.page, p.y) for p in lay.placements] == [(0, 5), (0, 5)] and lay.page_count == 1, lay.placements


def test_apply_to_all():
    sources = [src(300, 200, 10), src(200, 300, 10), src(400, 400, 10)]
    lay = PaperLayout.create(sources, preset="cela")
    lay.apply_to_all(0, "10x15")               # brza mera: svaka slika prati svoju orijentaciju
    assert close(lay.pictures[0].size_mm, (150, 100))
    assert close(lay.pictures[1].size_mm, (100, 150))
    assert close(lay.pictures[2].size_mm, (100, 100))
    # tačna mera po meri: isti okvir (okrenut da prati sliku), odnos stranica svake slike ostaje
    lay.set_width(0, 90)                       # 90 × 60
    lay.apply_to_all(0, None)
    assert close(lay.pictures[0].size_mm, (90, 60))
    assert close(lay.pictures[1].size_mm, (60, 90))
    assert close(lay.pictures[2].size_mm, (60, 60))
    # okrenuta slika: okvir prati ono što se vidi
    lay.turn(1)                                # sada položena 90 × 60
    lay.apply_to_all(1, None)
    assert close(lay.pictures[0].size_mm, (90, 60)) and close(lay.pictures[1].size_mm, (90, 60))
    # i izvorna slika postaje mera koju je korisnik zadao (ne prelazi na „cela“ pri slaganju)
    fresh = PaperLayout.create(sources, preset="cela")
    fresh.apply_to_all(0, None)
    assert all(p.user_size for p in fresh.pictures)
    # „cela“ svima, i na položenom papiru
    lay.set_paper("A4", LANDSCAPE)
    lay.apply_to_all(2, "cela")
    assert close(lay.pictures[0].size_mm, (287, 287 * 2 / 3)) and close(lay.pictures[2].size_mm, (200, 200))
    assert all(inside_paper(lay, i) for i in range(len(lay.placements)))
    try:
        lay.apply_to_all(0, "x")
    except ValueError:
        pass
    else:
        raise AssertionError("nepoznata mera")


def test_user_size_survives_pack():
    """Mera koju je korisnik zadao ostaje tačna (ograničena samo papirom) i kad je veća od sigurne površine;
    „cela“ dobija samo slika na početnoj veličini."""
    huge = src(4032, 3024, 72.0)                     # 1422 mm: počinje na „Cela strana“
    lay = PaperLayout.create([huge])
    assert close(lay.pictures[0].size_mm, (200, 150)) and lay.pictures[0].user_size is False
    lay.pack()
    assert close(lay.pictures[0].size_mm, (200, 150))
    # upis 210 (i 297 -> papir je granica): ostaje posle „Složi ponovo“, na papiru
    for typed in (210, 297):
        lay.set_width(0, typed)
        lay.pack()
        assert close(lay.pictures[0].size_mm, (210, 157.5)), (typed, lay.pictures[0].size_mm)
        assert lay.pictures[0].user_size and all_on_paper(lay)
    # korak preko sigurne površine (strelica) i visina koja gura širinu preko 200
    lay.set_width(0, 200)
    lay.set_width(0, 200.5)
    lay.pack()
    assert close(lay.pictures[0].size_mm[0], 200.5)
    lay.set_height(0, 150.5)
    lay.pack()
    assert close(lay.pictures[0].size_mm[1], 150.5) and lay.pictures[0].size_mm[0] > 200
    # velika ručna mera + mala slika: obe na papiru, bez preklapanja
    for n_small in (1, 3):
        lay = PaperLayout.create([huge] + [src(100, 100, 96.0, name=f"m{k}.png") for k in range(n_small)])
        lay.set_width(0, 210)
        lay.set_copies(0, 2)
        lay.pack()
        assert close(lay.pictures[0].size_mm, (210, 157.5))
        assert all_on_paper(lay) and not lay.overlaps(), [(p.x, p.y, p.page) for p in lay.placements]
        lay.set_paper("A4", LANDSCAPE)        # papir: mera ostaje (staje na 297 × 210)
        assert close(lay.pictures[0].size_mm, (210, 157.5)) and all_on_paper(lay) and not lay.overlaps()
        lay.set_paper("A4", PORTRAIT)
        assert close(lay.pictures[0].size_mm, (210, 157.5)) and all_on_paper(lay) and not lay.overlaps()
    # visoka ručna mera (preko 287 mm visine)
    lay = PaperLayout.create([src(300, 450, 10.0), src(100, 100, 96.0)])
    lay.set_height(0, 297)
    lay.pack()
    assert close(lay.pictures[0].size_mm, (198, 297)) and all_on_paper(lay) and not lay.overlaps()
    # brza mera i „Primeni na sve“ su ručne; zapamćena početna mera nije
    lay = PaperLayout.create([huge, huge], preset="10x15")
    assert [p.user_size for p in lay.pictures] == [False, False]
    lay.apply_preset(0, "9x13")
    assert [p.user_size for p in lay.pictures] == [True, False]
    lay.set_width(0, 205)
    lay.apply_to_all(0, None)
    assert lay.pictures[1].user_size and close(lay.pictures[1].size_mm[0], 205)
    lay.pack()
    assert [round(p.size_mm[0], 6) for p in lay.pictures] == [205, 205] and all_on_paper(lay)
    # okretanje ne menja oznaku: početna slika koja posle okretanja ne staje opet dobija „cela“
    lay = PaperLayout.create([src(round(180 / 25.4 * 100), round(250 / 25.4 * 100), 100.0)])
    assert not lay.pictures[0].user_size and close(lay.pictures[0].size_mm[0], 180, 0.2)
    lay.turn(0)
    lay.pack()
    assert close(lay.pictures[0].size_mm[0], 200) and not lay.pictures[0].user_size


def test_from_dict_clamps():
    """Zapamćen raspored za sliku koja je u međuvremenu promenjena (drugi odnos) ne izlazi sa papira."""
    wide = [src(400, 200, name="a.jpg")]
    lay = PaperLayout.create(wide, preset="cela")      # 200 × 100
    lay.move(0, 5, 190, snap=False)
    d = lay.to_dict()
    tall = [src(200, 400, name="a.jpg")]               # ista putanja, sada uspravna 1:2
    back = PaperLayout.from_dict(d, tall)
    w, h = back.pictures[0].size_mm
    assert h <= 297 + 1e-6 and close(w * 2, h), (w, h)
    assert all_on_paper(back), back.rect(0)
    # i premala mera, kopija van papira i strana van opsega
    d = lay.to_dict()
    d["pictures"][0]["width_mm"] = 0.5
    d["placements"][0].update(x=-40, y=500, page=7)
    back = PaperLayout.from_dict(d, wide)
    assert close(back.pictures[0].size_mm, (10, 5)) and all_on_paper(back), back.rect(0)
    assert back.page_count == 8 and back.placements[0].page == 7
    d["placements"][0]["picture"] = 3
    try:
        PaperLayout.from_dict(d, wide)
    except ValueError:
        pass
    else:
        raise AssertionError("slika van opsega")


def main():
    test_paper_sizes()
    test_size_locked_aspect()
    test_presets()
    test_enlarged()
    test_turn()
    test_pack()
    test_pack_many()
    test_copies()
    test_move_snap_clamp()
    test_always_on_paper()
    test_overlaps()
    test_pages()
    test_set_paper_repacks()
    test_settings_defaults()
    test_round_trip()
    test_start_size()
    test_apply_to_all()
    test_user_size_survives_pack()
    test_from_dict_clamps()
    print("OK")


if __name__ == "__main__":
    main()
