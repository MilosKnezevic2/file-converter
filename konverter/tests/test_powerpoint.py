"""Test za bolji PDF -> PowerPoint (pdf_pptx.py + pdf_pptx_shapes.py).

    py -I -X utf8 konverter\\tests\\test_powerpoint.py

Probni PDF-ovi se prave kroz PowerPoint (oblici, spojnice preko BeginConnect,
grafikoni) i kroz PyMuPDF (mešane veličine strana). Vernost se meri ovako:
PDF -> pptx -> PowerPoint SaveAs PDF -> poređenje početaka (origin) istog teksta.
Postavi KF_KEEP=1 da probni fajlovi ostanu u %TEMP%\\kf_powerpoint.
"""

from __future__ import annotations

import math
import os
import shutil
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import pymupdf  # noqa: E402

import converter  # noqa: E402
import pdf_pptx  # noqa: E402
import pdf_pptx_shapes as S  # noqa: E402

WORK = Path(os.environ.get("TEMP", "C:\\Temp")) / "kf_powerpoint"

# PowerPoint AutoShape tipovi (MsoAutoShapeType) -> očekivani preset
SHAPES = [(1, "Pravougaonik", "rect"), (5, "Zaobljen", "roundRect"), (9, "Elipsa", "ellipse"),
          (7, "Trougao", "triangle"), (33, "Strelica", "rightArrow"), (92, "Zvezda", "star5"),
          (4, "Romb", "diamond"), (51, "Petougao", "homePlate"), (10, "Šestougao", "hexagon"),
          (52, "Ševron", "chevron")]
CHART1 = (["Jan", "Feb", "Mar", "Apr"], [("Prodaja", (12, 19, 7, 15)), ("Trošak", (8, 11, 5, 9))])
CHART2 = (["A", "B", "C", "D", "E"], [("Vrednost", (3.5, 7.25, 2, 9, 5.5))])
ADDCHART2_DEFAULT = [(4.3, 2.5, 3.5, 4.5), (2.4, 4.4, 1.8, 2.8), (2, 2, 3, 5)]


# PowerPoint je jedna instanca za ceo računar; ako ga neko drugi ugasi usred testa,
# pozivi vraćaju „RPC server is unavailable“. Tada se korak ponavlja sa novom instancom.
_GONE = ("-2147023174", "-2147417848", "-2147023170")


def office_step(session, fn, attempts=3):
    import time

    for i in range(attempts):
        try:
            return fn()
        except Exception as e:
            text = f"{e!r} {e.__cause__!r}"
            if i < attempts - 1 and any(code in text for code in _GONE):
                print("  PowerPoint je prekinuo vezu, ponavljam korak…")
                session._apps.pop("PowerPoint", None)
                time.sleep(3)
                continue
            raise


# ====================================================================== probni PDF-ovi

def make_shapes_pdf(session, folder: Path) -> Path:
    """PowerPoint: oblici sa tekstom, spojnice vezane za oblike, tekst, providnost, preliv."""
    ppt = session.app("PowerPoint")
    pres = converter.retry(lambda: ppt.Presentations.Add(WithWindow=False))
    try:
        pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight = 960, 540
        sl = pres.Slides.Add(1, 12)  # ppLayoutBlank
        made = []
        for i, (mso, text, _) in enumerate(SHAPES):
            x, y = 40 + (i % 5) * 180, 60 + (i // 5) * 220
            w, h = (110, 110) if mso == 9 else (120, 80)
            sh = sl.Shapes.AddShape(mso, x, y, w, h)
            sh.TextFrame.TextRange.Text = text
            made.append(sh)

        def connect(kind, a, sa, b, sb, end=2, begin=0, weight=1.5):
            c = sl.Shapes.AddConnector(kind, 0, 0, 10, 10)
            c.ConnectorFormat.BeginConnect(made[a], sa)
            c.ConnectorFormat.EndConnect(made[b], sb)
            c.Line.Weight = weight
            c.Line.EndArrowheadStyle = end
            if begin:
                c.Line.BeginArrowheadStyle = begin

        connect(1, 0, 4, 1, 2)                  # ravna, trougao na kraju
        connect(1, 2, 5, 7, 1, end=2, begin=6)  # ravna, krug na početku
        connect(2, 3, 4, 9, 1)                  # izlomljena
        connect(1, 5, 1, 6, 2, end=1, weight=2)  # obična linija bez strelica

        sl2 = pres.Slides.Add(2, 12)
        tb = sl2.Shapes.AddTextbox(1, 60, 40, 600, 60)
        tb.TextFrame.TextRange.Text = "Naslov probnog slajda"
        tb.TextFrame.TextRange.Font.Size = 32
        tb = sl2.Shapes.AddTextbox(1, 60, 120, 500, 200)
        tb.TextFrame.TextRange.Text = ("Prvi red običnog pasusa sa tekstom.\rDrugi red je malo duži od prvog reda.\r"
                                       "Treći red: čćšđž ČĆŠĐŽ 1234.")
        tb.TextFrame.TextRange.Font.Size = 18
        rot = sl2.Shapes.AddTextbox(1, 700, 200, 200, 40)
        rot.TextFrame.TextRange.Text = "Okrenut tekst"
        rot.Rotation = 270
        tr = sl2.Shapes.AddShape(1, 600, 360, 160, 100)
        tr.Fill.ForeColor.RGB = 0x0000FF
        tr.Fill.Transparency = 0.5
        gr = sl2.Shapes.AddShape(1, 780, 360, 140, 100)
        gr.Fill.TwoColorGradient(1, 1)
        pdf = folder / "oblici.pdf"
        converter.retry(lambda: pres.SaveAs(str(pdf), 32))
    finally:
        converter.retry(lambda: pres.Close())
    return pdf


def make_chart_pdf(session, folder: Path) -> Path:
    """Stubičasti grafikoni sa poznatim podacima (python-pptx), u PDF ih pretvara PowerPoint."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.util import Emu, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(960 * 12700), Emu(540 * 12700)
    for idx, (cats, series) in enumerate((CHART1, CHART2)):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        data = CategoryChartData()
        data.categories = cats
        for name, vals in series:
            data.add_series(name, vals)
        gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(60 * 12700), Emu(40 * 12700),
                                    Emu(640 * 12700), Emu(440 * 12700), data)
        chart = gf.chart
        chart.font.size = Pt(14)
        if idx == 0:
            chart.has_legend = True
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.has_title = True
            chart.chart_title.text_frame.text = "Prodaja po mesecima"
        else:
            chart.has_legend = False
            chart.plots[0].has_data_labels = True
        box = slide.shapes.add_textbox(Emu(740 * 12700), Emu(60 * 12700), Emu(200 * 12700), Emu(40 * 12700))
        box.text_frame.text = "Tekst pored grafikona"
    src = folder / "grafikon.pptx"
    prs.save(str(src))
    out = folder / "grafikon_pdf"
    out.mkdir(exist_ok=True)
    return converter.convert(session, src, "pdf", out_dir=out)


def make_addchart2_pdf(session, folder: Path) -> Path | None:
    """Grafikon kroz PowerPoint AddChart2 (podrazumevani podaci). Bez prozora puca,
    pa se prezentacija otvara sa prozorom koji se odmah umanji."""
    ppt = session.app("PowerPoint")
    pres = None
    try:
        pres = converter.retry(lambda: ppt.Presentations.Add(WithWindow=True))
        try:
            pres.Windows(1).WindowState = 2  # ppWindowMinimized
        except Exception:
            pass
        pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight = 960, 540
        sl = pres.Slides.Add(1, 12)
        converter.retry(lambda: sl.Shapes.AddChart2(-1, 51, 80, 60, 640, 420))  # 51 = xlColumnClustered
        pdf = folder / "addchart2.pdf"
        converter.retry(lambda: pres.SaveAs(str(pdf), 32))
        return pdf
    except Exception as e:
        if any(code in repr(e) for code in _GONE):
            raise
        print("  AddChart2 nije uspeo:", repr(e))
        return None
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass


def make_mixed_pdf(folder: Path) -> Path:
    """PyMuPDF: strane različitih veličina; oblici, linija sa zasebnim trouglom kao strelicom."""
    doc = pymupdf.open()
    for w, h in ((595, 842), (960, 540), (595, 842)):
        page = doc.new_page(width=w, height=h)
        r = pymupdf.Rect(60, 80, 240, 160)
        page.draw_rect(r, color=(0, 0, 0.4), fill=(0.8, 0.9, 1), width=1.5)
        text = "Kutija"
        tw = pymupdf.get_text_length(text, fontname="helv", fontsize=16)
        page.insert_text((r.x0 + (r.width - tw) / 2, r.y0 + r.height / 2 + 5.5), text, fontname="helv", fontsize=16)
        c = pymupdf.Point(420, 120)
        page.draw_circle(c, 50, color=(0.4, 0, 0), fill=(1, 0.85, 0.8), width=1.5)
        # linija od desne sredine pravougaonika do leve tačke kruga + zaseban trougao
        page.draw_line((240, 120), (362, 120), color=(0, 0, 0), width=1.5)
        page.draw_polyline([(361, 116), (370, 120), (361, 124)], color=None, fill=(0, 0, 0), closePath=True)
        page.insert_text((60, 300), "Obican tekst na strani velicine %dx%d." % (w, h), fontname="helv", fontsize=12)
    pdf = folder / "mesano.pdf"
    doc.save(str(pdf))
    return pdf


# ====================================================================== merenje vernosti

def roundtrip(session, pptx: Path) -> Path:
    out = pptx.parent / (pptx.stem + "_rt")
    out.mkdir(exist_ok=True)
    for old in out.glob("*.pdf"):
        old.unlink()
    return office_step(session, lambda: converter.convert(session, pptx, "pdf", out_dir=out))


def _spans(page):
    out = []
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            for s in ln["spans"]:
                if s["text"].strip():
                    out.append((s["text"].strip(), s["origin"], s["bbox"]))
    return out


def text_offsets(orig: Path, rt: Path, skip=None):
    """Za svaki komad teksta iz originala: pomeraj početka (pt) do istog teksta posle
    povratka kroz PowerPoint. skip(strana, bbox) -> True za tekst koji se ne meri."""
    a, b = pymupdf.open(str(orig)), pymupdf.open(str(rt))
    found, missing = [], []
    for pa, pb in zip(a, b):
        s = min(pb.rect.width / pa.rect.width, pb.rect.height / pa.rect.height)
        ox, oy = (pb.rect.width - pa.rect.width * s) / 2, (pb.rect.height - pa.rect.height * s) / 2
        rt_spans = _spans(pb)
        for text, o, bbox in _spans(pa):
            if skip and skip(pa.number, bbox):
                continue
            want = (ox + o[0] * s, oy + o[1] * s)
            cand = [math.dist(want, q) for t, q, _ in rt_spans if t == text]
            if cand:
                found.append((pa.number, text, min(cand)))
            else:
                missing.append((pa.number, text))
    return found, missing


def pixel_diff(orig: Path, rt: Path) -> float:
    """Srednja apsolutna razlika sivih piksela (0-255) između originala i povratka, 50 dpi."""
    a, b = pymupdf.open(str(orig)), pymupdf.open(str(rt))
    total = n = 0
    for pa, pb in zip(a, b):
        ia = pa.get_pixmap(dpi=50, colorspace=pymupdf.csGRAY)
        ib = pb.get_pixmap(dpi=50, colorspace=pymupdf.csGRAY, clip=pb.rect)
        if (ia.width, ia.height) != (ib.width, ib.height):
            continue
        sa, sb = ia.samples, ib.samples
        total += sum(abs(x - y) for x, y in zip(sa, sb))
        n += len(sa)
    return total / n if n else float("nan")


def bars_of(pdf: Path):
    """Popunjeni pravougaonici po strani (za poređenje stubova grafikona)."""
    out = []
    for page in pymupdf.open(str(pdf)):
        rs = []
        for d in page.get_drawings():
            r = S._bar_rects(d)
            if r and d["rect"].width < page.rect.width * 0.9:
                rs += r
        out.append(sorted(rs))
    return out


def measure(session, pdf: Path, pptx: Path, label: str, skip=None, module=pdf_pptx, **kw):
    report = module.convert(pdf, pptx, **kw)
    rt = roundtrip(session, pptx)
    found, missing = text_offsets(pdf, rt, skip)
    worst = max((f[2] for f in found), default=0.0)
    over = [f for f in found if f[2] >= 1.0]
    diff = pixel_diff(pdf, rt)
    print(f"  {label}: tekst {len(found)} komada, najveći pomeraj {worst:.2f} pt, >=1 pt: {len(over)}, "
          f"nije nađeno: {len(missing)}, razlika piksela {diff:.2f}")
    for f in over[:8]:
        print("     pomeraj", f)
    for m in missing[:8]:
        print("     nema", m)
    return report, rt, found, missing, diff


# ====================================================================== provere pptx-a

def pptx_xml(pptx: Path, slide: int) -> str:
    with zipfile.ZipFile(pptx) as z:
        return z.read(f"ppt/slides/slide{slide}.xml").decode("utf-8")


def slide_parts(pptx: Path, slide: int):
    from pptx import Presentation

    prs = Presentation(str(pptx))
    return prs, prs.slides[slide - 1]


def check_shapes(pptx: Path):
    from pptx.oxml.ns import qn

    prs, slide = slide_parts(pptx, 1)
    by_text = {}
    for sh in slide.shapes:
        el = sh._element
        geom = el.find(".//" + qn("a:prstGeom"))
        if sh.has_text_frame and sh.text_frame.text.strip():
            by_text[sh.text_frame.text.replace("\n", "").replace("\x0b", "")] = (geom.get("prst") if geom is not None else "custGeom", sh)
    for _, text, prst in SHAPES:
        assert text in by_text, f"tekst „{text}“ nije u obliku"
        got, sh = by_text[text]
        assert got == prst, f"„{text}“: očekivan preset {prst}, dobijen {got}"
        assert sh.shape_type != 17, f"„{text}“ je i dalje zaseban text box"
    ids = {sh.shape_id: by_text_key for by_text_key, (_, sh) in by_text.items()}
    cxns = [sh._element for sh in slide.shapes if sh._element.tag == qn("p:cxnSp")]
    assert len(cxns) >= 4, f"očekivane 4 spojnice, ima {len(cxns)}"
    bound = 0
    pairs = []
    for el in cxns:
        st = el.find(".//" + qn("a:stCxn"))
        en = el.find(".//" + qn("a:endCxn"))
        if st is not None and en is not None:
            bound += 1
            pairs.append({ids.get(int(st.get("id"))), ids.get(int(en.get("id")))})
    assert bound == 4, f"sve 4 spojnice treba da budu vezane na oba kraja, vezano {bound}"
    for a, b in (("Pravougaonik", "Zaobljen"), ("Elipsa", "Petougao"), ("Trougao", "Ševron"), ("Zvezda", "Romb")):
        assert {a, b} in pairs, f"nema spojnice {a} – {b}"
    xml = pptx_xml(pptx, 1)
    assert xml.count('type="triangle"') == 3, "vrhovi strelica treba da su headEnd/tailEnd"
    assert 'type="oval"' in xml
    assert "bentConnector3" in xml
    # zasebnih trouglova (vrhova strelica) više nema: freeform oblika na slajdu 1 nema
    assert "custGeom" not in xml, "ostao je slobodan oblik (verovatno vrh strelice)"
    return len(cxns)


def check_charts(pptx: Path, expected, exact: bool, major: float):
    from pptx import Presentation

    prs = Presentation(str(pptx))
    for slide, (cats, series) in zip(prs.slides, expected):
        charts = [sh for sh in slide.shapes if sh.has_chart]
        assert len(charts) == 1, f"očekivan 1 grafikon, ima {len(charts)}"
        chart = charts[0].chart
        plot = chart.plots[0]
        assert list(plot.categories) == list(cats), (list(plot.categories), cats)
        assert len(plot.series) == len(series)
        for ser, (name, vals) in zip(plot.series, series):
            if name is not None and chart.has_legend:
                assert ser.name == name, (ser.name, name)
            for got, want in zip(ser.values, vals):
                tol = 1e-9 if exact else 0.02 * major
                assert abs(got - want) <= tol, f"{name}: {got} != {want}"
        texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
        assert any("Tekst pored grafikona" in t for t in texts)
        for t in texts:
            assert t.strip() not in cats, "natpis kategorije je ostao kao zaseban tekst"


def compare_bars(orig: Path, rt: Path):
    """Najveće odstupanje ivica stubova (mali kvadrati legende se ne računaju)."""
    worst = 0.0
    for ra, rb in zip(bars_of(orig), bars_of(rt)):
        ra = [r for r in ra if r[2] - r[0] > 12]
        rb = [r for r in rb if r[2] - r[0] > 12]
        assert len(ra) == len(rb), f"broj stubova {len(ra)} != {len(rb)}"
        for a, b in zip(ra, rb):
            worst = max(worst, max(abs(u - v) for u, v in zip(a, b)))
    return worst


def check_slide_sizes(pdf: Path, folder: Path):
    from pptx import Presentation

    want = {"auto": (595, 842), "first": (595, 842), "16:9": (540, 960), "4:3": (540, 720), "A4": (595.28, 841.89)}
    for mode, (w, h) in want.items():
        dst = folder / f"vel_{mode.replace(':', '_')}.pptx"
        pdf_pptx.convert(pdf, dst, slide_size=mode)
        prs = Presentation(str(dst))
        gw, gh = prs.slide_width / 12700, prs.slide_height / 12700
        assert abs(gw - w) < 0.6 and abs(gh - h) < 0.6, f"{mode}: {gw}x{gh}, očekivano {w}x{h}"
    # strana 16:9 na uspravnom slajdu je umanjena i centrirana po visini
    prs = Presentation(str(folder / "vel_auto.pptx"))
    s2 = prs.slides[1]
    rects = [sh for sh in s2.shapes if sh._element.find(".//{*}prstGeom") is not None
             and sh._element.find(".//{*}prstGeom").get("prst") == "rect"]
    assert rects, "nema pravougaonika na drugom slajdu"
    k = 595 / 960
    top = (842 - 540 * k) / 2
    assert abs(rects[0].top / 12700 - (top + 80 * k)) < 1.0, rects[0].top / 12700
    assert abs(rects[0].left / 12700 - 60 * k) < 1.0
    # ista veličina strane i slajda: „first“ sa prvom stranom 16:9
    doc = pymupdf.open(str(pdf))
    doc.move_page(1, 0)
    first = folder / "prva_siroka.pdf"
    doc.save(str(first))
    dst = folder / "prva.pptx"
    pdf_pptx.convert(first, dst, slide_size="first")
    prs = Presentation(str(dst))
    assert (round(prs.slide_width / 12700), round(prs.slide_height / 12700)) == (960, 540)


def check_mixed(pptx: Path):
    from pptx.oxml.ns import qn

    prs, slide = slide_parts(pptx, 1)
    xml = pptx_xml(pptx, 1)
    assert 'prst="rect"' in xml and 'prst="ellipse"' in xml
    boxes = [sh for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip() == "Kutija"]
    assert boxes and boxes[0]._element.find(".//" + qn("a:prstGeom")).get("prst") == "rect", "„Kutija“ nije u pravougaoniku"
    cx = [sh._element for sh in slide.shapes if sh._element.tag == qn("p:cxnSp")]
    assert len(cx) == 1
    assert cx[0].find(".//" + qn("a:stCxn")) is not None and cx[0].find(".//" + qn("a:endCxn")) is not None
    assert cx[0].find(".//" + qn("a:tailEnd")) is not None
    assert "custGeom" not in xml


# ====================================================================== jedinični testovi

def unit_tests():
    # prepoznavanje svih preseta iz same geometrije (i okrenutih)
    for name in S.PRESETS:
        for w, h in ((120, 80), (60, 140)):
            g = S.preset_geometry(name, w, h)
            if "pts" not in g:
                continue
            for fv in (False, True):
                pts = [(10 + x, 20 + (h - y if fv else y)) for x, y in g["pts"]]
                items = [("l", pymupdf.Point(*a), pymupdf.Point(*b)) for a, b in zip(pts, pts[1:] + pts[:1])]
                m = S.match_preset({"items": items, "fill": (1, 0, 0), "closePath": True})
                assert m is not None, (name, w, h, fv)
                twin = {"triangle": "rtTriangle"}.get(name)
                assert m["prst"] in (name, twin) or fv, (name, m["prst"])
                if not fv:
                    assert m["prst"] == name, (name, m["prst"])
    # elipsa iz četiri Bezier krive
    k = 0.5523
    cx, cy, rx, ry = 100, 100, 50, 30
    P = pymupdf.Point
    items = [("c", P(cx - rx, cy), P(cx - rx, cy - k * ry), P(cx - k * rx, cy - ry), P(cx, cy - ry)),
             ("c", P(cx, cy - ry), P(cx + k * rx, cy - ry), P(cx + rx, cy - k * ry), P(cx + rx, cy)),
             ("c", P(cx + rx, cy), P(cx + rx, cy + k * ry), P(cx + k * rx, cy + ry), P(cx, cy + ry)),
             ("c", P(cx, cy + ry), P(cx - k * rx, cy + ry), P(cx - rx, cy + k * ry), P(cx - rx, cy))]
    assert S.match_preset({"items": items, "fill": (0, 0, 1)})["prst"] == "ellipse"
    # nepravilan četvorougao ostaje slobodan oblik
    items = [("l", P(0, 0), P(50, 3)), ("l", P(50, 3), P(47, 40)), ("l", P(47, 40), P(4, 30)), ("l", P(4, 30), P(0, 0))]
    assert S.match_preset({"items": items, "fill": (0, 0, 1)}) is None
    # brojevi sa osa
    for text, val in (("1.234,5", 1234.5), ("1,234.5", 1234.5), ("12%", 0.12), ("−3", -3), ("2,5", 2.5),
                      ("1 000", 1000), ("abc", None), ("", None)):
        assert S.parse_number(text) == val, (text, S.parse_number(text))
    # izlomljena spojnica -> bentConnector3 u sva četiri smera
    for pts in ([(0, 0), (50, 0), (50, 40), (100, 40)], [(100, 40), (50, 40), (50, 0), (0, 0)],
                [(0, 0), (0, 30), (80, 30), (80, 70)], [(80, 70), (80, 30), (0, 30), (0, 0)]):
        geo = S.connector_geometry(pts)
        assert geo and geo[0] == "bentConnector3", pts
        prst, x, y, w, h, rot, fh, fv, adj = geo
        loc0 = S._to_local(pts[0], x + w / 2, y + h / 2, w, h, rot, fh, fv)
        assert math.dist(loc0, (0, 0)) < 0.01
    chart_rejection_test()
    print("  jedinični testovi: OK")


def chart_rejection_test():
    """Stubovi bez natpisa kategorija nisu grafikon (uz objašnjenje), a niz jednakih
    kartica bez ose nije ni grafikon ni razlog za napomenu."""
    from pptx import Presentation

    doc = pymupdf.open()
    page = doc.new_page(width=600, height=400)
    for i, h in enumerate((80, 120, 60)):
        page.draw_rect(pymupdf.Rect(100 + i * 80, 300 - h, 140 + i * 80, 300), color=None, fill=(0.2, 0.4, 0.8))
    page.draw_line((90, 300), (360, 300), color=(0, 0, 0), width=0.75)
    for v, y in ((0, 300), (100, 200)):
        page.insert_text((60, y + 4), str(v), fontsize=10)
    for i in range(3):
        page.draw_rect(pymupdf.Rect(400 + i * 60, 330, 450 + i * 60, 380), color=None, fill=(0.9, 0.6, 0.1))
    pdf, dst = WORK / "nije_grafikon.pdf", WORK / "nije_grafikon.pptx"
    doc.save(str(pdf))
    rep = pdf_pptx.convert(pdf, dst, slide_size="nepoznato")
    assert not rep.get("charts"), rep
    assert len(rep["notes"]) == 1 and "natpis" in rep["notes"][0], rep["notes"]
    prs = Presentation(str(dst))
    assert (prs.slide_width / 12700, prs.slide_height / 12700) == (600, 400)
    xml = pptx_xml(dst, 1)
    assert xml.count('prst="rect"') - xml.count('txBox="1"') == 6  # stubovi i kartice ostaju pravougaonici


# ====================================================================== glavni tok

def main():
    if WORK.exists():
        shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True)
    unit_tests()
    results = {}
    try:
        with converter.OfficeSession() as session:
            shapes_pdf = office_step(session, lambda: make_shapes_pdf(session, WORK))
            chart_pdf = office_step(session, lambda: make_chart_pdf(session, WORK))
            mixed_pdf = make_mixed_pdf(WORK)
            add2_pdf = office_step(session, lambda: make_addchart2_pdf(session, WORK))

            print("Oblici i spojnice:")
            rep, rt, found, missing, diff = measure(session, shapes_pdf, WORK / "oblici.pptx", "posle")
            results["oblici"] = (found, missing, diff, rep)
            assert not missing, missing
            assert max(f[2] for f in found) < 1.0, "tekst je pomeren za 1 pt ili više"
            assert check_shapes(WORK / "oblici.pptx") >= 4
            assert rep["presets"] >= len(SHAPES) and rep["text_in_shapes"] >= len(SHAPES), rep
            assert rep["connector_ends_bound"] == 8, rep

            print("Grafikoni (python-pptx podaci, PowerPoint crtež):")
            chart_text = _chart_text_boxes(chart_pdf)
            rep, rt, found, missing, diff = measure(session, chart_pdf, WORK / "grafikon.pptx", "posle",
                                                    skip=lambda p, b: _in_any(b, chart_text.get(p, [])))
            results["grafikon"] = (found, missing, diff, rep)
            assert rep["charts"] == 2, rep
            check_charts(WORK / "grafikon.pptx", [CHART1], exact=False, major=2)
            check_charts_only(WORK / "grafikon.pptx", 2, CHART2, exact=True)
            assert max(f[2] for f in found) < 1.0
            bar_err = compare_bars(chart_pdf, rt)
            print(f"  stubovi posle povratka: najveće odstupanje ivice {bar_err:.2f} pt")
            assert bar_err < 2.0
            _chart_label_offsets(chart_pdf, rt)

            if add2_pdf:
                print("Grafikon iz AddChart2:")
                rep, rt, found, missing, diff = measure(session, add2_pdf, WORK / "addchart2.pptx", "posle",
                                                        skip=lambda p, b: True)
                results["addchart2"] = (found, missing, diff, rep)
                assert rep["charts"] == 1, rep
                from pptx import Presentation
                chart = [sh for sh in Presentation(str(WORK / "addchart2.pptx")).slides[0].shapes if sh.has_chart][0].chart
                assert list(chart.plots[0].categories) == ["Category 1", "Category 2", "Category 3", "Category 4"]
                for ser, want in zip(chart.plots[0].series, ADDCHART2_DEFAULT):
                    assert all(abs(a - b) <= 0.05 for a, b in zip(ser.values, want)), (list(ser.values), want)
                bar_err = compare_bars(add2_pdf, rt)
                print(f"  stubovi posle povratka: najveće odstupanje ivice {bar_err:.2f} pt")
                assert bar_err < 2.0
                _chart_label_offsets(add2_pdf, rt)

            print("Mešane veličine strana (PyMuPDF):")
            rep, rt, found, missing, diff = measure(session, mixed_pdf, WORK / "mesano.pptx", "posle")
            results["mesano"] = (found, missing, diff, rep)
            check_mixed(WORK / "mesano.pptx")
            assert max(f[2] for f in found) < 1.0
            check_slide_sizes(mixed_pdf, WORK)
            print("  veličine slajda auto/first/16:9/4:3/A4: OK")
    finally:
        if not os.environ.get("KF_KEEP"):
            shutil.rmtree(WORK, ignore_errors=True)
    print("OK")
    return results


def _chart_text_boxes(pdf: Path):
    """Okviri grafikona u originalu (natpisi u njima se mere posebno)."""
    out = {}
    for page in pymupdf.open(str(pdf)):
        drawings = page.get_drawings()
        spans = [s for b in page.get_text("dict")["blocks"] for ln in b.get("lines", []) for s in ln["spans"]
                 if s["text"].strip()]
        charts, _ = S.find_charts(drawings, spans, page.rect)
        out[page.number] = [c["bbox"] for c in charts]
    return out


def _in_any(b, boxes):
    return any(b[0] >= x0 - 1 and b[1] >= y0 - 1 and b[2] <= x1 + 1 and b[3] <= y1 + 1 for x0, y0, x1, y1 in boxes)


def _chart_label_offsets(orig: Path, rt: Path):
    found, missing = text_offsets(orig, rt)
    if found:
        worst = max(f[2] for f in found)
        mean = sum(f[2] for f in found) / len(found)
        print(f"  natpisi u grafikonu: {len(found)} nađeno, prosečan pomeraj {mean:.2f} pt, najveći {worst:.2f} pt, "
              f"nije nađeno {len(missing)}")


def check_charts_only(pptx: Path, slide_no: int, expected, exact: bool):
    from pptx import Presentation

    slide = Presentation(str(pptx)).slides[slide_no - 1]
    chart = [sh for sh in slide.shapes if sh.has_chart][0].chart
    cats, series = expected
    assert list(chart.plots[0].categories) == list(cats)
    for ser, (_, vals) in zip(chart.plots[0].series, series):
        for got, want in zip(ser.values, vals):
            assert abs(got - want) <= (1e-9 if exact else 0.05), (got, want)
    assert chart.plots[0].has_data_labels


if __name__ == "__main__":
    main()
