"""Prepoznavanje grafikona u PDF-u (pored uspravnih stubova iz pdf_pptx_shapes):
vodoravni stubovi, naslagani stubovi, linijski i pita grafikoni.

Svaki prepoznat grafikon je rečnik u istom obliku kao kod stubova (bbox, plot, categories,
series, axis, legend…) sa ključem "kind": "bar" | "stacked" | "line" | "pie", pa ga
pdf_pptx._chart pravi kao pravi PowerPoint grafikon sa podacima. Provere su stroge: kad
nešto ne odgovara (nema ose, natpisa, legenda se ne slaže), crtež ostaje oblici i tekst,
što izgleda isto — samo podaci nisu izmenjivi.
"""

from __future__ import annotations

import math
import statistics
from collections import Counter

import pymupdf

import pdf_pptx_shapes as S


def find(drawings, spans, page_rect):
    """(grafikoni, razlozi) za sve podržane vrste osim uspravnih grupisanih stubova."""
    charts, reasons = [], []
    used: set[int] = set()
    for fn in (_find_horizontal, _find_stacked, _find_lines, _find_pies):
        free = [d for d in drawings if id(d) not in used]
        try:
            found, why = fn(free, spans, page_rect)
        except Exception as e:                              # jedan neobičan crtež ne sme da obori stranu
            found, why = [], [f"{fn.__name__}: {e!r}"]       # i18n: ne (dnevnik)
        for ch in found:
            used |= ch["used_drawings"]
            charts.append(ch)
        reasons += why
    return charts, reasons


# ---------------------------------------------------------------------- vodoravni stubovi

def _tp(x, y):
    """Transpozicija (x, y) -> (−y, −x): vodoravni stubovi postaju uspravni sa osnovom dole,
    prva kategorija (dole) levo; obrnuta je sama sebi."""
    return -y, -x


def _tp_rect(r):
    x0, y0, x1, y1 = r
    return (-y1, -x1, -y0, -x0)


def _tp_item(it):
    out = [it[0]]
    for p in it[1:]:
        if isinstance(p, pymupdf.Rect):
            out.append(pymupdf.Rect(_tp_rect(tuple(p))))
        elif isinstance(p, pymupdf.Quad):
            out.append(pymupdf.Quad(*[pymupdf.Point(*_tp(q.x, q.y)) for q in (p.ul, p.ur, p.ll, p.lr)]))
        elif isinstance(p, pymupdf.Point) or (isinstance(p, tuple) and len(p) == 2):
            out.append(pymupdf.Point(*_tp(p[0], p[1])))
        else:
            out.append(p)
    return tuple(out)


def _find_horizontal(drawings, spans, page_rect):
    back_d, tds = {}, []
    for d in drawings:
        c = dict(d)
        c["rect"] = pymupdf.Rect(_tp_rect(tuple(d["rect"])))
        c["items"] = [_tp_item(it) for it in d["items"]]
        tds.append(c)
        back_d[id(c)] = d
    back_s, tss = {}, []
    for s in spans:
        c = dict(s)
        c["bbox"] = _tp_rect(s["bbox"])
        tss.append(c)
        back_s[id(c)] = s
    pr = pymupdf.Rect(_tp_rect(tuple(page_rect)))
    found, reasons = S.find_charts(tds, tss, pr)
    out = []
    for ch in found:
        ch = dict(ch)
        ch["kind"] = "bar"
        for key in ("bbox", "plot", "legend"):
            if ch.get(key) is not None:
                ch[key] = _tp_rect(ch[key])
        if ch.get("title"):
            ch["title"] = dict(ch["title"], bbox=_tp_rect(ch["title"]["bbox"]), span=back_s.get(id(ch["title"]["span"]), ch["title"]["span"]))
        for key in ("tick_span", "value_span", "data_label_span", "legend_span"):
            if ch.get(key) is not None:
                ch[key] = back_s.get(id(ch[key]), ch[key])
        for key in ("frame", "grid", "val_axis", "cat_axis"):
            if ch.get(key) is not None:
                ch[key] = back_d.get(id(ch[key]), ch[key])
        ch["used_drawings"] = {id(back_d[k]) for k in ch["used_drawings"] if k in back_d}
        ch["used_spans"] = {id(back_s[k]) for k in ch["used_spans"] if k in back_s}
        ch["bars"] = [(_tp_rect(r), c) for r, c in ch["bars"]]
        if not any(sr.get("name") for sr in ch["series"]):
            keys = {S._rgb_key(sr["fill"]) for sr in ch["series"]}
            legend, items = _legend([d for d in drawings if id(d) not in ch["used_drawings"]], spans, keys,
                                    ch["used_spans"])
            if legend and set(legend) == keys:
                for sr in ch["series"]:
                    sr["name"] = legend[S._rgb_key(sr["fill"])][0]
                ch["legend"] = S._legend_box(items)
                ch["legend_span"] = items[0][1]
                ch["used_drawings"] |= {id(d) for d, _, _ in items}
                ch["used_spans"] |= {id(s) for _, s, _ in items}
        out.append(ch)
    return out, [f"vodoravni: {r}" for r in reasons]       # i18n: ne (dnevnik)


# ---------------------------------------------------------------------- zajedničko

def _rects(drawings, page_rect):
    area = page_rect.width * page_rect.height
    out = []
    for d in drawings:
        for r in S._bar_rects(d) or []:
            w, h = r[2] - r[0], r[3] - r[1]
            if w >= 1.5 and h >= 0.3 and w * h < 0.25 * area:
                out.append(dict(r=r, color=S._rgb_key(d["fill"]), fill=d["fill"], d=d))
    return out


def _axis_fit(spans, plot_x0, top, base, tick_ys, exclude=()):
    """Brojevi levo od oblasti crtanja -> linearno preslikavanje y -> vrednost (kao kod stubova)."""
    nums = []
    for s in spans:
        if id(s) in exclude:
            continue
        v = S.parse_number(s["text"])
        if v is None:
            continue
        b = s["bbox"]
        if plot_x0 - 90 <= b[2] <= plot_x0 + 2 and top - max(60, 0.5 * (base - top)) <= b[1] and b[3] <= base + 30:
            nums.append((s, v))
    if len(nums) < 2:
        return None, []
    right = Counter(round(s["bbox"][2]) for s, _ in nums).most_common(1)[0][0]
    nums = sorted([(s, v) for s, v in nums if abs(s["bbox"][2] - right) <= 3], key=lambda sv: sv[0]["bbox"][1])
    if len(nums) < 2:
        return None, []
    yc = [(s["bbox"][1] + s["bbox"][3]) / 2 for s, _ in nums]
    sp = statistics.median(b - a for a, b in zip(yc, yc[1:]))
    ys = []
    for y in yc:
        cand = min(tick_ys, key=lambda t: abs(t - y)) if tick_ys else None
        ys.append(cand if cand is not None and abs(cand - y) < sp / 3 else y)
    vals = [(y, v, s) for y, (s, v) in zip(ys, nums)]
    n = len(vals)
    my, mv = sum(y for y, _, _ in vals) / n, sum(v for _, v, _ in vals) / n
    sxx = sum((y - my) ** 2 for y, _, _ in vals)
    if sxx <= 0:
        return None, []
    slope = sum((y - my) * (v - mv) for y, v, _ in vals) / sxx
    icpt = mv - slope * my
    res = max(abs(icpt + slope * y - v) for y, v, _ in vals)
    vs = sorted(v for _, v, _ in vals)
    major = statistics.median(b - a for a, b in zip(vs, vs[1:]))
    if slope >= 0 or major <= 0 or res > 0.08 * major:
        return None, []
    return (icpt, slope, vs[0], vs[-1], major), vals


def _grid(drawings, x0, x1, top, base):
    """Vodoravne linije mreže i ose unutar oblasti: (y-ovi, crteži linija, osa kategorija).
    Crtice podele (kratke linije uz ose) idu u linije, a grafikon dobija podele na osama."""
    ys, lines, cat_axis, val_axis = [], [], None, None
    ticks = []
    for d in drawings:
        if d.get("type") != "s" or d.get("color") is None:
            continue
        subs = S.segments(d["items"])
        if not subs or any(s[0] != "l" for sub in subs for s in sub):
            continue
        segs = [s for sub in subs for s in sub]
        r = d["rect"]
        if r.x0 < x0 - 60 or r.x1 > x1 + 60 or r.y1 > base + 12 or r.y0 < top - 200:
            continue
        horiz = all(abs(s[1][1] - s[2][1]) < 0.05 for s in segs)
        vert = all(abs(s[1][0] - s[2][0]) < 0.05 for s in segs)
        if horiz and all(abs(s[1][0] - s[2][0]) > 0.8 * (x1 - x0) for s in segs):
            lines.append(d)
            for s in segs:
                if abs(s[1][1] - base) <= 0.8:
                    cat_axis = d
                else:
                    ys.append(s[1][1])
        elif vert and all(abs(s[1][1] - s[2][1]) > 20 for s in segs):
            lines.append(d)
            val_axis = d
        elif len(segs) >= 2 and all(math.hypot(s[2][0] - s[1][0], s[2][1] - s[1][1]) <= 12 for s in segs)                 and (horiz or vert):
            ticks.append(d)
    lines += ticks
    _grid.ticks = bool(ticks)
    return sorted(set(round(y, 2) for y in ys)), lines, cat_axis, val_axis


def _legend(drawings, spans, keys, skip_spans, base=None):
    """Legenda: mali znak u boji serije (kvadrat ili kratka linija) sa tekstom desno.
    keys: boje serija (S._rgb_key). Vraća {boja: (tekst, span)}, stavke za okvir."""
    legend, items = {}, []
    for d in drawings:
        color = d.get("fill") if d.get("fill") is not None else d.get("color")
        if color is None:
            continue
        key = S._rgb_key(color)
        if key not in keys or key in legend:
            continue
        r = d["rect"]
        if max(r.width, r.height) > 40 or (base is not None and abs(r.y1 - base) <= 0.6 and r.height > 2):
            continue
        for s in spans:
            sb = s["bbox"]
            if id(s) in skip_spans:
                continue
            if 0 <= sb[0] - r.x1 <= 14 and sb[1] - 2 <= (r.y0 + r.y1) / 2 <= sb[3] + 2:
                legend[key] = (s["text"].strip(), s)
                items.append((d, s, tuple(r)))
                break
    return legend, items


def _labels_below(spans, centers, step, base, skip):
    below = [s for s in spans if id(s) not in skip and base - 1 <= s["bbox"][1] <= base + 40
             and centers[0] - step / 2 <= (s["bbox"][0] + s["bbox"][2]) / 2 <= centers[-1] + step / 2]
    labels, used = [""] * len(centers), []
    if below:
        row_y = min(s["bbox"][1] for s in below)
        for s in [s for s in below if s["bbox"][1] - row_y < 2]:
            mid = (s["bbox"][0] + s["bbox"][2]) / 2
            i = min(range(len(centers)), key=lambda k: abs(centers[k] - mid))
            if abs(centers[i] - mid) < step / 2:
                labels[i] = (labels[i] + " " + s["text"].strip()).strip()
                used.append(s)
    return labels, used


def _box(parts, drawings):
    box = S._union_b(parts)
    return (box[0] - 6, box[1] - 6, box[2] + 6, box[3] + 6)


def _common(kind, plot, labels, series, fit, axis_vals, grid_ys, lines, cat_axis, val_axis,
            legend_items, used_d, used_s, tick_span, extra=None):
    grid_d = next((d for d in lines if d is not cat_axis and d is not val_axis
                   and d["rect"].width > 0.5 * (plot[2] - plot[0])), None)
    parts = [plot] + [s["bbox"] for s in used_s] + [d["rect"] for d in lines] + [r for _, _, r in legend_items]
    ch = dict(
        kind=kind, bbox=_box(parts, None), frame=None, categories=labels, point_fills=None, series=series,
        axis=dict(min=fit[2], max=fit[3], major=fit[4]) if fit else None,
        axis_fmt=S._number_format([s["text"] for _, _, s in axis_vals]),
        label_fmt=S._number_format([s["text"] for _, _, s in axis_vals]),
        gap=150, overlap=0, plot=plot, grid=grid_d if grid_ys else None, val_axis=val_axis, cat_axis=cat_axis,
        ticks=getattr(_grid, "ticks", False), data_labels=False, data_label_span=None,
        legend=S._legend_box(legend_items), legend_span=legend_items[0][1] if legend_items else None,
        title=None, tick_span=tick_span, value_span=axis_vals[0][2] if axis_vals else None,
        used_drawings=used_d | {id(d) for d in lines} | {id(d) for d, _, _ in legend_items},
        used_spans={id(s) for s in used_s} | {id(s) for _, _, s in axis_vals} | {id(s) for _, s, _ in legend_items},
        bars=[],
    )
    if extra:
        ch.update(extra)
    return ch


# ---------------------------------------------------------------------- naslagani stubovi

def _find_stacked(drawings, spans, page_rect):
    rects = _rects(drawings, page_rect)
    if len(rects) < 4:
        return [], []
    cols: dict[tuple, list] = {}
    for x in rects:
        key = (round(x["r"][0] * 2) / 2, round(x["r"][2] * 2) / 2)
        cols.setdefault(key, []).append(x)
    stacks = []
    for key, segs in cols.items():
        segs.sort(key=lambda x: -x["r"][3])               # odozdo naviše
        chain = [segs[0]]
        for s in segs[1:]:
            if abs(s["r"][3] - chain[-1]["r"][1]) <= 1.0 and s["color"] != chain[-1]["color"]:
                chain.append(s)
        if len(chain) >= 2:
            stacks.append(chain)
    if len(stacks) < 2:
        return [], []
    bases = Counter(round(c[0]["r"][3]) for c in stacks)
    base_y, n = bases.most_common(1)[0]
    stacks = [c for c in stacks if abs(c[0]["r"][3] - base_y) <= 1.0]
    if len(stacks) < 2:
        return [], ["naslagani: manje od dve kolone sa istom osnovom"]   # i18n: ne (dnevnik)
    widths = Counter(round(c[0]["r"][2] - c[0]["r"][0], 1) for c in stacks)
    bw = widths.most_common(1)[0][0]
    stacks = sorted([c for c in stacks if abs((c[0]["r"][2] - c[0]["r"][0]) - bw) <= 0.8], key=lambda c: c[0]["r"][0])
    order = []
    for c in stacks:
        for s in c:
            if s["color"] not in order:
                order.append(s["color"])
    for c in stacks:                                       # isti redosled serija u svakoj koloni
        seq = [s["color"] for s in c]
        if [o for o in order if o in seq] != seq:
            return [], ["naslagani: redosled serija nije isti"]   # i18n: ne (dnevnik)
    base = statistics.median(c[0]["r"][3] for c in stacks)
    centers = [(c[0]["r"][0] + c[0]["r"][2]) / 2 for c in stacks]
    steps = [b - a for a, b in zip(centers, centers[1:])]
    step = statistics.median(steps)
    if any(abs(s - step) > max(1.0, 0.03 * step) for s in steps):
        return [], ["naslagani: razmak kolona nije stalan"]   # i18n: ne (dnevnik)
    top = min(s["r"][1] for c in stacks for s in c)
    x0, x1 = centers[0] - step / 2, centers[-1] + step / 2
    labels, label_spans = _labels_below(spans, centers, step, base, set())
    if any(not lb for lb in labels):
        return [], ["naslagani: nisu pronađeni natpisi kategorija"]   # i18n: ne (dnevnik)
    grid_ys, lines, cat_axis, val_axis = _grid(drawings, x0, x1, top, base)
    fit, axis_vals = _axis_fit(spans, x0, top, base, grid_ys + [round(base, 2)], {id(s) for s in label_spans})
    if not fit:
        return [], ["naslagani: nema brojeva na osi vrednosti"]   # i18n: ne (dnevnik)
    slope = -fit[1]
    values = {o: [0.0] * len(stacks) for o in order}
    for ci, c in enumerate(stacks):
        for s in c:
            values[s["color"]][ci] = _snap((s["r"][3] - s["r"][1]) * slope,
                                           max([S._decimals(x["text"]) for _, _, x in axis_vals] or [0]), fit)
    legend, legend_items = _legend(drawings, spans, set(order), {id(s) for s in label_spans}, base)
    if legend and set(legend) != set(order):
        legend, legend_items = {}, []
    fills = {s["color"]: s["fill"] for c in stacks for s in c}
    series = [dict(name=legend[o][0] if legend else None, fill=fills[o], values=values[o]) for o in order]
    plot = (x0, min([y for y, _, _ in axis_vals] + [top]), x1, max(y for y, _, _ in axis_vals))
    used_d = {id(s["d"]) for c in stacks for s in c}
    ch = _common("stacked", plot, labels, series, fit, axis_vals, grid_ys, lines, cat_axis, val_axis,
                 legend_items, used_d, label_spans, label_spans[0] if label_spans else None,
                 extra=dict(gap=int(round(S._pin(0, (step - bw) / bw * 100, 500))), overlap=100))
    return [ch], []


# ---------------------------------------------------------------------- linijski

def _polyline(d):
    """Tačke izlomljene linije (samo „l“ segmenti, rastuće x), ili None."""
    if d.get("type") not in ("s", "fs") or d.get("color") is None or d.get("fill") is not None:
        return None
    subs = S.segments(d["items"])
    if len(subs) != 1 or any(s[0] != "l" for s in subs[0]):
        return None
    pts = [tuple(subs[0][0][1])] + [tuple(s[2]) for s in subs[0]]
    if len(pts) < 3:
        return None
    if any(b[0] - a[0] <= 0.5 for a, b in zip(pts, pts[1:])):
        return None
    return pts


def _find_lines(drawings, spans, page_rect):
    polys = [(d, p) for d in drawings for p in [_polyline(d)] if p]
    if not polys:
        return [], []
    # serije sa istim x položajima temena (kategorije)
    groups: dict[tuple, list] = {}
    for d, p in polys:
        key = tuple(round(x) for x, _ in p)
        groups.setdefault(key, []).append((d, p))
    charts, reasons = [], []
    for key, members in groups.items():
        xs = [x for x, _ in members[0][1]]
        steps = [b - a for a, b in zip(xs, xs[1:])]
        step = statistics.median(steps)
        if any(abs(s - step) > max(1.0, 0.03 * step) for s in steps):
            reasons.append("linijski: razmak tačaka nije stalan")   # i18n: ne (dnevnik)
            continue
        top = min(y for _, p in members for _, y in p)
        bottom = max(y for _, p in members for _, y in p)
        x0, x1 = xs[0] - step / 2, xs[-1] + step / 2
        # osnova: osa kategorija (vodoravna linija ispod svih tačaka)
        base = None
        for d in drawings:
            r = d["rect"]
            if d.get("type") == "s" and r.height <= 2 and r.y0 >= bottom - 0.5 and r.x0 <= xs[0] and r.x1 >= xs[-1]:
                if base is None or r.y0 < base:
                    base = r.y0
        if base is None:
            reasons.append("linijski: nema ose kategorija")   # i18n: ne (dnevnik)
            continue
        labels, label_spans = _labels_below(spans, xs, step, base, set())
        if any(not lb for lb in labels):
            reasons.append("linijski: nisu pronađeni natpisi kategorija")   # i18n: ne (dnevnik)
            continue
        grid_ys, lines, cat_axis, val_axis = _grid(drawings, min(x0, xs[0] - step), max(x1, xs[-1] + step), top, base)
        plot_x0 = min([xs[0] - step / 2] + [ln["rect"].x0 for ln in lines])
        fit, axis_vals = _axis_fit(spans, plot_x0, top, base, grid_ys + [round(base, 2)], {id(s) for s in label_spans})
        if not fit:
            reasons.append("linijski: nema brojeva na osi vrednosti")   # i18n: ne (dnevnik)
            continue
        icpt, slope = fit[0], fit[1]
        colors = [S._rgb_key(d["color"]) for d, _ in members]
        if len(set(colors)) != len(colors):
            reasons.append("linijski: dve serije iste boje")   # i18n: ne (dnevnik)
            continue
        # oznake tačaka (mali popunjeni oblici na temenima, iste boje)
        used_d = {id(d) for d, _ in members}
        markers = {}
        for d in drawings:
            if d.get("fill") is None or id(d) in used_d:
                continue
            r = d["rect"]
            if max(r.width, r.height) > 16:
                continue
            cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
            for (ld, p), col in zip(members, colors):
                if any(abs(cx - x) < 1.5 and abs(cy - y) < 1.5 for x, y in p):
                    markers.setdefault(col, []).append(d)
                    used_d.add(id(d))
                    break
        legend, legend_items = _legend([d for d in drawings if id(d) not in used_d], spans, set(colors),
                                       {id(s) for s in label_spans})
        if legend and set(legend) != set(colors):
            legend, legend_items = {}, []
        for ld, _, lr in list(legend_items):              # oznaka tačke na liniji u legendi
            for d in drawings:
                r = d["rect"]
                if (d.get("fill") is not None and id(d) not in used_d and max(r.width, r.height) <= 16
                        and lr[0] - 1 <= (r.x0 + r.x1) / 2 <= lr[2] + 1 and abs((r.y0 + r.y1) / 2 - (lr[1] + lr[3]) / 2) < 3):
                    used_d.add(id(d))
                    legend_items.append((d, legend_items[0][1], tuple(r)))
        decimals = max([S._decimals(s["text"]) for _, _, s in axis_vals] or [0])
        series = []
        for (d, p), col in zip(members, colors):
            mk = markers.get(col, [])
            series.append(dict(name=legend[col][0] if legend else None, fill=d["color"], line=d["color"],
                               width=d.get("width") or 1.0, values=[_snap(icpt + slope * y, decimals, fit) for _, y in p],
                               marker=len(mk) >= len(p) - 1,
                               marker_size=(statistics.median(max(m["rect"].width, m["rect"].height) for m in mk)
                                            if mk else 0),
                               marker_shape=_marker_shape(mk[0]) if mk else None))
        plot = (x0, min([y for y, _, _ in axis_vals] + [top]), x1, max(y for y, _, _ in axis_vals))
        ch = _common("line", plot, labels, series, fit, axis_vals, grid_ys, lines, cat_axis, val_axis,
                     legend_items, used_d, label_spans, label_spans[0] if label_spans else None)
        charts.append(ch)
    return charts, reasons


def _snap(v, decimals, fit):
    """Očitana vrednost: na preciznost ose kad je razlika manja od 0,3 % opsega."""
    r = round(v, decimals)
    if abs(v - r) <= 0.003 * max(fit[3] - fit[2], 1e-9):
        return r
    return round(v, decimals + 2)


def _marker_shape(d):
    items = "".join(it[0] for it in d["items"])
    if items == "re":
        return "square"
    if "c" in items:
        return "circle"
    if items.count("l") == 4 or items.count("l") == 3 and d.get("closePath"):
        return "diamond" if items.count("l") >= 4 else "triangle"
    return "circle"


# ---------------------------------------------------------------------- pita

def _flatten(items, steps=12):
    pts = []
    for it in items:
        if it[0] == "l":
            pts += [tuple(it[1]), tuple(it[2])]
        elif it[0] == "c":
            p0, p1, p2, p3 = (tuple(q) for q in it[1:5])
            for k in range(steps + 1):
                t = k / steps
                mt = 1 - t
                pts.append((mt ** 3 * p0[0] + 3 * mt * mt * t * p1[0] + 3 * mt * t * t * p2[0] + t ** 3 * p3[0],
                            mt ** 3 * p0[1] + 3 * mt * mt * t * p1[1] + 3 * mt * t * t * p2[1] + t ** 3 * p3[1]))
        elif it[0] == "re":
            r = it[1]
            pts += [(r.x0, r.y0), (r.x1, r.y0), (r.x1, r.y1), (r.x0, r.y1)]
    return pts


def _area(pts):
    return abs(sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(pts, pts[1:] + pts[:1]))) / 2


def _pie_label_pos(labels_in, cx, cy, r):
    """Položaj natpisa na piti prema prosečnoj udaljenosti od centra."""
    if not labels_in:
        return "center"
    ds = []
    for _, s in labels_in.values():
        b = s["bbox"]
        ds.append(math.hypot((b[0] + b[2]) / 2 - cx, (b[1] + b[3]) / 2 - cy) / r)
    m = statistics.median(ds)
    return "outside" if m > 1.0 else "inside_end" if m > 0.6 else "center"


def _find_pies(drawings, spans, page_rect):
    wedges = [d for d in drawings if d.get("fill") is not None and any(it[0] == "c" for it in d["items"])
              and sum(1 for it in d["items"] if it[0] == "l") <= 3]
    if not wedges:
        return [], []
    # isečci jedne pite: zajednički okvir je krug
    flat = [p for d in wedges for p in _flatten(d["items"])]       # rect iz PyMuPDF-a sadrži i kontrolne tačke
    box = (min(p[0] for p in flat), min(p[1] for p in flat), max(p[0] for p in flat), max(p[1] for p in flat))
    w, h = box[2] - box[0], box[3] - box[1]
    if len(wedges) == 1 or abs(w - h) > 0.04 * max(w, h):
        return [], ["pita: isečci ne čine krug"] if len(wedges) > 1 else []   # i18n: ne (dnevnik)
    cx, cy, r = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2, w / 2
    total = math.pi * r * r
    areas = [_area(_flatten(d["items"])) for d in wedges]
    if abs(sum(areas) - total) > 0.04 * total:
        return [], ["pita: zbir isečaka nije ceo krug"]   # i18n: ne (dnevnik)
    colors = [S._rgb_key(d["fill"]) for d in wedges]
    if len(set(colors)) != len(colors):
        return [], ["pita: dva isečka iste boje"]   # i18n: ne (dnevnik)

    def start_angle(d):
        """Ugao (od 12 h u smeru kazaljke) sredine isečka."""
        pts = _flatten(d["items"])
        far = [p for p in pts if math.hypot(p[0] - cx, p[1] - cy) > 0.6 * r]
        mx = sum(p[0] for p in far) / len(far)
        my = sum(p[1] for p in far) / len(far)
        return (math.degrees(math.atan2(mx - cx, -(my - cy))) + 360) % 360

    order = sorted(range(len(wedges)), key=lambda i: start_angle(wedges[i]))
    # prvi isečak u PowerPoint-u počinje na 12 h: isečak koji počinje tamo je prvi
    fractions = [areas[i] / sum(areas) for i in order]
    # natpisi podataka unutar isečaka
    labels_in, used_s = {}, set()
    for i in order:
        d = wedges[i]
        for s in spans:
            v = S.parse_number(s["text"].replace("%", ""))
            sb = s["bbox"]
            mx, my = (sb[0] + sb[2]) / 2, (sb[1] + sb[3]) / 2
            if v is None or id(s) in used_s:
                continue
            if d["rect"].contains(pymupdf.Point(mx, my)) and math.hypot(mx - cx, my - cy) < r:
                ang = (math.degrees(math.atan2(mx - cx, -(my - cy))) + 360) % 360
                if abs(((ang - start_angle(d)) + 180) % 360 - 180) < 360 * areas[i] / sum(areas) / 2 + 5:
                    labels_in[i] = (v, s)
                    used_s.add(id(s))
                    break
    has_labels = len(labels_in) == len(wedges)
    if has_labels:
        vals = [labels_in[i][0] for i in order]
        tot = sum(vals)
        if tot <= 0 or any(abs(v / tot - f) > 0.02 for v, f in zip(vals, fractions)):
            has_labels = False
    values = [labels_in[i][0] for i in order] if has_labels else [round(f * 100, 2) for f in fractions]
    legend, legend_items = _legend([d for d in drawings if d not in wedges], spans, set(colors), used_s)
    if legend and set(legend) != set(colors):
        legend, legend_items = {}, []
    cats = [legend[colors[i]][0] if legend else "" for i in order]
    plot = (cx - r, cy - r, cx + r, cy + r)
    parts = [plot] + [r_ for _, _, r_ in legend_items] + [s["bbox"] for _, s in labels_in.values()]
    ch = dict(
        kind="pie", bbox=_box(parts, None), frame=None, categories=cats, point_fills=[wedges[i]["fill"] for i in order],
        series=[dict(name=None, fill=wedges[order[0]]["fill"], values=values)],
        axis=None, axis_fmt="General",
        label_fmt=S._number_format([s["text"].replace("%", "") for _, s in labels_in.values()]) if has_labels else "0.0",
        gap=0, overlap=0, plot=plot, grid=None, val_axis=None, cat_axis=None, ticks=False,
        data_labels=has_labels, data_label_span=next(iter(labels_in.values()))[1] if has_labels else None,
        legend=S._legend_box(legend_items), legend_span=legend_items[0][1] if legend_items else None,
        title=None, tick_span=None, value_span=None,
        used_drawings={id(d) for d in wedges} | {id(d) for d, _, _ in legend_items},
        used_spans=used_s | {id(s) for _, s, _ in legend_items},
        bars=[], first_angle=0, label_pos=_pie_label_pos(labels_in, cx, cy, r),
        stroke=wedges[0].get("color"), stroke_width=wedges[0].get("width"),
    )
    return [ch], []
