"""Prepoznavanje PowerPoint elemenata u vektorima iz PDF-a (bez python-pptx).

  * preset oblici: geometrija, okvir za tekst i tačke spajanja po definicijama
    iz OOXML-a (proverene naspram PowerPoint-a), prepoznavanje putanje kao preseta
  * linije i strelice: srednja linija, debljina i vrhovi strelica (i kad je
    PowerPoint liniju sa strelicom izvezao kao popunjen obris)
  * stubičasti grafikoni: stubovi, ose, natpisi, legenda -> podaci
"""

from __future__ import annotations

import math
import re
import statistics
from collections import Counter

# ====================================================================== preseti
# Sve je u lokalnim koordinatama oblika (0..w, 0..h). Podešavanja su u jedinicama
# OOXML-a (100000 = 100 %).

_C18, _S18 = math.cos(math.radians(18)), math.sin(math.radians(18))
_C54, _S54 = math.cos(math.radians(54)), math.sin(math.radians(54))
_SQ = math.sqrt(0.5)
_FOUR = [(0.5, 0), (0, 0.5), (0.5, 1), (1, 0.5)]   # gore, levo, dole, desno


def _pin(lo, v, hi):
    return max(lo, min(v, hi))


def _four(w, h):
    return [(w * u, h * v) for u, v in _FOUR]


def _rect(w, h, a):
    return dict(pts=[(0, 0), (w, 0), (w, h), (0, h)], text=(0, 0, w, h), sites=_four(w, h))


def _round_rect(w, h, a):
    x1 = min(w, h) * _pin(0, a["adj"], 50000) / 1e5
    il = x1 * 29289 / 1e5
    return dict(radius=x1, text=(il, il, w - il, h - il), sites=_four(w, h))


def _ellipse(w, h, a):
    il, ir = w / 2 - w / 2 * _SQ, w / 2 + w / 2 * _SQ
    it, ib = h / 2 - h / 2 * _SQ, h / 2 + h / 2 * _SQ
    return dict(text=(il, it, ir, ib),
                sites=[(w / 2, 0), (il, it), (0, h / 2), (il, ib), (w / 2, h), (ir, ib), (w, h / 2), (ir, it)])


def _triangle(w, h, a):
    adj = _pin(0, a["adj"], 1e5)
    x1, x2 = w * adj / 2e5, w * adj / 1e5
    x3 = x1 + w / 2
    return dict(pts=[(0, h), (x2, 0), (w, h)], text=(x1, h / 2, x3, h),
                sites=[(x2, 0), (x1, h / 2), (0, h), (x2, h), (w, h), (x3, h / 2)])


def _rt_triangle(w, h, a):
    return dict(pts=[(0, 0), (w, h), (0, h)], text=(w / 12, 7 * h / 12, 7 * w / 12, 11 * h / 12),
                sites=[(0, 0), (0, h / 2), (0, h), (w / 2, h), (w, h), (w / 2, h / 2)])


def _diamond(w, h, a):
    return dict(pts=[(0, h / 2), (w / 2, 0), (w, h / 2), (w / 2, h)], text=(w / 4, h / 4, 3 * w / 4, 3 * h / 4),
                sites=_four(w, h))


def _parallelogram(w, h, a):
    ss = min(w, h)
    max_adj = 1e5 * w / ss
    adj = _pin(0, a["adj"], max_adj)
    x1, x2 = ss * adj / 2e5, ss * adj / 1e5
    q2 = (1 + 5 * adj / max_adj) / 12
    il, it = q2 * w, q2 * h
    y1 = _pin(0, h * (w / 2) / x2, h) if x2 else h
    return dict(pts=[(0, h), (x2, 0), (w, 0), (w - x2, h)], text=(il, it, w - il, h - it),
                sites=[(w / 2, h - y1), (w / 2 + x1, 0), (w - x1, h / 2), (w / 2 - x1, h), (w / 2, y1), (x1, h / 2)])


def _trapezoid(w, h, a):
    ss = min(w, h)
    max_adj = 5e4 * w / ss
    adj = _pin(0, a["adj"], max_adj)
    x1, x2 = ss * adj / 2e5, ss * adj / 1e5
    il, it = w * adj / max_adj / 3, h * adj / max_adj / 3
    return dict(pts=[(0, h), (x2, 0), (w - x2, 0), (w, h)], text=(il, it, w - il, h),
                sites=[(w / 2, 0), (x1, h / 2), (w / 2, h), (w - x1, h / 2)])


def _hexagon(w, h, a):
    ss = min(w, h)
    max_adj = 5e4 * w / ss
    adj = _pin(0, a["adj"], max_adj)
    shd2 = h / 2 * a["vf"] / 1e5
    x1 = ss * adj / 1e5
    x2 = w - x1
    dy1 = shd2 * math.sin(math.radians(60))
    y1, y2 = h / 2 - dy1, h / 2 + dy1
    q1 = -max_adj / 2
    q3, q4, q5 = (4, 3, q1) if adj + q1 > 0 else (2, 2, 0)
    q8 = q3 - (adj + q5) / q1 * q4 if q1 else q3
    il, it = w * q8 / 24, h * q8 / 24
    return dict(pts=[(0, h / 2), (x1, y1), (x2, y1), (w, h / 2), (x2, y2), (x1, y2)], text=(il, it, w - il, h - it),
                sites=[(w, h / 2), (x2, y2), (x1, y2), (0, h / 2), (x1, y1), (x2, y1)])


def _octagon(w, h, a):
    x1 = min(w, h) * _pin(0, a["adj"], 50000) / 1e5
    x2, y2 = w - x1, h - x1
    il = x1 / 2
    return dict(pts=[(0, x1), (x1, 0), (x2, 0), (w, x1), (w, y2), (x2, h), (x1, h), (0, y2)],
                text=(il, il, w - il, h - il),
                sites=[(w, x1), (w, y2), (x2, h), (x1, h), (0, y2), (0, x1), (x1, 0), (x2, 0)])


def _star_frame(w, h, a):
    swd2, shd2 = w / 2 * a["hf"] / 1e5, h / 2 * a["vf"] / 1e5
    svc = h / 2 * a["vf"] / 1e5
    dx1, dx2 = swd2 * _C18, swd2 * _C54
    dy1, dy2 = shd2 * _S18, -shd2 * _S54
    hc = w / 2
    return swd2, shd2, svc, (hc - dx1, hc - dx2, hc + dx2, hc + dx1), (svc - dy1, svc - dy2)


def _pentagon(w, h, a):
    _, _, _, (x1, x2, x3, x4), (y1, y2) = _star_frame(w, h, a)
    it = y1 * (x3 - w / 2) / (x4 - w / 2)
    return dict(pts=[(x1, y1), (w / 2, 0), (x4, y1), (x3, y2), (x2, y2)], text=(x2, it, x3, y2),
                sites=[(w / 2, 0), (x1, y1), (x2, y2), (w / 2, y2), (x3, y2), (x4, y1)])


def _star5(w, h, a):
    adj = _pin(0, a["adj"], 50000)
    swd2, shd2, svc, (x1, x2, x3, x4), (y1, y2) = _star_frame(w, h, a)
    hc = w / 2
    iwd2, ihd2 = swd2 * adj / 50000, shd2 * adj / 50000
    sdx1, sdx2 = iwd2 * _C18, iwd2 * _C54
    sdy1, sdy2 = ihd2 * _S54, -ihd2 * _S18
    sx1, sx2, sx3, sx4 = hc - sdx1, hc - sdx2, hc + sdx2, hc + sdx1
    sy1, sy2, sy3 = svc - sdy1, svc - sdy2, svc + ihd2
    return dict(pts=[(x1, y1), (sx2, sy1), (hc, 0), (sx3, sy1), (x4, y1), (sx4, sy2), (x3, y2), (hc, sy3),
                     (x2, y2), (sx1, sy2)],
                text=(sx1, sy1, sx4, sy3), sites=[(hc, 0), (x1, y1), (x2, y2), (x3, y2), (x4, y1)])


def _home_plate(w, h, a):
    ss = min(w, h)
    adj = _pin(0, a["adj"], 1e5 * w / ss)
    x1 = w - ss * adj / 1e5
    return dict(pts=[(0, 0), (x1, 0), (w, h / 2), (x1, h), (0, h)], text=(0, 0, (x1 + w) / 2, h),
                sites=[(x1 / 2, 0), (0, h / 2), (x1 / 2, h), (w, h / 2)])


def _chevron(w, h, a):
    ss = min(w, h)
    adj = _pin(0, a["adj"], 1e5 * w / ss)
    x1 = ss * adj / 1e5
    x2 = w - x1
    il, ir = (x1, x2) if x2 > x1 else (0, w)
    return dict(pts=[(0, 0), (x2, 0), (w, h / 2), (x2, h), (0, h), (x1, h / 2)], text=(il, 0, ir, h),
                sites=[(x2 / 2, 0), (x1, h / 2), (x2 / 2, h), (w, h / 2)])


def _arrow_frame(L, T, a):
    """Strelica nadesno dužine L i debljine T."""
    ss = min(L, T)
    a1 = _pin(0, a["adj1"], 1e5)
    a2 = _pin(0, a["adj2"], 1e5 * L / ss)
    dx1 = ss * a2 / 1e5
    x1 = L - dx1
    dy1 = T * a1 / 2e5
    y1, y2 = T / 2 - dy1, T / 2 + dy1
    x2 = x1 + (y1 * dx1 / (T / 2) if T else 0)
    return [(0, y1), (x1, y1), (x1, 0), (L, T / 2), (x1, T), (x1, y2), (0, y2)], (0, y1, x2, y2), x1


# Strelice u četiri smera: (lokalna tačka u okviru „nadesno“) -> (x, y) oblika
_ARROW_MAP = {
    "right": lambda u, v, w, h: (u, v),
    "left": lambda u, v, w, h: (w - u, v),
    "down": lambda u, v, w, h: (v, u),
    "up": lambda u, v, w, h: (v, h - u),
}


def _arrow(direction):
    def build(w, h, a):
        horizontal = direction in ("right", "left")
        L, T = (w, h) if horizontal else (h, w)
        pts, (tl, tt, tr, tb), x1 = _arrow_frame(L, T, a)
        m = lambda p: _ARROW_MAP[direction](p[0], p[1], w, h)
        c1, c2 = m((tl, tt)), m((tr, tb))
        text = (min(c1[0], c2[0]), min(c1[1], c2[1]), max(c1[0], c2[0]), max(c1[1], c2[1]))
        if horizontal:
            xs = x1 if direction == "right" else w - x1
            sites = [(xs, 0), (0, h / 2), (xs, h), (w, h / 2)]
        else:
            ys = x1 if direction == "down" else h - x1
            sites = [(w / 2, 0), (0, ys), (w / 2, h), (w, ys)]
        return dict(pts=[m(p) for p in pts], text=text, sites=sites)
    return build


def _plus(w, h, a):
    x1 = min(w, h) * _pin(0, a["adj"], 50000) / 1e5
    x2, y2 = w - x1, h - x1
    text = (0, x1, w, y2) if w > h else (x1, 0, x2, h)
    return dict(pts=[(0, x1), (x1, x1), (x1, 0), (x2, 0), (x2, x1), (w, x1), (w, y2), (x2, y2), (x2, h),
                     (x1, h), (x1, y2), (0, y2)],
                text=text, sites=_four(w, h))


# ime preseta -> (funkcija, podrazumevana podešavanja). Vrednosti koje se ne
# upisuju u avLst (hf, vf) PowerPoint ne menja pri promeni veličine.
PRESETS = {
    "rect": (_rect, {}),
    "roundRect": (_round_rect, {"adj": 16667}),
    "ellipse": (_ellipse, {}),
    "triangle": (_triangle, {"adj": 50000}),
    "rtTriangle": (_rt_triangle, {}),
    "diamond": (_diamond, {}),
    "parallelogram": (_parallelogram, {"adj": 25000}),
    "trapezoid": (_trapezoid, {"adj": 25000}),
    "hexagon": (_hexagon, {"adj": 25000, "vf": 115470}),
    "octagon": (_octagon, {"adj": 29289}),
    "pentagon": (_pentagon, {"hf": 105146, "vf": 110557}),
    "homePlate": (_home_plate, {"adj": 50000}),
    "chevron": (_chevron, {"adj": 50000}),
    "rightArrow": (_arrow("right"), {"adj1": 50000, "adj2": 50000}),
    "leftArrow": (_arrow("left"), {"adj1": 50000, "adj2": 50000}),
    "upArrow": (_arrow("up"), {"adj1": 50000, "adj2": 50000}),
    "downArrow": (_arrow("down"), {"adj1": 50000, "adj2": 50000}),
    "star5": (_star5, {"adj": 19098, "hf": 105146, "vf": 110557}),
    "plus": (_plus, {"adj": 25000}),
}
_FIXED = {"hf", "vf"}

_BY_VERTICES = {
    3: ("rtTriangle", "triangle"),
    4: ("rect", "diamond", "parallelogram", "trapezoid"),
    5: ("homePlate", "pentagon"),
    6: ("hexagon", "chevron"),
    7: ("rightArrow", "leftArrow", "upArrow", "downArrow"),
    8: ("octagon",),
    10: ("star5",),
    12: ("plus",),
}


def preset_geometry(name, w, h, adj=None):
    fn, defaults = PRESETS[name]
    a = dict(defaults)
    a.update(adj or {})
    return fn(w, h, a)


# ====================================================================== putanje

def segments(items):
    """PyMuPDF stavke -> podputanje; svaka je lista segmenata
    ("l", p0, p1) ili ("c", p0, c1, c2, p3) sa tačkama kao (x, y)."""
    subs, cur, last = [], None, None
    for it in items:
        kind = it[0]
        if kind in ("re", "qu"):
            if kind == "re":
                r = it[1]
                c = [(r.x0, r.y0), (r.x1, r.y0), (r.x1, r.y1), (r.x0, r.y1)]
            else:
                q = it[1]
                c = [tuple(q.ul), tuple(q.ur), tuple(q.lr), tuple(q.ll)]
            subs.append([("l", c[i], c[(i + 1) % 4]) for i in range(4)])
            cur, last = None, None
            continue
        pts = [(p.x, p.y) for p in it[1:]]
        if cur is None or last is None or _dist(last, pts[0]) > 0.01:
            cur = []
            subs.append(cur)
        cur.append((kind,) + tuple(pts))
        last = pts[-1]
    return [s for s in subs if s]


def _dist(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])


def _vertices(sub):
    """Temena zatvorene podputanje od pravih linija (bez duplikata i kolinearnih tačaka)."""
    pts = [s[1] for s in sub]
    if _dist(sub[-1][-1], sub[0][1]) > 0.01:
        pts.append(sub[-1][-1])
    out = []
    for p in pts:
        if not out or _dist(out[-1], p) > 0.05:
            out.append(p)
    if len(out) > 1 and _dist(out[0], out[-1]) <= 0.05:
        out.pop()
    changed = True
    while changed and len(out) > 3:
        changed = False
        for i in range(len(out)):
            a, b, c = out[i - 1], out[i], out[(i + 1) % len(out)]
            if _seg_dist(b, a, c) < 0.05:
                out.pop(i)
                changed = True
                break
    return out


def _seg_dist(p, a, b):
    dx, dy = b[0] - a[0], b[1] - a[1]
    L2 = dx * dx + dy * dy
    if L2 == 0:
        return _dist(p, a)
    t = _pin(0, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L2, 1)
    return _dist(p, (a[0] + t * dx, a[1] + t * dy))


def _bez(seg, t):
    p0, c1, c2, p3 = seg[1:]
    m = 1 - t
    return (m ** 3 * p0[0] + 3 * m * m * t * c1[0] + 3 * m * t * t * c2[0] + t ** 3 * p3[0],
            m ** 3 * p0[1] + 3 * m * m * t * c1[1] + 3 * m * t * t * c2[1] + t ** 3 * p3[1])


def _hausdorff(a, b):
    f = lambda A, B: max(min(_dist(p, q) for q in B) for p in A)
    return max(f(a, b), f(b, a))


# ====================================================================== oblici

def match_preset(d):
    """Putanja iz PDF-a -> preset oblik istog izgleda, ili None.

    Vraća dict: prst, adj (samo vrednosti različite od podrazumevanih), flipH,
    flipV, x0, y0, w, h, text (okvir za tekst u PDF koordinatama), sites."""
    subs = segments(d["items"])
    if len(subs) != 1:
        return None
    sub = subs[0]
    closed = _dist(sub[0][1], sub[-1][-1]) <= 0.05 or d.get("closePath") or d.get("fill") is not None
    if not closed:
        return None
    curves = [s for s in sub if s[0] == "c"]
    lines = [s for s in sub if s[0] == "l" and _dist(s[1], s[2]) > 0.05]
    pts = [p for s in sub for p in s[1:]]
    x0, y0 = min(p[0] for p in pts), min(p[1] for p in pts)
    x1, y1 = max(p[0] for p in pts), max(p[1] for p in pts)
    w, h = x1 - x0, y1 - y0
    if w < 1 or h < 1:
        return None
    tol = max(0.5, 0.012 * max(w, h))
    if curves:
        found = _match_curved(curves, lines, x0, y0, w, h, tol)
    else:
        verts = _vertices(sub)
        found = _match_polygon(verts, x0, y0, w, h, tol)
    if not found:
        return None
    name, adj, fh, fv = found
    return _placed(name, adj, fh, fv, x0, y0, w, h)


def _placed(name, adj, fh, fv, x0, y0, w, h):
    g = preset_geometry(name, w, h, adj)

    def tr(p):
        return (x0 + (w - p[0] if fh else p[0]), y0 + (h - p[1] if fv else p[1]))

    l, t, r, b = g["text"]
    (ax, ay), (bx, by) = tr((l, t)), tr((r, b))
    defaults = PRESETS[name][1]
    # sitne razlike od zaokruživanja u PDF-u ne menjaju izgled: ostaje podrazumevano
    adj = {k: int(round(v)) for k, v in adj.items() if k not in _FIXED and abs(v - defaults.get(k, -1e9)) > 150}
    if adj:
        # PowerPoint ne otvara fajl kad avLst navodi samo deo vrednosti (npr. star5 bez hf/vf)
        adj = {**{k: v for k, v in defaults.items() if k in _FIXED}, **adj}
    return dict(prst=name, adj=adj, flipH=fh, flipV=fv, x0=x0, y0=y0, w=w, h=h,
                text=(min(ax, bx), min(ay, by), max(ax, bx), max(ay, by)),
                sites=[tr(p) for p in g["sites"]])


def _match_curved(curves, lines, x0, y0, w, h, tol):
    cx, cy, rx, ry = x0 + w / 2, y0 + h / 2, w / 2, h / 2
    samples = [_bez(c, t) for c in curves for t in (0, 0.25, 0.5, 0.75)] + [p for s in lines for p in s[1:]]
    if len(curves) == 4 and not lines:
        err = max(abs(math.hypot((x - cx) / rx, (y - cy) / ry) - 1) * min(rx, ry) for x, y in samples)
        if err <= tol:
            return "ellipse", {}, False, False
    if len(curves) == 4 and len(lines) <= 4:
        radii = [v for c in curves for v in (abs(c[4][0] - c[1][0]), abs(c[4][1] - c[1][1]))]
        r = statistics.mean(radii)
        if max(abs(v - r) for v in radii) > tol or r > min(w, h) / 2 + tol:
            return None
        hw, hh = w / 2 - r, h / 2 - r
        for x, y in samples:
            qx, qy = abs(x - cx) - hw, abs(y - cy) - hh
            sdf = math.hypot(max(qx, 0), max(qy, 0)) + min(max(qx, qy), 0) - r
            if abs(sdf) > tol:
                return None
        return "roundRect", {"adj": min(50000, r / min(w, h) * 1e5)}, False, False
    return None


def _match_polygon(verts, x0, y0, w, h, tol):
    names = _BY_VERTICES.get(len(verts))
    if not names:
        return None
    local = [(x - x0, y - y0) for x, y in verts]
    best = None
    for name in names:
        for fh, fv in ((False, False), (True, False), (False, True), (True, True)):
            lv = [((w - x) if fh else x, (h - y) if fv else y) for x, y in local]
            adj = _estimate(name, lv, w, h)
            if adj is None:
                continue
            g = preset_geometry(name, w, h, adj)
            if len(g["pts"]) != len(lv):
                continue
            # isti izgled bez okretanja ima prednost (npr. leftArrow pre okrenute rightArrow)
            cost = _hausdorff(g["pts"], lv) + 0.02 * (fh + fv)
            if cost <= tol + 0.04 and (best is None or cost < best[0] - 1e-6):
                best = (cost, name, adj, fh, fv)
    return best[1:] if best else None


def _estimate(name, v, w, h):
    """Podešavanja preseta procenjena iz temena (lokalno, bez okretanja)."""
    ss = min(w, h)
    eps = max(0.3, 0.01 * max(w, h))
    top = [p for p in v if p[1] <= eps]
    if name in ("rect", "rtTriangle", "diamond", "pentagon"):
        return {}
    if name == "triangle":
        apex = min(v, key=lambda p: p[1])
        return {"adj": apex[0] / w * 1e5}
    if name in ("parallelogram", "trapezoid", "octagon", "plus"):
        return {"adj": min(p[0] for p in top) / ss * 1e5} if top else None
    if name == "hexagon":
        up = [p for p in v if p[1] < h / 2 - eps]
        return {"adj": min(p[0] for p in up) / ss * 1e5} if up else None
    if name in ("homePlate", "chevron"):
        return {"adj": (w - max(p[0] for p in top)) / ss * 1e5} if top else None
    if name.endswith("Arrow"):
        direction = name[:-5]
        L, T = (w, h) if direction in ("right", "left") else (h, w)
        inv = {"right": lambda x, y: (x, y), "left": lambda x, y: (w - x, y),
               "down": lambda x, y: (y, x), "up": lambda x, y: (h - y, x)}[direction]
        f = [inv(x, y) for x, y in v]
        base = [p for p in f if p[1] <= eps]
        tail = [p for p in f if p[0] <= eps]
        if not base or not tail:
            return None
        ssl = min(L, T)
        return {"adj1": (T - 2 * min(p[1] for p in tail)) / T * 1e5,
                "adj2": (L - max(p[0] for p in base)) / ssl * 1e5}
    if name == "star5":
        svc = h / 2 * 110557 / 1e5
        low = [p for p in v if abs(p[0] - w / 2) <= eps and p[1] > svc]
        return {"adj": (low[0][1] - svc) / svc * 50000} if low else None
    return None


# ====================================================================== linije

ARROW_SIZES = {2: "sm", 3: "med", 5: "lg"}


def parse_line(d):
    """Linija ili izlomljena linija (sa strelicama) -> dict ili None.

    dict: pts (srednja linija od početka do kraja), width, color, opacity,
    heads {"start"/"end": (tip, w, len)}, dashed."""
    fill, stroke = d.get("fill"), d.get("color")
    typ = d.get("type")
    subs = segments(d["items"])
    if not subs:
        return None
    if typ == "s" and stroke is not None:
        if len(subs) != 1 or any(s[0] != "l" for s in subs[0]):
            return None
        pts = [subs[0][0][1]] + [s[2] for s in subs[0]]
        if _dist(pts[0], pts[-1]) < 0.5 or len(pts) > 4 or d.get("closePath"):
            return None
        if len(pts) > 2 and not _orthogonal(pts):
            return None
        return dict(pts=pts, width=d.get("width") or 1, color=stroke, opacity=d.get("stroke_opacity"),
                    heads={}, dashed=_dashed(d))
    if typ != "f" or fill is None or len(subs) < 2:
        return None
    # PowerPoint liniju sa strelicom izvozi kao popunjen obris: telo + vrhovi
    bodies = []
    for i, s in enumerate(subs):
        if any(seg[0] == "c" for seg in s):
            continue
        body = _centerline(_vertices(s))
        if body:
            bodies.append((i, body))
    if not bodies:
        return None
    i_body, (pts, width) = max(bodies, key=lambda b: _length(b[1][0]))
    heads = {}
    for i, s in enumerate(subs):
        if i == i_body:
            continue
        head = _classify_head(s, pts, width)
        if not head or head[0] in heads:
            return None
        end, tip_point, info = head
        heads[end] = info
        if end == "start":
            pts = [tip_point] + pts[1:]
        else:
            pts = pts[:-1] + [tip_point]
    if not heads:
        return None
    return dict(pts=pts, width=width, color=fill, opacity=d.get("fill_opacity"), heads=heads, dashed=False)


def _dashed(d):
    dashes = (d.get("dashes") or "").strip()
    return bool(dashes) and not dashes.startswith("[]")


def _length(pts):
    return sum(_dist(a, b) for a, b in zip(pts, pts[1:]))


def _orthogonal(pts):
    return all(abs(a[0] - b[0]) < 0.3 or abs(a[1] - b[1]) < 0.3 for a, b in zip(pts, pts[1:]))


def _centerline(v):
    """Obris debele linije -> (srednja linija, debljina) ili None."""
    n = len(v)
    if n == 4:
        e = [_dist(v[i], v[(i + 1) % 4]) for i in range(4)]
        for k in (0, 1):
            short, long_ = (e[k], e[k + 2]), (e[k + 1], e[(k + 3) % 4])
            t = (short[0] + short[1]) / 2
            if abs(short[0] - short[1]) < 0.2 + 0.05 * t and min(long_) >= 3 * t and 0.1 <= t <= 20:
                a = ((v[k][0] + v[k + 1][0]) / 2, (v[k][1] + v[k + 1][1]) / 2)
                j = (k + 2) % 4
                b = ((v[j][0] + v[(j + 1) % 4][0]) / 2, (v[j][1] + v[(j + 1) % 4][1]) / 2)
                return [a, b], t
        return None
    if n < 6 or n > 16:
        return None
    # Izlomljena linija pod pravim uglom: obris ide „tamo i nazad“ oko srednje linije.
    edges = [(v[i], v[(i + 1) % n]) for i in range(n)]
    axis = [_dist(a, b) for a, b in edges if abs(a[0] - b[0]) < 0.02 or abs(a[1] - b[1]) < 0.02]
    axis = [x for x in axis if x > 0.05]
    if not axis:
        return None
    t = min(axis)
    if t > 20:
        return None
    for a, b in edges:
        if not (abs(a[0] - b[0]) < 0.02 or abs(a[1] - b[1]) < 0.02) and _dist(a, b) > 1.6 * t:
            return None
    snap_x, snap_y = _snap([p[0] for p in v], t), _snap([p[1] for p in v], t)
    seq = []
    for p in v:
        q = (snap_x[p[0]], snap_y[p[1]])
        if not seq or _dist(seq[-1], q) > 0.01:
            seq.append(q)
    while len(seq) > 1 and _dist(seq[0], seq[-1]) <= 0.01:
        seq.pop()
    m = len(seq)
    for start in range(m):
        cyc = seq[start:] + seq[:start]
        k = next((i for i in range(1, m) if all(_dist(cyc[i - j], cyc[(i + j) % m]) <= 0.01 for j in range(1, m // 2 + 1))), None)
        if k is not None and m % 2 == 0:
            path = cyc[:k + 1]
            if 3 <= len(path) <= 4 and _orthogonal(path):
                return path, t
    return None


def _snap(values, t):
    """Vrednosti bliže od debljine linije postaju sredina svoje grupe."""
    vs = sorted(set(values))
    groups, cur = [], [vs[0]]
    for x in vs[1:]:
        if x - cur[0] <= t * 1.05 + 0.02:
            cur.append(x)
        else:
            groups.append(cur)
            cur = [x]
    groups.append(cur)
    out = {}
    for g in groups:
        c = (min(g) + max(g)) / 2
        for x in g:
            out[x] = c
    return out


def _classify_head(sub, pts, width):
    """Vrh strelice -> (kraj, tačka kraja linije, (tip, w, len)) ili None."""
    allp = [p for s in sub for p in s[1:]]
    cx = sum(p[0] for p in allp) / len(allp)
    cy = sum(p[1] for p in allp) / len(allp)
    d_start, d_end = _dist((cx, cy), pts[0]), _dist((cx, cy), pts[-1])
    end = "start" if d_start < d_end else "end"
    tip0, prev = (pts[0], pts[1]) if end == "start" else (pts[-1], pts[-2])
    ux, uy = tip0[0] - prev[0], tip0[1] - prev[1]
    L = math.hypot(ux, uy)
    if L == 0:
        return None
    ux, uy = ux / L, uy / L
    along = [(p[0] - tip0[0]) * ux + (p[1] - tip0[1]) * uy for p in allp]
    across = [-(p[0] - tip0[0]) * uy + (p[1] - tip0[1]) * ux for p in allp]
    ext_along, ext_across = max(along) - min(along), max(across) - min(across)
    if ext_across < width or max(abs(a) for a in along) > 3 * max(ext_along, 1):
        return None
    curves = sum(1 for s in sub if s[0] == "c")
    lines = sum(1 for s in sub if s[0] == "l")
    base = max(width, 2.0)
    corr = 0.0
    if curves == 4 and lines == 0:
        kind, tip = "oval", (cx, cy)
    elif curves == 0 and lines in (3, 4):
        v = _vertices(sub)
        proj = sorted((p[0] - tip0[0]) * ux + (p[1] - tip0[1]) * uy for p in v)
        if len(v) == 3:
            kind = "triangle"
        elif len(v) == 4 and abs(proj[0] - proj[1]) < 0.1:
            kind = "stealth"
        elif len(v) == 4 and abs(proj[1] - proj[2]) < 0.1:
            kind = "diamond"
        else:
            return None
        if kind == "diamond":
            tip = (cx, cy)
        else:
            far = max(v, key=lambda p: (p[0] - tip0[0]) * ux + (p[1] - tip0[1]) * uy)
            tip = far
    elif curves == 4 and lines >= 4:
        kind = "arrow"
        far = max(allp, key=lambda p: (p[0] - tip0[0]) * ux + (p[1] - tip0[1]) * uy)
        tip = far
        corr = 1.5 * width
    else:
        return None
    if kind == "triangle":
        ext_along_n = ext_along
    else:
        ext_along_n = ext_along - corr
    w_cls = _size_class((ext_across - corr) / base)
    l_cls = _size_class(ext_along_n / base)
    return end, tip, (kind, w_cls, l_cls)


def _size_class(ratio):
    return ARROW_SIZES[min(ARROW_SIZES, key=lambda k: abs(k - ratio))]


def is_head_shape(d):
    """Mali popunjen trougao (zaseban crtež) koji može biti vrh strelice."""
    if d.get("type") != "f" or d.get("fill") is None:
        return False
    subs = segments(d["items"])
    if len(subs) != 1 or any(s[0] != "l" for s in subs[0]):
        return False
    v = _vertices(subs[0])
    r = d["rect"]
    return len(v) in (3, 4) and max(r.width, r.height) <= 30


def attach_head(line, d):
    """Zaseban trougao na kraju linije postaje njen vrh; True ako je uspelo."""
    sub = segments(d["items"])[0]
    head = _classify_head(sub, line["pts"], line["width"])
    if not head or head[0] in line["heads"]:
        return False
    end, tip, info = head
    near = line["pts"][0] if end == "start" else line["pts"][-1]
    if _dist(near, tip) > 3 * max(line["width"], 2) + max(d["rect"].width, d["rect"].height):
        return False
    line["heads"][end] = info
    if end == "start":
        line["pts"] = [tip] + line["pts"][1:]
    else:
        line["pts"] = line["pts"][:-1] + [tip]
    return True


def orient(line):
    """Jedini vrh strelice ide na kraj linije (tailEnd), kao kad se crta u PowerPoint-u."""
    if "start" in line["heads"] and "end" not in line["heads"]:
        line["pts"] = line["pts"][::-1]
        line["heads"] = {"end": line["heads"]["start"]}
    return line


def nearest_site(p, shapes, tol):
    """(ključ oblika, indeks tačke spajanja) najbliže tački p, ili None."""
    best = None
    for key, m in shapes.items():
        for idx, s in enumerate(m["sites"]):
            dd = _dist(p, s)
            if dd <= tol and (best is None or dd < best[0]):
                best = (dd, key, idx)
    return best[1:] if best else None


def connector_geometry(pts):
    """Srednja linija -> (prst, x, y, w, h, rot, flipH, flipV, adj) za p:cxnSp, ili None.

    Ravna linija je straightConnector1, izlomljena bentConnector2/3. Okvir je
    neokrenut okvir oblika; okretanje je oko njegovog središta (u stepenima)."""
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    X0, Y0, W, H = min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)
    if len(pts) == 2:
        (ax, ay), (bx, by) = pts
        return "straightConnector1", X0, Y0, W, H, 0, bx < ax, by < ay, {}
    prst = "bentConnector2" if len(pts) == 3 else "bentConnector3"
    cx, cy = X0 + W / 2, Y0 + H / 2
    for rot in (0, 90, 180, 270):
        w, h = (W, H) if rot in (0, 180) else (H, W)
        if w < 0.01 or h < 0.01:
            continue
        for fh, fv in ((False, False), (True, False), (False, True), (True, True)):
            loc = [_to_local(p, cx, cy, w, h, rot, fh, fv) for p in pts]
            if prst == "bentConnector2":
                want = [(0, 0), (w, 0), (w, h)]
                if all(_dist(a, b) <= 0.5 for a, b in zip(loc, want)):
                    return prst, cx - w / 2, cy - h / 2, w, h, rot, fh, fv, {}
            else:
                a = loc[1][0]
                want = [(0, 0), (a, 0), (a, h), (w, h)]
                if all(_dist(p, q) <= 0.5 for p, q in zip(loc, want)):
                    return prst, cx - w / 2, cy - h / 2, w, h, rot, fh, fv, {"adj1": int(round(a / w * 1e5))}
    return None


def _to_local(p, cx, cy, w, h, rot, fh, fv):
    th = -math.radians(rot)
    dx, dy = p[0] - cx, p[1] - cy
    x = dx * math.cos(th) - dy * math.sin(th)
    y = dx * math.sin(th) + dy * math.cos(th)
    u, v = x + w / 2, y + h / 2
    return (w - u if fh else u, h - v if fv else v)


# ====================================================================== grafikoni

def parse_number(text):
    """„1.234,5“, „1,234.5“, „12%“, „−3“ -> broj ili None."""
    s = text.strip().replace("−", "-").replace(" ", "").replace(" ", "").replace(" ", "")
    pct = s.endswith("%")
    s = s.rstrip("%")
    if not s or not re.fullmatch(r"[-+]?[\d.,]*\d", s):
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif s.count(",") > 1:
        s = s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    else:
        s = s.replace(",", ".")
    try:
        v = float(s)
    except ValueError:
        return None
    return v / 100 if pct else v


def _decimals(text):
    m = re.search(r"[.,](\d+)%?$", text.strip())
    return len(m.group(1)) if m else 0


def _number_format(texts):
    """Format brojeva u grafikonu prema natpisima iz PDF-a: isti broj decimala
    svuda -> „0.00“, različit -> „General“ (kao kad Excel sam bira)."""
    if not texts:
        return "General"
    decs = {_decimals(t) for t in texts}
    pct = all(t.strip().endswith("%") for t in texts)
    thousands = any(re.search(r"\d[.,  ]\d{3}(\D|$)", t) and parse_number(t) and abs(parse_number(t)) >= 1000
                    for t in texts)
    if len(decs) != 1:
        return "General"
    d = decs.pop()
    core = ("#,##0" if thousands else "0") + ("." + "0" * d if d else "")
    return core + "%" if pct else core


def _bar_rects(d):
    """Popunjeni pravougaonici (bez ivice) jednog crteža; None ako crtež nije takav."""
    if d.get("fill") is None or d.get("type") != "f":
        return None
    out = []
    for sub in segments(d["items"]):
        if any(s[0] != "l" for s in sub):
            return None
        v = _vertices(sub)
        if len(v) != 4:
            return None
        xs, ys = sorted({round(p[0], 2) for p in v}), sorted({round(p[1], 2) for p in v})
        if len(xs) != 2 or len(ys) != 2:
            return None
        out.append((xs[0], ys[0], xs[1], ys[1]))
    return out


def find_charts(drawings, spans, page_rect):
    """Stubičasti grafikoni na strani.

    drawings: crteži iz PyMuPDF-a; spans: [(span, ...)] tekst sa bbox/size/color/font.
    Vraća (grafikoni, razlozi zašto neki skup stubova nije pretvoren)."""
    charts, reasons = [], []
    page_area = page_rect.width * page_rect.height
    rects = []
    for d in drawings:
        rs = _bar_rects(d)
        if not rs:
            continue
        for r in rs:
            w, h = r[2] - r[0], r[3] - r[1]
            if w >= 1.5 and h >= 0.3 and w * h < 0.25 * page_area:
                rects.append(dict(r=r, color=_rgb_key(d["fill"]), fill=d["fill"], d=d))
    if len(rects) < 3:
        return charts, reasons
    used = set()
    bottoms = Counter(round(x["r"][3] * 2) / 2 for x in rects)
    for base, cnt in bottoms.most_common():
        if cnt < 3:
            break
        bars = [x for x in rects if abs(x["r"][3] - base) <= 0.6 and id(x) not in used]
        widths = Counter(round(x["r"][2] - x["r"][0], 1) for x in bars)
        if not widths:
            continue
        bw = widths.most_common(1)[0][0]
        bars = [x for x in bars if abs((x["r"][2] - x["r"][0]) - bw) <= 0.6]
        if len(bars) < 3:
            continue
        for x in bars:
            used.add(id(x))
        stacked = [x for x in bars if any(abs(o["r"][3] - x["r"][1]) <= 1.0 and abs(o["r"][0] - x["r"][0]) <= 0.6
                                          and abs(o["r"][2] - x["r"][2]) <= 0.6 and o["color"] != x["color"]
                                          for o in rects)]
        if len(stacked) >= 2:
            continue  # naslagani stubovi: pdf_charts._find_stacked
        if not _has_axis(bars, base, drawings, spans):
            continue  # niz jednakih pravougaonika bez ose nije grafikon (dugmad, kartice…)
        below = [x for x in rects if abs(x["r"][1] - base) <= 0.6 and abs((x["r"][2] - x["r"][0]) - bw) <= 0.6
                 and x["color"] in {b["color"] for b in bars}]
        if below:
            reasons.append("stubovi sa negativnim vrednostima nisu podržani")  # i18n: ne (dnevnik)
            used.update(id(x) for x in below)
            continue
        result = _chart_from_bars(bars, base, bw, drawings, spans)
        if isinstance(result, str):
            reasons.append(result)
        else:
            charts.append(result)
    return charts, reasons


def _has_axis(bars, base, drawings, spans):
    """Ima li ispod stubova linija (osa ili linija mreže) ili levo od njih brojevi."""
    x0 = min(b["r"][0] for b in bars)
    x1 = max(b["r"][2] for b in bars)
    for d in drawings:
        if d.get("color") is None and d.get("type") != "f":
            continue
        r = d["rect"]
        if abs(r.y1 - base) <= 1.0 and r.height <= 2 and r.x0 <= x0 + 1 and r.x1 >= x1 - 1:
            return True
    top = min(b["r"][1] for b in bars)
    nums = [s for s in spans if x0 - 80 <= s["bbox"][2] <= x0 + 1 and parse_number(s["text"]) is not None
            and top - 60 <= s["bbox"][1] and s["bbox"][3] <= base + 20]
    return len(nums) >= 2


def _rgb_key(c):
    return tuple(round(v, 3) for v in c)


def _chart_from_bars(bars, base, bw, drawings, spans):
    # Grupe stubova po kategorijama
    bars = sorted(bars, key=lambda b: b["r"][0])
    clusters = [[bars[0]]]
    for b in bars[1:]:
        if b["r"][0] - clusters[-1][-1]["r"][2] < 0.75 * bw:
            clusters[-1].append(b)
        else:
            clusters.append([b])
    if len(clusters) < 2:
        return "manje od dve kategorije"
    # Jedna serija sa drugom bojom za svaki stub („različite boje po tački“)
    point_fills = None
    if all(len(c) == 1 for c in clusters) and len({b["color"] for b in bars}) > 1:
        point_fills = [c[0]["fill"] for c in clusters]
        for b in bars:
            b["color"] = "*"
    colors = []
    for b in bars:
        if b["color"] not in colors:
            colors.append(b["color"])
    n_series = len(colors)
    full = [c for c in clusters if len(c) == n_series]
    if not full:
        return "nijedna kategorija nema stub za svaku seriju"
    if any(len({b["color"] for b in c}) != len(c) for c in clusters):
        return "stubovi iste boje se dodiruju (naslagani ili nepravilni stubovi nisu podržani)"  # i18n: ne (dnevnik)
    order = [b["color"] for b in full[0]]
    if any([b["color"] for b in c] != order for c in full):
        return "redosled serija nije isti u svim kategorijama"
    pitch = statistics.median(c[i + 1]["r"][0] - c[i]["r"][0] for c in full for i in range(len(c) - 1)) if n_series > 1 else bw
    centers = []
    for c in clusters:
        slot0 = order.index(c[0]["color"])
        first_x = c[0]["r"][0] - slot0 * pitch
        centers.append(first_x + ((n_series - 1) * pitch + bw) / 2)
    steps = [b - a for a, b in zip(centers, centers[1:])]
    step = statistics.median(steps)
    if any(abs(s - step) > max(1.0, 0.03 * step) for s in steps):
        return "razmak između kategorija nije stalan"  # i18n: ne (dnevnik)
    # Natpisi kategorija: prvi red teksta ispod osnove
    below = [s for s in spans if s["bbox"][1] >= base - 1 and s["bbox"][1] <= base + 40
             and centers[0] - step / 2 <= (s["bbox"][0] + s["bbox"][2]) / 2 <= centers[-1] + step / 2]
    labels = [""] * len(clusters)
    label_spans = []
    if below:
        row_y = min(s["bbox"][1] for s in below)
        row = [s for s in below if s["bbox"][1] - row_y < 2]
        for s in row:
            mid = (s["bbox"][0] + s["bbox"][2]) / 2
            i = min(range(len(centers)), key=lambda k: abs(centers[k] - mid))
            if abs(centers[i] - mid) < step / 2:
                labels[i] = (labels[i] + " " + s["text"].strip()).strip()
                label_spans.append(s)
    if sum(1 for x in labels if x) < len(labels):
        return "nisu pronađeni natpisi za sve kategorije"  # i18n: ne (dnevnik)
    plot_x0, plot_x1 = centers[0] - step / 2, centers[-1] + step / 2
    top = min(b["r"][1] for b in bars)

    # Linije mreže, ose i podeoci (prave linije unutar oblasti grafikona)
    grid_ys, axis_lines, line_drawings = [], [], []
    for d in drawings:
        if d.get("type") != "s" or d.get("color") is None:
            continue
        subs = segments(d["items"])
        if not subs or any(s[0] != "l" for sub in subs for s in sub):
            continue
        segs = [s for sub in subs for s in sub]
        r = d["rect"]
        if r.x0 < plot_x0 - 60 or r.x1 > plot_x1 + 60 or r.y1 > base + 12 or r.y0 < top - 200:
            continue
        horiz = all(abs(s[1][1] - s[2][1]) < 0.05 for s in segs)
        vert = all(abs(s[1][0] - s[2][0]) < 0.05 for s in segs)
        if not (horiz or vert):
            continue
        line_drawings.append(d)
        for s in segs:
            if horiz and abs(s[1][0] - s[2][0]) > 0.8 * (plot_x1 - plot_x0):
                if abs(s[1][1] - base) <= 0.6:
                    axis_lines.append(("cat", d))
                else:
                    grid_ys.append((s[1][1], d))
            elif vert and abs(s[1][1] - s[2][1]) > 20:
                axis_lines.append(("val", d))
    grid = [d for _, d in grid_ys]
    if grid:
        gx0 = min(s[1][0] for d in grid for sub in segments(d["items"]) for s in sub)
        gx1 = max(s[2][0] for d in grid for sub in segments(d["items"]) for s in sub)
        gx0, gx1 = min(gx0, gx1), max(gx0, gx1)
        if abs(gx0 - plot_x0) < step * 0.6 and abs(gx1 - plot_x1) < step * 0.6:
            plot_x0, plot_x1 = gx0, gx1
    tick_ys = sorted({round(y, 2) for y, _ in grid_ys} | {round(base, 2)})

    # Brojevi na osi vrednosti (levo od prve kategorije)
    nums = []
    for s in spans:
        v = parse_number(s["text"])
        if v is None or s in label_spans:
            continue
        b = s["bbox"]
        if (b[2] <= plot_x0 + 2 and b[2] >= plot_x0 - 80 and top - max(60, 0.5 * (base - top)) <= b[1]
                and b[3] <= base + 30):
            nums.append((s, v))
    axis_vals = []
    if len(nums) >= 2:
        right = Counter(round(s["bbox"][2]) for s, _ in nums).most_common(1)[0][0]
        nums = [(s, v) for s, v in nums if abs(s["bbox"][2] - right) <= 3]
        nums.sort(key=lambda sv: sv[0]["bbox"][1])
        if len(nums) >= 2:
            yc = [(s["bbox"][1] + s["bbox"][3]) / 2 for s, _ in nums]
            gaps = [b - a for a, b in zip(yc, yc[1:])]
            sp = statistics.median(gaps)
            ticks_for = []
            for y in yc:
                cand = min(tick_ys, key=lambda t: abs(t - y))
                ticks_for.append(cand if abs(cand - y) < sp / 3 else None)
            if all(t is not None for t in ticks_for) and len(set(ticks_for)) == len(ticks_for):
                ys = ticks_for
            else:
                off = min(yc, key=lambda y: abs(y - base))
                ys = [y - (off - base) for y in yc] if abs(off - base) < sp / 3 else yc
            axis_vals = [(y, v, s) for y, (s, v) in zip(ys, nums)]
    fit = None
    if len(axis_vals) >= 2:
        n = len(axis_vals)
        my = sum(y for y, _, _ in axis_vals) / n
        mv = sum(v for _, v, _ in axis_vals) / n
        sxx = sum((y - my) ** 2 for y, _, _ in axis_vals)
        if sxx > 0:
            slope = sum((y - my) * (v - mv) for y, v, _ in axis_vals) / sxx
            icpt = mv - slope * my
            res = max(abs(icpt + slope * y - v) for y, v, _ in axis_vals)
            vals = sorted(v for _, v, _ in axis_vals)
            major = statistics.median(b - a for a, b in zip(vals, vals[1:]))
            if slope < 0 and major > 0 and res <= 0.08 * major:
                fit = (icpt, slope, vals[0], vals[-1], major)
    # Brojevi iznad stubova (natpisi podataka)
    data_labels = {}
    for b in bars:
        x0, y0, x1, _ = b["r"]
        for s in spans:
            v = parse_number(s["text"])
            if v is None:
                continue
            sb = s["bbox"]
            mid = (sb[0] + sb[2]) / 2
            if x0 - 2 <= mid <= x1 + 2 and y0 - 3 * s["size"] <= sb[3] <= y0 + 2:
                data_labels[id(b)] = (v, s)
                break
    has_labels = len(data_labels) == len(bars)
    if not fit and not has_labels:
        return "nema brojeva na osi vrednosti ni iznad stubova, pa se vrednosti ne mogu pouzdano očitati"  # i18n: ne (dnevnik)

    def value_at(y):
        return fit[0] + fit[1] * y

    values = {o: [0.0] * len(clusters) for o in order}
    axis_fmt = _number_format([s["text"] for _, _, s in axis_vals])
    decimals = max([_decimals(s["text"]) for _, _, s in axis_vals] or [0])
    for ci, c in enumerate(clusters):
        for b in c:
            if has_labels:
                v = data_labels[id(b)][0]
                if fit and abs(value_at(b["r"][1]) - v) > 0.03 * (fit[3] - fit[2]) + 1e-9:
                    return "brojevi iznad stubova se ne slažu sa visinom stubova"  # i18n: ne (dnevnik)
            else:
                v = round(value_at(b["r"][1]), decimals + 2)
            values[b["color"]][ci] = v
    label_fmt = _number_format([s["text"] for _, s in data_labels.values()]) if has_labels else axis_fmt

    # Legenda: mali kvadrati u bojama serija sa tekstom desno od njih
    legend = {}
    legend_items = []
    for d in drawings:
        rs = _bar_rects(d)
        if not rs or len(rs) != 1:
            continue
        x0, y0, x1, y1 = rs[0]
        key = _rgb_key(d["fill"])
        if key not in order or max(x1 - x0, y1 - y0) > 16 or abs(y1 - base) <= 0.6:
            continue
        for s in spans:
            sb = s["bbox"]
            if 0 <= sb[0] - x1 <= 14 and sb[1] - 2 <= (y0 + y1) / 2 <= sb[3] + 2 and s not in label_spans:
                legend.setdefault(key, (s["text"].strip(), s))
                legend_items.append((d, s, (x0, y0, x1, y1)))
                break
    if legend and set(legend) != set(order):
        legend = {}
        legend_items = []

    plot_top = min([y for y, _, _ in axis_vals] + [top]) if fit else top - 4
    if fit:
        plot_bottom = max(y for y, _, _ in axis_vals)
    else:
        plot_bottom = base
    # Naslov: najveći tekst iznad oblasti crtanja, centriran iznad nje
    used_spans = set(id(s) for s in label_spans) | {id(s) for _, _, s in axis_vals}
    used_spans |= {id(s) for _, s in data_labels.values()} | {id(s) for _, s, _ in legend_items}
    title = None
    mid = (plot_x0 + plot_x1) / 2
    above = [s for s in spans if s["bbox"][3] <= plot_top - 2 and s["bbox"][1] >= plot_top - 120 and id(s) not in used_spans
             and abs((s["bbox"][0] + s["bbox"][2]) / 2 - mid) < 0.2 * (plot_x1 - plot_x0 + 120)]
    if above:
        big = max(s["size"] for s in above)
        row = sorted([s for s in above if s["size"] >= big - 0.1], key=lambda s: (s["bbox"][1], s["bbox"][0]))
        title = dict(text=" ".join(s["text"].strip() for s in row), span=row[0], bbox=_union_b([s["bbox"] for s in row]))
        used_spans |= {id(s) for s in row}

    parts = [(plot_x0 - 2, plot_top - 2, plot_x1 + 2, plot_bottom + 2)]
    parts += [s["bbox"] for s in spans if id(s) in used_spans]
    parts += [d["rect"] for d in line_drawings]
    parts += [r for _, _, r in legend_items]
    box = _union_b(parts)
    frame = None
    for d in drawings:
        r = d["rect"]
        if (len(d["items"]) == 1 and d["items"][0][0] == "re" and r.x0 <= box[0] + 0.5 and r.y0 <= box[1] + 0.5
                and r.x1 >= box[2] - 0.5 and r.y1 >= box[3] - 0.5
                and r.width * r.height < 2.2 * (box[2] - box[0]) * (box[3] - box[1])):
            if frame is None or r.width * r.height < frame["rect"].width * frame["rect"].height:
                frame = d
    if frame is not None:
        box = tuple(frame["rect"])
    else:
        box = (box[0] - 6, box[1] - 6, box[2] + 6, box[3] + 6)

    tick_span = label_spans[0] if label_spans else (axis_vals[0][2] if axis_vals else None)
    used_draw = {id(b["d"]) for b in bars} | {id(d) for d in line_drawings} | {id(d) for d, _, _ in legend_items}
    if frame is not None:
        used_draw.add(id(frame))
    gap = (step - ((n_series - 1) * pitch + bw)) / bw * 100
    overlap = (1 - pitch / bw) * 100 if n_series > 1 else 0
    grid_d = grid[0] if grid else None
    val_axis = next((d for k, d in axis_lines if k == "val"), None)
    cat_axis = next((d for k, d in axis_lines if k == "cat"), None)
    return dict(
        bbox=box, frame=frame, categories=labels, point_fills=point_fills,
        series=[dict(name=legend[o][0] if legend else None, fill=next(b["fill"] for b in bars if b["color"] == o),
                     values=values[o]) for o in order],
        axis=dict(min=fit[2], max=fit[3], major=fit[4]) if fit else None,
        axis_fmt=axis_fmt, label_fmt=label_fmt, gap=int(round(_pin(0, gap, 500))), overlap=int(round(_pin(-100, overlap, 100))),
        plot=(plot_x0, plot_top, plot_x1, plot_bottom), grid=grid_d, val_axis=val_axis, cat_axis=cat_axis,
        ticks=any(abs(d["rect"].width) < 12 and d["rect"].height > 20 or d["rect"].height < 12 and d["rect"].width < 12 * len(clusters) + 1
                  for d in line_drawings if d is not grid_d and d is not val_axis and d is not cat_axis),
        data_labels=has_labels, data_label_span=next(iter(data_labels.values()))[1] if has_labels else None,
        legend=_legend_box(legend_items), legend_span=legend_items[0][1] if legend_items else None,
        title=title, tick_span=tick_span, value_span=axis_vals[0][2] if axis_vals else None,
        used_drawings=used_draw, used_spans=used_spans,
        bars=[(b["r"], b["color"]) for b in bars],
    )


def _legend_box(items):
    if not items:
        return None
    rs = [r for _, _, r in items] + [s["bbox"] for _, s, _ in items]
    return _union_b(rs)


def _union_b(rects):
    rects = [tuple(r) for r in rects]
    return (min(r[0] for r in rects), min(r[1] for r in rects), max(r[2] for r in rects), max(r[3] for r in rects))
