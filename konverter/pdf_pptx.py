"""PDF -> PowerPoint u kome se sve može uređivati.

Svaka strana PDF-a postaje slajd, a na slajdu su pravi PowerPoint elementi:
  * tekst  -> text box-ovi (font, veličina, boja, podebljano/kurziv, poravnanje)
  * vektorski oblici, linije, strelice -> oblici (prave linije i Bezier krive)
  * tabele -> prave PowerPoint tabele (boje ćelija, ivice, spojene ćelije)
  * slike i prelivi boja -> slike na tačnom mestu (sa providnošću)

  * oblici koji odgovaraju PowerPoint presetima (pravougaonik, elipsa, strelica,
    zvezda…) postaju pravi preset oblici, a tekst centriran u njima ide u oblik
  * linije i strelice čiji krajevi dodiruju oblike postaju spojnice vezane za oblike
  * jednostavni stubičasti grafikoni postaju pravi grafikoni sa podacima

Elementi se dodaju istim redom kojim ih PDF crta, pa ostaje i ko je ispred koga.
"""

from __future__ import annotations

import io
import math
import re
import statistics
from collections import Counter

import pdf_pptx_shapes as shapes_mod
from i18n import t

EMU = 12700                 # EMU u jednom tipografskom poenu
MAX_PATHS = 2500            # preko ovoga je strana „mapa/grafika“: vektori idu kao jedna slika
MODE_EDITABLE = "editable"  # oblici, slike, tabele i tekst kao zasebni izmenjivi elementi
MODE_EXACT = "exact"        # „Verni izgled“: strana bez teksta kao slika, tekst izmenjiv iznad nje
CROP_DPI = 220
MAX_CROP_PIXELS = 12_000_000
BACKGROUND_PIXELS = 4_000_000
EXACT_PIXELS = 8_000_000        # „Verni izgled“: pozadina strane, oštra i na velikom ekranu
JPEG_QUALITY = 90
SUBSCRIPT_SCALE = 1.5           # PowerPoint indeks/eksponent crta na 2/3 zadate veličine   # pozadina preko cele strane: dovoljno za ekran, a brže i manje
NO_STYLE_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # „No Style, No Grid“
BASELINE = 0.765            # gde PowerPoint stavlja osnovnu liniju u redu sa tačnim proredom (izmereno)

# Veličina slajda: „auto“ = najčešća veličina strane, „first“ = prva strana,
# ostalo su stalne veličine u poenima (položeno; uspravno ako je većina strana uspravna).
SLIDE_SIZES = {"16:9": (960, 540), "4:3": (720, 540), "A4": (841.89, 595.28)}
SLIDE_SIZE_CHOICES = ("auto", "first") + tuple(SLIDE_SIZES)


def convert(src, dst, progress=None, slide_size="auto", embed_fonts=True, mode=None, export_pdf=None):
    """PDF -> .pptx. Vraća izveštaj: koliko je čega prepoznato i zašto neki
    grafikoni nisu pretvoreni (lista „notes“).

    embed_fonts: originalni fontovi iz PDF-a se ugrađuju u .pptx (pdf_fonts), pa tekst
    izgleda kao u originalu i na računaru bez tih fontova.
    mode: MODE_EDITABLE (oblici, slike, tabele i tekst kao zasebni elementi) ili
    MODE_EXACT (strana bez teksta kao tačna slika u pozadini, tekst izmenjiv iznad nje).
    export_pdf(pptx, pdf): izvoz kroz PowerPoint; kad je dat, položaj svakog reda teksta se
    proveri u PowerPoint-ovom rasporedu i okviri se pomere tačno na mesto iz PDF-a."""
    import pymupdf
    from pptx import Presentation
    from pptx.util import Emu

    doc = pymupdf.open(str(src))
    if doc.needs_pass:
        raise RuntimeError(t("PDF je zaštićen lozinkom."))
    if len(doc) == 0:
        raise RuntimeError(t("PDF nema nijednu stranu."))

    prs = Presentation()
    # PowerPoint ima jednu veličinu slajda; strane drugačije veličine se uklapaju i centriraju
    w0, h0 = slide_size_for(doc, slide_size)
    slide_w = max(914400, min(int(w0 * EMU), 51206400))   # PowerPoint: 1 do 56 inča
    slide_h = max(914400, min(int(h0 * EMU), 51206400))
    prs.slide_width, prs.slide_height = Emu(slide_w), Emu(slide_h)
    blank = prs.slide_layouts[6]
    fonts = _Fonts()
    if embed_fonts:
        try:
            fonts.load_embedded(doc)
        except Exception:
            pass                             # bez ugrađenih fontova ostaje zamena po širini
    try:
        fonts.calibrate(doc)
    except Exception:
        pass                                 # bez kalibracije ostaje zamena po vrsti fonta
    report = Counter()
    notes: list[str] = []
    expect: list[dict] = []

    for i, page in enumerate(doc):
        slide = prs.slides.add_slide(blank)
        scale = min(slide_w / (page.rect.width * EMU), slide_h / (page.rect.height * EMU))
        off_x = (slide_w - page.rect.width * EMU * scale) / 2
        off_y = (slide_h - page.rect.height * EMU * scale) / 2
        builder = _PageBuilder(doc, page, slide, scale, off_x, off_y, fonts, exact=(mode == MODE_EXACT))
        builder.build()
        for e in builder.expect:
            e["slide"] = i
        expect += builder.expect
        report.update(builder.stats)
        notes += [f"Strana {i + 1}: {n}" for n in builder.notes]  # i18n: ne (samo dnevnik)
        if progress:
            progress(i + 1, len(doc))
    prs.save(str(dst))
    used = [fonts.faces[k] for k in sorted(fonts.used_faces)]
    if used:
        try:
            import pdf_fonts

            pdf_fonts.embed_into_pptx(dst, used)
            report["embedded_fonts"] = len(used)
        except Exception:
            try:
                from applog import log
                log.exception("Ugrađivanje fontova u .pptx nije uspelo")
            except Exception:
                pass
    if export_pdf is not None and expect:
        try:
            report["refined"] = refine_positions(dst, expect, export_pdf, slide_w)
        except Exception:
            try:
                from applog import log
                log.exception("Provera položaja teksta kroz PowerPoint nije uspela")
            except Exception:
                pass
    if notes:
        try:
            from applog import log
            for n in notes:
                log.info("PDF -> PowerPoint, grafikon nije pretvoren: %s", n)
        except Exception:
            pass
    return {**report, "notes": notes}


def _t(text, **fmt):
    try:
        from i18n import t
    except ImportError:
        return text.format(**fmt) if fmt else text
    return t(text, **fmt)


def slide_size_for(doc, mode="auto") -> tuple[float, float]:
    """Veličina slajda u poenima za izabrani režim (vidi SLIDE_SIZES)."""
    if mode == "first":
        return doc[0].rect.width, doc[0].rect.height
    if mode in SLIDE_SIZES:
        w, h = SLIDE_SIZES[mode]
        portrait = sum(1 for p in doc if p.rect.height > p.rect.width)
        return (h, w) if portrait > len(doc) / 2 else (w, h)
    sizes = Counter((round(p.rect.width), round(p.rect.height)) for p in doc)
    return sizes.most_common(1)[0][0]


# ====================================================================== strana

class _PageBuilder:
    def __init__(self, doc, page, slide, scale, off_x, off_y, fonts, exact=False):
        self.doc, self.page, self.slide = doc, page, slide
        self.exact = exact
        self.k = scale * EMU
        self.ox, self.oy = off_x, off_y
        self.fonts = fonts
        self._clean = None
        self.presets = {}       # id(crtež) -> prepoznat preset oblik
        self.lines = {}         # id(crtež) -> linija koja postaje spojnica
        self.shape_text = {}    # id(crtež) -> grupa teksta koja ide u oblik
        self.shape_ids = {}     # id(crtež) -> id oblika na slajdu (za spojnice)
        self.pending = []       # (cxnSp element, kraj, id(crtež), indeks tačke)
        self.stats = Counter()
        self.notes: list[str] = []
        self.expect: list[dict] = []   # gde prvi red svakog text box-a mora da završi (za proveru)
        self._gaps: list = []          # razmaci posle strelica u text box-u koji se upravo pravi
        self._para = 0                 # redni broj pasusa u tom text box-u

    # --- koordinate (PDF poeni -> EMU na slajdu)
    def X(self, v): return int(round(self.ox + v * self.k))
    def Y(self, v): return int(round(self.oy + v * self.k))
    def L(self, v): return max(1, int(round(v * self.k)))

    def build(self):
        import pymupdf

        page = self.page
        prect = page.rect
        log = page.get_bboxlog()
        drawings = self._clipped(page.get_drawings())
        trace = page.get_texttrace()
        blocks = text_blocks(page)
        spans = [(s, l) for b in blocks if b["type"] == 0 for l in b["lines"] for s in l["spans"] if s["text"].strip()]

        # Fontovi bez Unicode mape daju besmislen tekst: takvu stranu ostavi kao sliku.
        if spans and sum(_garbled(s["text"]) for s, _ in spans) / len(spans) > 0.2:
            self._picture(prect, page, 0, alpha=False, dpi=150)
            return

        hidden = [pymupdf.Rect(t["bbox"]) for t in trace if t["type"] == 3 or t.get("opacity", 1) == 0]
        text_seq = [(pymupdf.Rect(t["bbox"]), t["seqno"]) for t in trace]

        elements: list[tuple[int, int, object]] = []    # (seqno, redosled, funkcija)

        def add(seq, fn):
            elements.append((seq, len(elements), fn))

        dense = self.exact or len(drawings) > MAX_PATHS
        tables = [] if dense else self._find_tables()
        used_drawings: set[int] = set()
        used_spans: set[int] = set()

        if dense:
            # Mapa, tehnički crtež ili grafikon sa hiljadama linija (ili režim „Verni
            # izgled“): vektori i slike kao jedna slika u pozadini, tekst iznad ostaje izmenjiv.
            if self.exact:
                add(-1, lambda: self._picture(prect, self._text_free(), -1, alpha=False,
                                              max_pixels=EXACT_PIXELS, fmt="jpeg"))
            else:
                add(-1, lambda: self._picture(prect, self._text_free(), -1, alpha=False))
        else:
            for tab in tables:
                box = tab["bbox"]
                inside = [d for d in drawings if _inside(d["rect"], box, 1.5) and _is_boxy(d)]
                used_drawings.update(id(d) for d in inside)
                for s, _ in spans:
                    if _inside(s["bbox"], box, 1.0):
                        used_spans.add(id(s))
                seq = min([d["seqno"] for d in inside] + [_seq_of(tab["bbox"], text_seq)])
                add(seq, lambda tab=tab, inside=inside: self._table(tab, inside, spans))

            if drawings and id(drawings[0]) not in used_drawings and self._is_background(drawings[0]):
                used_drawings.add(id(drawings[0]))
            free = [s for s, _ in spans if id(s) not in used_spans and not _hidden(s["bbox"], hidden)]
            for ch in self._find_charts([d for d in drawings if id(d) not in used_drawings], free):
                used_drawings |= ch["used_drawings"]
                used_spans |= ch["used_spans"]
                seq = min([d["seqno"] for d in drawings if id(d) in ch["used_drawings"]] or [0])
                add(seq, lambda ch=ch: self._chart(ch))

            drawings = _merge_fill_stroke([d for d in drawings if id(d) not in used_drawings])
            self._classify(drawings)
            for d in drawings:
                if id(d) in self.lines:
                    add(d["seqno"], lambda d=d: self._connector(d, self.lines[id(d)]))
                elif not d.get("_head"):
                    add(d["seqno"], lambda d=d: self._path(d))

            for seq, (kind, r) in enumerate(log):
                if kind == "fill-image":
                    r = pymupdf.Rect(r)
                    if (r & prect).is_empty:
                        # Slika iz uzorka (pattern): MuPDF javlja okvir u prostoru uzorka,
                        # van strane; vidljiva je tamo gde je popunjena putanja (isečak)
                        add(seq, lambda seq=seq: self._pattern_picture(seq, log))
                        continue
                    r = self._image_clip(seq, log, r) & prect
                    if r.width > 0.5 and r.height > 0.5:
                        # Potpuno providan isečak: slika je deo uzorka koji je obrisan sa
                        # vektorima, pa se uzima sa sloja pozadine
                        add(seq, lambda r=r, seq=seq: self._picture(r, self._image_layer(), seq)
                            or self._pattern_picture(seq, log))
                elif kind == "fill-shade":
                    # Preliv boja: često je „beskonačan“ i ograničen tek okvirom za isecanje.
                    # Briše se zajedno sa vektorima, pa se seče sa kopije koja čuva vektore.
                    r = pymupdf.Rect(r)
                    if not _finite(r):
                        r = self._shade_clip(seq, log)
                    r &= prect
                    if r.width > 0.5 and r.height > 0.5:
                        add(seq, lambda r=r, seq=seq: self._picture(r, self._text_free(), seq))

        groups = self._text_groups(blocks, used_spans, hidden)
        for group in groups:
            group["seq"] = min(_seq_of(pymupdf.Rect(s["bbox"]), text_seq, exact=True)
                               for ln in group["lines"] for s in ln["spans"])
        if not dense:
            self._text_into_shapes(groups, drawings)
        for group in groups:
            if not group.get("in_shape"):
                add(group["seq"], lambda g=group: self._text(g))

        for seq, vis in getattr(self, "clip_pictures", []):
            if vis.width > 0.5 and vis.height > 0.5:
                add(seq, lambda vis=vis, seq=seq: self._picture(vis & prect, self._text_free(), seq))
        for _, _, fn in sorted(elements, key=lambda e: (e[0], e[1])):
            try:
                fn()
            except Exception:
                pass  # jedan neobičan element ne sme da obori ceo slajd
        self._bind_connectors()

    # ------------------------------------------------------------------ prepoznavanje

    def _classify(self, drawings):
        """Linije sa strelicama i linije između oblika -> spojnice; putanje istog
        izgleda kao preset -> preset oblici."""
        S = shapes_mod
        for d in drawings:
            try:
                line = S.parse_line(d)
                if line:
                    self.lines[id(d)] = line
                    continue
                m = S.match_preset(d)
                if m:
                    self.presets[id(d)] = m
            except Exception:
                pass
        # Trougao nacrtan posebno, odmah uz liniju iste boje, je njen vrh strelice
        for i, d in enumerate(drawings):
            line = self.lines.get(id(d))
            if not line or len(line["heads"]) == 2:
                continue
            for e in drawings[i + 1:i + 3] + drawings[max(0, i - 2):i]:
                if id(e) in self.lines or e.get("_head") or not S.is_head_shape(e):
                    continue
                if _rgb(e["fill"]) == _rgb(line["color"]) and S.attach_head(line, e):
                    e["_head"] = True
                    line.setdefault("head_drawings", []).append(e)
                    self.presets.pop(id(e), None)
        for key, line in list(self.lines.items()):
            line["pts"] = _drop_collinear(line["pts"])   # 1018→1096,6→1098,6 je jedna duž
            S.orient(line)
            tol = max(2.0, 1.5 * line["width"])
            line["cxn"] = (S.nearest_site(line["pts"][0], self.presets, tol),
                           S.nearest_site(line["pts"][-1], self.presets, tol))
            geo = S.connector_geometry(line["pts"])
            if geo is None or not (line["heads"] or any(line["cxn"])):
                del self.lines[key]
                for e in line.get("head_drawings", []):   # linija ostaje oblik: vrh se crta sam
                    e.pop("_head", None)
                continue
            line["geo"] = geo

    def _find_charts(self, drawings, spans):
        try:
            charts, reasons = shapes_mod.find_charts(drawings, spans, self.page.rect)
        except Exception as e:
            self.notes.append(f"greška pri prepoznavanju grafikona ({e})")  # i18n: ne (samo dnevnik)
            charts, reasons = [], []
        self.notes += reasons
        # vodoravni i naslagani stubovi, linijski i pita grafikoni (pdf_charts)
        try:
            import pdf_charts

            used = set().union(*[c["used_drawings"] for c in charts]) if charts else set()
            more, why = pdf_charts.find([d for d in drawings if id(d) not in used], spans, self.page.rect)
            charts += more
            self.notes += why
        except Exception as e:
            self.notes.append(f"greška pri prepoznavanju grafikona ({e})")  # i18n: ne (samo dnevnik)
        page = self.page.rect
        kept = []
        for ch in charts:
            rects = [d["rect"] for d in drawings if id(d) in ch["used_drawings"]]
            if any(r.x0 < page.x0 - 1 or r.y0 < page.y0 - 1 or r.x1 > page.x1 + 1 or r.y1 > page.y1 + 1
                   for r in rects):
                self.notes.append("grafikon je isečen ivicom strane")  # i18n: ne (samo dnevnik)
                continue
            kept.append(ch)
        return kept

    def _text_into_shapes(self, groups, drawings):
        """Tekst centriran u zatvorenom obliku postaje tekst tog oblika."""
        cands = []
        for d in drawings:
            if d.get("_head") or id(d) in self.lines:
                continue
            m = self.presets.get(id(d))
            if m:
                if m["flipH"] or m["flipV"]:
                    continue  # PowerPoint bi okrenuo i tekst
                box = (m["x0"], m["y0"], m["x0"] + m["w"], m["y0"] + m["h"])
                tr = m["text"]
            elif d.get("fill") is not None and d.get("type") in ("f", "fs") and len(shapes_mod.segments(d["items"])) == 1:
                box = tuple(d["rect"])
                tr = box
            else:
                continue
            cands.append((d, box, tr))
        # Okvir teksta bez praznog prostora za akcente i descendere (bbox reda je viši od slova)
        boxes = [(g, _union([(ln["bbox"].x0, ln["base"] - 0.7 * ln["size"], ln["bbox"].x1, ln["base"] + 0.1 * ln["size"])
                             for ln in g["lines"]])) for g in groups]
        for g, gb in boxes:
            if g["rotated"]:
                continue
            inside = [(d, box, tr) for d, box, tr in cands if d["seqno"] < g["seq"] and _inside(gb, box, 1.0)]
            if not inside:
                continue
            d, box, tr = min(inside, key=lambda c: (c[1][2] - c[1][0]) * (c[1][3] - c[1][1]))
            if id(d) in self.shape_text or g.get("in_shape"):
                continue
            # Tekst prelomljen u obliku PDF često deli u više blokova: spoji ih u jedan pasus
            members = sorted([(h, hb) for h, hb in boxes if _inside(hb, box, 1.0)],
                             key=lambda x: x[0]["lines"][0]["base"])
            if any(h["rotated"] or h.get("in_shape") or h["seq"] < d["seqno"] for h, _ in members):
                continue
            merged = {"lines": list(members[0][0]["lines"]), "rotated": False}
            if not all(self._fits(merged, ln) and not merged["lines"].append(ln)
                       for h, _ in members[1:] for ln in h["lines"]):
                continue
            mb = _union([hb for _, hb in members])
            seq = min(h["seq"] for h, _ in members)
            if any(d["seqno"] < e["seqno"] < seq and e["rect"].intersects(mb) for e in drawings):
                continue
            al = self._alignments(merged["lines"]) if len(merged["lines"]) > 1 else ["left", "center", "right"]
            cx = (mb.x0 + mb.x1) / 2
            centered = tr[0] < cx < tr[2] and abs(cx - (tr[0] + tr[2]) / 2) <= max(2.0, 0.08 * (box[2] - box[0]))
            if "center" in al and centered:
                align = "center"
            elif (box[2] - box[0]) * (box[3] - box[1]) > 0.33 * self.page.rect.width * self.page.rect.height:
                continue                  # pozadina preko trećine strane nije „kartica“ za ovaj tekst
            elif "left" in al and mb.x0 >= tr[0] - 1 and mb.x1 <= tr[2] + 1:
                align = "left"            # levo poravnat tekst u obliku (npr. nabrajanje u kartici)
            elif "right" in al and mb.x0 >= tr[0] - 1 and mb.x1 <= tr[2] + 1:
                align = "right"
            else:
                continue
            self.shape_text[id(d)] = (merged, tr, align)
            for h, _ in members:
                h["in_shape"] = True

    # ------------------------------------------------------------------ pozadina

    def _is_background(self, d) -> bool:
        """Prvi oblik preko cele strane je pozadina slajda, a ne oblik koji smeta pri kliktanju."""
        r, pr = d["rect"], self.page.rect
        if not d.get("fill") or (r & pr).get_area() < 0.97 * pr.get_area():
            return False
        if d["items"][0][0] != "re" or len(d["items"]) != 1:
            return False
        rgb = _rgb(d["fill"])
        if rgb != "FFFFFF":
            fill = self.slide.background.fill
            fill.solid()
            fill.fore_color.rgb = _RGB(rgb)
        return True

    # ------------------------------------------------------------------ slike

    def _clipped(self, drawings):
        """Crteži sečeni važećim isečkom (clip) iz PDF-a. Linije (npr. mreža kariranog papira
        koja izlazi daleko van slike) se seku geometrijski; ostali oblici koji izlaze van
        isečka postaju slika tačno isečenog dela (_clip_pictures)."""
        import pymupdf

        try:
            ext = self.page.get_drawings(extended=True)
            self._ext = ext
        except Exception:
            return drawings
        stack: dict[int, pymupdf.Rect] = {}
        clip_of: dict[int, pymupdf.Rect] = {}
        for x in ext:
            lvl = x.get("level") or 0
            if x.get("type") == "clip":
                sc = pymupdf.Rect(x["scissor"])
                for k in [k for k in stack if k >= lvl]:
                    del stack[k]
                stack[lvl] = sc
            elif x.get("type") == "group":
                continue
            elif x.get("seqno") is not None:
                eff = [r for k, r in stack.items() if k < lvl]
                if eff:
                    clip_of[x["seqno"]] = eff[-1] if len(eff) == 1 else _intersect_all(eff)
        out = []
        self.clip_pictures = []
        prect = self.page.rect
        for d in drawings:
            sc = clip_of.get(d.get("seqno"))
            r = d["rect"]
            if sc is not None:
                sc = sc & prect                              # ivicu strane seče i PowerPoint (slajd)
                if sc.x0 <= prect.x0 + 1 and sc.y0 <= prect.y0 + 1 and sc.x1 >= prect.x1 - 1 and sc.y1 >= prect.y1 - 1:
                    sc = None
            tol = max(2.5, d.get("width") or 0)              # ivica i izlazak od par tačaka se ne vide
            g = _geom_rect(d) or r                            # okvir geometrije, bez debljine ivice
            if sc is None or (g.x0 >= sc.x0 - tol and g.y0 >= sc.y0 - tol and g.x1 <= sc.x1 + tol
                              and g.y1 <= sc.y1 + tol):
                out.append(d)
                continue
            vis = r & sc
            if vis.is_empty and not (r.width == 0 or r.height == 0):
                continue                                     # potpuno van isečka: ne vidi se
            if d.get("type") == "s" and all(it[0] == "l" for it in d["items"]):
                items = []
                for it in d["items"]:
                    seg = _clip_segment(it[1], it[2], sc)
                    if seg:
                        items.append(("l", pymupdf.Point(*seg[0]), pymupdf.Point(*seg[1])))
                if items:
                    pts = [p for it in items for p in it[1:]]
                    out.append(dict(d, items=items, rect=pymupdf.Rect(min(p.x for p in pts), min(p.y for p in pts),
                                                                      max(p.x for p in pts), max(p.y for p in pts))))
                continue
            self.clip_pictures.append((d.get("seqno", 0), vis))   # verna slika isečenog dela
        return out

    def _image_clip(self, seq, log, r):
        """Vidljivi deo slike: pravougaonik slike presečen okvirom za isecanje.

        Česta je jedna velika slika (npr. više ikonica u jednoj) nacrtana više puta, a
        svaki put se kroz isecanje vidi drugi deo. Okviri u proširenom spisku crteža
        nemaju redni broj, pa se traže između susednih crteža; slici pripada prvi još
        neiskorišćen okvir koji leži unutar njenog pravougaonika."""
        import pymupdf

        if not hasattr(self, "_ext"):
            try:
                self._ext = self.page.get_drawings(extended=True)
            except Exception:
                self._ext = []
        if not hasattr(self, "_used_clips"):
            self._used_clips = set()
        ext = self._ext
        before = [i for i, x in enumerate(ext) if x.get("seqno") is not None and x["seqno"] < seq]
        after = [i for i, x in enumerate(ext) if x.get("seqno") is not None and x["seqno"] > seq]
        lo = before[-1] if before else -1
        hi = after[0] if after else len(ext)
        grown = pymupdf.Rect(r.x0 - 2, r.y0 - 2, r.x1 + 2, r.y1 + 2)
        for i in range(lo + 1, hi):
            x = ext[i]
            sc = x.get("scissor")
            if x.get("type") != "clip" or not sc or i in self._used_clips:
                continue
            sc = pymupdf.Rect(sc)
            if sc.is_empty or not grown.contains(sc):
                continue
            self._used_clips.add(i)
            return r & sc
        return r

    def _shade_clip(self, seq, log):
        """Okvir za isecanje koji važi za preliv sa rednim brojem seq.

        Okviri u proširenom spisku crteža nemaju redni broj, pa se traže između
        poslednjeg crteža pre preliva i prvog posle njega. Okviri koji se poklapaju
        sa drugim elementima iz tog raspona (npr. slikom) pripadaju njima."""
        import pymupdf

        if not hasattr(self, "_ext"):
            try:
                self._ext = self.page.get_drawings(extended=True)
            except Exception:
                self._ext = []
        ext, prect = self._ext, self.page.rect
        before = [i for i, x in enumerate(ext) if x.get("seqno") is not None and x["seqno"] < seq]
        after = [i for i, x in enumerate(ext) if x.get("seqno") is not None and x["seqno"] > seq]
        lo = before[-1] if before else -1
        hi = after[0] if after else len(ext)
        lo_seq = ext[lo]["seqno"] if lo >= 0 else -1
        hi_seq = ext[hi]["seqno"] if hi < len(ext) else len(log)
        others = [pymupdf.Rect(r) for s, (_, r) in enumerate(log)
                  if lo_seq < s < hi_seq and s != seq and _finite(pymupdf.Rect(r))]
        candidates = []
        for x in ext[lo + 1:hi]:
            sc = x.get("scissor")
            if x.get("type") != "clip" or not sc:
                continue
            sc = pymupdf.Rect(sc) & prect
            if sc.is_empty or sc.get_area() >= 0.97 * prect.get_area():
                continue
            if any(_close_rect(sc, o) for o in others):
                continue
            candidates.append((-(x.get("level") or 0), sc.get_area(), sc))
        return min(candidates, key=lambda c: (c[0], c[1]))[2] if candidates else pymupdf.Rect(prect)

    def _text_free(self):
        return self._cleaned(remove_vectors=False)

    def _image_layer(self):
        return self._cleaned(remove_vectors=True)

    def _cleaned(self, remove_vectors: bool):
        """Kopija strane bez teksta (i po želji bez vektora) za isecanje slika:
        tako slika ne nosi u sebi tekst ili oblike koji su već izmenjivi."""
        import pymupdf

        cache = self._clean or {}
        if remove_vectors not in cache:
            tmp = pymupdf.open()
            tmp.insert_pdf(self.doc, from_page=self.page.number, to_page=self.page.number)
            p = tmp[0]
            p.add_redact_annot(p.rect)
            p.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_NONE,
                graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED if remove_vectors is True
                else pymupdf.PDF_REDACT_LINE_ART_NONE,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE,
            )
            if remove_vectors == "pattern":
                # Ostaje samo ono što get_drawings ne vidi (popuna uzorkom): svaki prijavljeni
                # crtež i slika se brišu po svom okviru, a uzorak preko cele strane ostaje
                for x in p.get_drawings():
                    r = pymupdf.Rect(x["rect"])
                    p.add_redact_annot(pymupdf.Rect(r.x0 - 1, r.y0 - 1, r.x1 + 1, r.y1 + 1))
                for info in p.get_image_info():
                    r = pymupdf.Rect(info["bbox"]) & p.rect
                    if not r.is_empty:
                        p.add_redact_annot(r)
                p.apply_redactions(
                    images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED,
                    text=pymupdf.PDF_REDACT_TEXT_NONE,
                )
            cache[remove_vectors] = (tmp, p)
            self._clean = cache
        return cache[remove_vectors][1]

    def _picture(self, rect, src_page, seq, alpha=True, dpi=CROP_DPI, max_pixels=MAX_CROP_PIXELS,
                 fmt="png") -> bool:
        """Isečak strane kao slika na slajdu. False kad je isečak prazan (potpuno providan)."""
        area_in2 = (rect.width / 72) * (rect.height / 72)
        if area_in2 <= 0:
            return False
        dpi = int(min(dpi, math.sqrt(max_pixels / area_in2)))
        pix = src_page.get_pixmap(clip=rect, dpi=max(dpi, 30), alpha=alpha)
        if alpha and _fully_transparent(pix):
            return False
        if fmt == "jpeg" and not alpha:
            stream = io.BytesIO(pix.tobytes("jpeg", jpg_quality=JPEG_QUALITY))
        else:
            stream = io.BytesIO(pix.tobytes("png"))
        self.slide.shapes.add_picture(stream, self.X(rect.x0), self.Y(rect.y0), self.L(rect.width), self.L(rect.height))
        return True

    def _pattern_picture(self, seq, log) -> bool:
        """Popuna uzorkom (pattern), npr. pozadina slajda iz Keynote-a: isečak sa sloja na
        kome je ostao samo uzorak. Jednom po strani (MuPDF jednu pločicu može javiti više puta)."""
        if getattr(self, "_pattern_done", False):
            return False
        r = self._shade_clip(seq, log) & self.page.rect
        if r.width <= 0.5 or r.height <= 0.5:
            return False
        self._pattern_done = self._picture(r, self._cleaned("pattern"), seq, max_pixels=BACKGROUND_PIXELS)
        return self._pattern_done

    # ------------------------------------------------------------------ oblici

    def _path(self, d):
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.oxml.ns import qn
        from pptx.util import Emu

        items = d["items"]
        fill, stroke = d.get("fill"), d.get("color")
        if d.get("type") == "f":
            stroke = None
        if d.get("type") == "s":
            fill = None
        if fill is None and stroke is None:
            return
        width = d.get("width") or 0

        pts = _path_points(items)
        if not pts:
            return
        x0, y0 = min(p[0] for p in pts), min(p[1] for p in pts)
        x1, y1 = max(p[0] for p in pts), max(p[1] for p in pts)
        if x1 - x0 < 0.05 and y1 - y0 < 0.05:
            return
        preset = self.presets.get(id(d))
        if preset:
            x0, y0, x1, y1 = preset["x0"], preset["y0"], preset["x0"] + preset["w"], preset["y0"] + preset["h"]
        bw, bh = self.L(x1 - x0), self.L(y1 - y0)

        shp = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(self.X(x0)), Emu(self.Y(y0)), Emu(bw), Emu(bh))
        sp = shp._element
        style = sp.find(qn("p:style"))
        if style is not None:
            sp.remove(style)  # bez teme: boje i ivice dolaze samo iz PDF-a
        self.shape_ids[id(d)] = shp.shape_id

        simple_rect = len(items) == 1 and items[0][0] == "re"
        if preset:
            _set_preset(sp, preset)
            self.stats["presets"] += 1
        elif not simple_rect:
            sp_pr = sp.spPr
            prst = sp_pr.find(qn("a:prstGeom"))
            geom = _cust_geom(items, x0, y0, bw, bh, self.k, close=d.get("closePath", False), filled=fill is not None)
            prst.addprevious(geom)
            sp_pr.remove(prst)

        if fill is not None:
            shp.fill.solid()
            shp.fill.fore_color.rgb = _RGB(_rgb(fill))
            _set_alpha(sp.spPr.find(qn("a:solidFill")), d.get("fill_opacity"))
        else:
            shp.fill.background()

        if stroke is not None:
            shp.line.color.rgb = _RGB(_rgb(stroke))
            shp.line.width = Emu(max(3175, int(width * self.k)))
            ln = sp.spPr.find(qn("a:ln"))
            _set_alpha(ln.find(qn("a:solidFill")), d.get("stroke_opacity"))
            _set_dash(ln, d.get("dashes"), width)
            cap = d.get("lineCap")
            cap = cap[0] if isinstance(cap, (tuple, list)) else cap
            if ln.attrib.pop("kfDots", None):
                cap = None                              # tačkasta linija: ravan kraj (vidi _set_dash)
            if cap in (1, 2):
                ln.set("cap", "rnd" if cap == 1 else "sq")
        else:
            shp.line.fill.background()

        if id(d) in self.shape_text:
            group, tr, align = self.shape_text[id(d)]
            self._shape_text(shp, group, tr, align)

    def _connector(self, d, line):
        """Linija/strelica kao PowerPoint spojnica (p:cxnSp) sa vrhovima strelica."""
        from pptx.enum.dml import MSO_LINE
        from pptx.enum.shapes import MSO_CONNECTOR
        from pptx.oxml.ns import qn
        from pptx.util import Emu

        prst, x, y, w, h, rot, fh, fv, adj = line["geo"]
        cx = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(self.X(x)), Emu(self.Y(y)),
                                             Emu(self.X(x + w)), Emu(self.Y(y + h)))
        el = cx._element
        style = el.find(qn("p:style"))
        if style is not None:
            el.remove(style)
        xfrm = el.spPr.find(qn("a:xfrm"))
        xfrm.find(qn("a:off")).set("x", str(self.X(x)))
        xfrm.find(qn("a:off")).set("y", str(self.Y(y)))
        xfrm.find(qn("a:ext")).set("cx", str(int(round(w * self.k))))
        xfrm.find(qn("a:ext")).set("cy", str(int(round(h * self.k))))
        for attr, on in (("flipH", fh), ("flipV", fv)):
            if on:
                xfrm.set(attr, "1")
            elif attr in xfrm.attrib:
                del xfrm.attrib[attr]
        if rot:
            xfrm.set("rot", str(int(rot * 60000)))
        geom = el.spPr.find(qn("a:prstGeom"))
        geom.set("prst", prst)
        _set_av(geom, adj)

        cx.line.color.rgb = _RGB(_rgb(line["color"]))
        cx.line.width = Emu(max(3175, int(line["width"] * self.k)))
        ln = el.spPr.find(qn("a:ln"))
        if line["dashed"]:
            if not _set_dash(ln, d.get("dashes"), line["width"]):
                cx.line.dash_style = MSO_LINE.DASH
                ln = el.spPr.find(qn("a:ln"))
            cap = d.get("lineCap")
            cap = cap[0] if isinstance(cap, (tuple, list)) else cap
            if ln.attrib.pop("kfDots", None):
                cap = None
            if cap in (1, 2):
                ln.set("cap", "rnd" if cap == 1 else "sq")
        _set_alpha(ln.find(qn("a:solidFill")), line.get("opacity"))
        for end, tag in (("start", "a:headEnd"), ("end", "a:tailEnd")):
            if end in line["heads"]:
                kind, hw, hl = line["heads"][end]
                ln.append(ln.makeelement(qn(tag), {"type": kind, "w": hw, "len": hl}))
        for end, cxn in zip(("st", "end"), line["cxn"]):
            if cxn:
                self.pending.append((el, end, cxn[0], cxn[1]))
        self.stats["connectors"] += 1

    def _bind_connectors(self):
        """Krajevi spojnica se vezuju za tačke spajanja oblika, pa prate oblike kad se pomeraju."""
        from pptx.oxml.ns import qn

        for el, end, key, idx in sorted(self.pending, key=lambda p: p[1] != "st"):
            sid = self.shape_ids.get(key)
            if sid is None:
                continue
            c_pr = el.find(qn("p:nvCxnSpPr")).find(qn("p:cNvCxnSpPr"))
            node = c_pr.makeelement(qn("a:stCxn" if end == "st" else "a:endCxn"), {"id": str(sid), "idx": str(idx)})
            if end == "st":
                c_pr.insert(0 if c_pr.find(qn("a:cxnSpLocks")) is None else 1, node)
            else:
                c_pr.append(node)
            self.stats["connector_ends_bound"] += 1

    # ------------------------------------------------------------------ tabele

    def _find_tables(self):
        try:
            found = self.page.find_tables().tables
        except Exception:
            return []
        result = []
        for t in found:
            data = t.extract()
            cells = [c for row in data for c in row if c is not None]
            filled = [c for c in cells if c and c.strip()]
            if t.row_count < 2 or t.col_count < 2 or len(filled) < 3 or len(filled) < 0.3 * len(cells):
                continue
            if not self._table_keeps_text(t, data):
                continue          # pogrešno prepoznata struktura: oblici i tekst daju verniji izgled
            rows = [[tuple(c) if c else None for c in r.cells] for r in t.rows]
            result.append({"bbox": _R(t.bbox), "rows": rows, "data": data,
                           "row_bbox": [_R(r.bbox) for r in t.rows]})
        return result

    def _table_keeps_text(self, t, data) -> bool:
        """Tabela je prava samo ako njene ćelije sadrže (skoro) sav tekst koji u PDF-u stoji
        unutar nje. Kad find_tables pogrešno odredi redove i kolone (npr. tabela samo sa
        vodoravnim linijama i vitičastom zagradom), deo teksta ostaje van ćelija i nestao bi."""
        import pymupdf

        box = pymupdf.Rect(t.bbox)
        inside = "".join(self.page.get_textbox(box).split())
        if not inside:
            return True
        got = "".join("".join(c.split()) for row in data for c in row if c)
        from collections import Counter

        want, have = Counter(inside), Counter(got)
        kept = sum(min(n, have[ch]) for ch, n in want.items())
        return kept >= 0.95 * sum(want.values())

    def _table(self, tab, drawings_inside, spans):
        from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
        from pptx.oxml.ns import qn
        from pptx.util import Emu, Pt

        rows, data, box = tab["rows"], tab["data"], tab["bbox"]
        n_rows, n_cols = len(rows), max(len(r) for r in rows)

        # Granice kolona: najmanji x0 svake kolone
        col_x = []
        for c in range(n_cols):
            xs = [r[c][0] for r in rows if c < len(r) and r[c]]
            col_x.append(min(xs) if xs else (col_x[-1] if col_x else box.x0))
        col_x.append(box.x1)
        row_y = [rb.y0 for rb in tab["row_bbox"]] + [box.y1]

        gf = self.slide.shapes.add_table(n_rows, n_cols, Emu(self.X(box.x0)), Emu(self.Y(box.y0)),
                                         Emu(self.L(box.width)), Emu(self.L(box.height)))
        table = gf.table
        tbl_pr = gf._element.graphic.graphicData.tbl.tblPr
        style_id = tbl_pr.find(qn("a:tableStyleId"))
        if style_id is None:
            style_id = tbl_pr.makeelement(qn("a:tableStyleId"), {})
            tbl_pr.append(style_id)
        style_id.text = NO_STYLE_TABLE
        for attr in ("first_row", "horz_banding", "first_col", "last_row", "last_col", "vert_banding"):
            setattr(table, attr, False)
        for c in range(n_cols):
            table.columns[c].width = Emu(self.L(max(col_x[c + 1] - col_x[c], 2)))
        for r in range(n_rows):
            table.rows[r].height = Emu(self.L(max(row_y[r + 1] - row_y[r], 2)))

        # Ivice: tanke linije i tanki pravougaonici unutar tabele
        border_colors, border_widths = Counter(), []
        fills = []
        for d in drawings_inside:
            r = d["rect"]
            thin = min(r.width, r.height) < 2.2
            if d.get("color") and d.get("type") in ("s", "fs"):
                border_colors[_rgb(d["color"])] += 1
                border_widths.append(d.get("width") or 0.5)
            elif d.get("fill") and thin:
                border_colors[_rgb(d["fill"])] += 1
                border_widths.append(min(r.width, r.height))
            elif d.get("fill"):
                fills.append(d)
        border = (border_colors.most_common(1)[0][0], statistics.median(border_widths)) if border_colors else None

        covered = set()
        for r in range(n_rows):
            for c in range(n_cols):
                bb = rows[r][c] if c < len(rows[r]) else None
                if bb is None or (r, c) in covered:
                    continue
                cell_rect = _R(bb)
                c_end = max(c, max((i for i in range(n_cols) if col_x[i] < cell_rect.x1 - 1), default=c))
                r_end = max(r, max((i for i in range(n_rows) if row_y[i] < cell_rect.y1 - 1), default=r))
                cell = table.cell(r, c)
                if c_end > c or r_end > r:
                    cell.merge(table.cell(r_end, c_end))
                    covered.update((rr, cc) for rr in range(r, r_end + 1) for cc in range(c, c_end + 1))

                # Pozadina ćelije: popunjen pravougaonik koji je pokriva
                bg = None
                for d in fills:
                    if (d["rect"] & cell_rect).get_area() >= 0.8 * cell_rect.get_area():
                        bg = d
                if bg is not None:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = _RGB(_rgb(bg["fill"]))
                else:
                    cell.fill.background()

                # Tekst sa formatom iz PDF-a
                inside = [s for s, _ in spans if _inside(s["bbox"], cell_rect, 1.0)]
                text = (data[r][c] or "") if r < len(data) and c < len(data[r]) else ""
                tf = cell.text_frame
                tf.word_wrap = True
                lines = text.split("\n") if text else [""]
                tf.word_wrap = len(lines) > 1   # širi zamenski font ne sme da prelomi broj u dva reda
                fmt = _dominant_format(inside)
                align = PP_ALIGN.LEFT
                # Unutrašnje margine i poravnanje se čitaju iz položaja teksta u PDF-u
                m_l = m_r = m_t = m_b = 2.0
                anchor = MSO_ANCHOR.MIDDLE
                if inside:
                    tx0 = min(s["bbox"][0] for s in inside)
                    tx1 = max(s["bbox"][2] for s in inside)
                    ty0 = min(s["bbox"][1] for s in inside)
                    ty1 = max(s["bbox"][3] for s in inside)
                    left_gap, right_gap = tx0 - cell_rect.x0, cell_rect.x1 - tx1
                    top_gap, bottom_gap = ty0 - cell_rect.y0, cell_rect.y1 - ty1
                    if abs(left_gap - right_gap) < 3 and left_gap > 4:
                        align, m_l, m_r = PP_ALIGN.CENTER, 1.0, 1.0
                    elif right_gap < left_gap - 4 or (_NUMBER.match(text.strip()) and right_gap < left_gap):
                        align, m_l, m_r = PP_ALIGN.RIGHT, 1.0, max(0.0, min(right_gap, 30))
                    else:
                        m_l, m_r = max(0.0, min(left_gap, 30)), 1.0
                    if abs(top_gap - bottom_gap) > 3:
                        anchor = MSO_ANCHOR.TOP if top_gap < bottom_gap else MSO_ANCHOR.BOTTOM
                        m_t, m_b = max(0.0, min(top_gap, 40)), max(0.0, min(bottom_gap, 40))
                    else:
                        m_t = m_b = 0.5
                cell.margin_left, cell.margin_right = Emu(self.L(m_l)), Emu(self.L(m_r))
                cell.margin_top, cell.margin_bottom = Emu(self.L(m_t)), Emu(self.L(m_b))
                cell.vertical_anchor = anchor
                for li, line in enumerate(lines):
                    p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                    p.alignment = align
                    run = p.add_run()
                    run.text = line
                    if fmt:
                        self._apply_font(run.font, fmt)
                    else:
                        run.font.size = Pt(max(4.0, 10 * self.k / EMU))
                self._cell_borders(cell, border)

    def _cell_borders(self, cell, border):
        from pptx.oxml.ns import qn

        tc_pr = cell._tc.get_or_add_tcPr()
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            old = tc_pr.find(qn(tag))
            if old is not None:
                tc_pr.remove(old)
        # Redosled u šemi: lnL, lnR, lnT, lnB pa tek onda popuna
        first_fill = next((ch for ch in tc_pr if ch.tag in (qn("a:solidFill"), qn("a:noFill"))), None)
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            ln = tc_pr.makeelement(qn(tag), {})
            if border:
                ln.set("w", str(max(3175, int(border[1] * self.k))))
                sf = ln.makeelement(qn("a:solidFill"), {})
                clr = sf.makeelement(qn("a:srgbClr"), {"val": border[0]})
                sf.append(clr)
                ln.append(sf)
            else:
                ln.append(ln.makeelement(qn("a:noFill"), {}))
            if first_fill is not None:
                first_fill.addprevious(ln)
            else:
                tc_pr.append(ln)

    # ------------------------------------------------------------------ tekst

    def _text_groups(self, blocks, used_spans, hidden):
        """Redovi teksta se spajaju u jedan text box kad imaju isti prored i
        poravnanje, da bi pasus ostao pasus i lako se menjao."""
        groups = []
        for b in blocks:
            if b["type"] != 0:
                continue
            cur = None
            for line in b["lines"]:
                sp = [s for s in line["spans"] if s["text"] and id(s) not in used_spans
                      and not _hidden(s["bbox"], hidden)]
                if not "".join(s["text"] for s in sp).strip():
                    continue
                ln = {"spans": sp, "bbox": _union([s["bbox"] for s in sp]), "dir": line["dir"],
                      "base": sp[0]["origin"][1], "size": max(s["size"] for s in sp)}
                horizontal = abs(line["dir"][1]) < 0.01 and line["dir"][0] > 0
                if not horizontal:
                    groups.append({"lines": [ln], "rotated": True})
                    cur = None
                    continue
                if cur and self._fits(cur, ln):
                    cur["lines"].append(ln)
                    continue
                cur = {"lines": [ln], "rotated": False}
                groups.append(cur)
        return groups

    @staticmethod
    def _alignments(lines):
        tol = 1.5
        x0s = [l["bbox"].x0 for l in lines]
        x1s = [l["bbox"].x1 for l in lines]
        cs = [(a + b) / 2 for a, b in zip(x0s, x1s)]
        out = []
        if max(x0s) - min(x0s) <= tol:
            out.append("left")
        if max(cs) - min(cs) <= tol:
            out.append("center")
        if max(x1s) - min(x1s) <= tol:
            out.append("right")
        return out

    def _fits(self, group, ln):
        lines = group["lines"]
        last = lines[-1]
        gap = ln["base"] - last["base"]
        if gap <= 0 or gap > 2.2 * max(ln["size"], last["size"]):
            return False
        if len(lines) >= 2:
            spacing = lines[1]["base"] - lines[0]["base"]
            if abs(gap - spacing) > 1.0:
                return False
        if abs(ln["size"] - last["size"]) > 0.6 * max(ln["size"], last["size"]):
            return False
        return bool(self._alignments(lines + [ln]))

    def _layout(self, lines):
        n = len(lines)
        spacing = (lines[-1]["base"] - lines[0]["base"]) / (n - 1) if n > 1 else 1.2 * lines[0]["size"]
        align = "left"
        if n > 1:
            al = self._alignments(lines)
            align = "left" if "left" in al else al[0]
        x0 = min(l["bbox"].x0 for l in lines)
        x1 = max(l["bbox"].x1 for l in lines)
        width = (x1 - x0) * 1.04 + 2   # rezerva ako je zamenski font malo širi
        if align == "left":
            left = x0
        elif align == "center":
            left = (x0 + x1) / 2 - width / 2
        else:
            left = x1 - width
        top = lines[0]["base"] - BASELINE * spacing
        return dict(n=n, spacing=spacing, align=align, x0=x0, x1=x1, width=width, left=left, top=top)

    def _paragraphs(self, tf, lines, align, spacing):
        from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
        from pptx.util import Pt

        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        pp_align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        for i, ln in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            self._para = i
            p.alignment = pp_align
            p.line_spacing = Pt(spacing * self.k / EMU)
            p.space_before = p.space_after = Pt(0)
            self._runs(p, ln["spans"])

    def _text(self, group):
        from pptx.enum.text import MSO_ANCHOR
        from pptx.util import Emu

        lines = group["lines"]
        if max(s["size"] for ln in lines for s in ln["spans"]) * self.k / EMU < MIN_PT:
            # PowerPoint ne zna za slova manja od 1 pt: takav tekst (mikroštampa, fusnote na
            # umanjenom planu) ostaje verna slika umesto gomile preklopljenih slova
            return self._picture(_union([ln["bbox"] for ln in lines]), self.page, 0)
        if group["rotated"]:
            return self._rotated_text(lines[0])
        lay = self._layout(lines)
        tb = self.slide.shapes.add_textbox(Emu(self.X(lay["left"])), Emu(self.Y(lay["top"])),
                                           Emu(self.L(lay["width"])), Emu(self.L(lay["spacing"] * lay["n"])))
        tf = tb.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP
        self._gaps = []
        self._paragraphs(tf, lines, lay["align"], lay["spacing"])
        first = lines[0]
        text = "".join(sp["text"] for sp in first["spans"])
        ref = max(first["spans"], key=lambda sp: sp["size"])
        self.expect.append({"id": tb.shape_id, "text": text, "base": self.Y(ref["origin"][1]),
                            "x": self.X(first["spans"][0]["origin"][0]), "size": first["size"] * self.k,
                            "gaps": self._gaps})
        self._gaps = []

    def _shape_text(self, shp, group, tr, align="center"):
        """Tekst u obliku: unutrašnje margine se biraju tako da tekst ostane tačno
        gde je bio, a okvir za tekst je okvir preseta (tr, u poenima PDF-a)."""
        from pptx.enum.text import MSO_ANCHOR
        from pptx.util import Emu

        lines = group["lines"]
        lay = self._layout(lines)
        height = lay["spacing"] * lay["n"]
        cx = (lay["x0"] + lay["x1"]) / 2
        dl, dr = cx - tr[0], tr[2] - cx
        m_l, m_r = (dl - dr, 0.0) if dl > dr else (0.0, dr - dl)
        if align == "left":
            m_l, m_r = max(0.0, lay["x0"] - tr[0]), 0.0
        elif align == "right":
            m_l, m_r = 0.0, max(0.0, tr[2] - lay["x1"])
        box_h = tr[3] - tr[1]
        t_ins, b_ins = lay["top"] - tr[1], tr[3] - (lay["top"] + height)
        if 0 <= t_ins < box_h:
            anchor, m_t, m_b = MSO_ANCHOR.TOP, t_ins, 0.0
        elif 0 <= b_ins < box_h:
            anchor, m_t, m_b = MSO_ANCHOR.BOTTOM, 0.0, b_ins
        else:
            cy = lay["top"] + height / 2
            du, dd = cy - tr[1], tr[3] - cy
            anchor = MSO_ANCHOR.MIDDLE
            m_t, m_b = (du - dd, 0.0) if du > dd else (0.0, dd - du)
        tf = shp.text_frame
        emu = lambda v: Emu(max(0, int(round(v * self.k))))
        tf.margin_left, tf.margin_right = emu(m_l), emu(m_r)
        tf.margin_top, tf.margin_bottom = emu(m_t), emu(m_b)
        tf.vertical_anchor = anchor
        self._paragraphs(tf, lines, align, lay["spacing"])
        self.stats["text_in_shapes"] += 1

    # ------------------------------------------------------------------ grafikoni

    def _chart(self, ch):
        """Prepoznat stubičasti grafikon kao pravi PowerPoint grafikon sa podacima."""
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_MARK
        from pptx.util import Emu

        x0, y0, x1, y1 = ch["bbox"]
        cw, chh = x1 - x0, y1 - y0
        fmt = ch["axis_fmt"]
        data = CategoryChartData(number_format=ch["label_fmt"])
        data.categories = ch["categories"]
        for i, s in enumerate(ch["series"]):
            data.add_series(s["name"] or _t("Serija {n}", n=i + 1), s["values"])
        kind = ch.get("kind", "column")
        ctype = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                 "stacked": XL_CHART_TYPE.COLUMN_STACKED, "pie": XL_CHART_TYPE.PIE,
                 "line": XL_CHART_TYPE.LINE_MARKERS if any(sr.get("marker") for sr in ch["series"])
                 else XL_CHART_TYPE.LINE}[kind]
        gf = self.slide.shapes.add_chart(ctype, Emu(self.X(x0)), Emu(self.Y(y0)),
                                         Emu(self.L(cw)), Emu(self.L(chh)), data)
        chart = gf.chart
        self.shape_ids[id(ch)] = gf.shape_id
        span = ch["tick_span"] or ch["value_span"]
        if span:
            self._chart_font(chart.font, span)
        plot = chart.plots[0]
        if kind in ("column", "bar", "stacked"):
            plot.gap_width = ch["gap"]
            plot.overlap = ch["overlap"]
        plot.vary_by_categories = bool(ch["point_fills"])
        for ser, s in zip(plot.series, ch["series"]):
            if kind == "line":
                self._line_series(ser, s)
                continue
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = _RGB(_rgb(s["fill"]))
            if kind != "pie":
                ser.invert_if_negative = False
            for i, fill in enumerate(ch["point_fills"] or []):
                pt = ser.points[i].format.fill
                pt.solid()
                pt.fore_color.rgb = _RGB(_rgb(fill))
                if kind == "pie" and ch.get("stroke") is not None:
                    ln = ser.points[i].format.line
                    ln.color.rgb = _RGB(_rgb(ch["stroke"]))
                    ln.width = Emu(max(3175, int((ch.get("stroke_width") or 1) * self.k)))
        if kind == "pie":
            self._pie_rest(chart, plot, ch, x0, y0, cw, chh)
            return

        va, ca = chart.value_axis, chart.category_axis
        if ch["axis"]:
            va.minimum_scale, va.maximum_scale = ch["axis"]["min"], ch["axis"]["max"]
            va.major_unit = ch["axis"]["major"]
        va.has_major_gridlines = ch["grid"] is not None
        if ch["grid"] is not None:
            self._chart_line(va.major_gridlines.format.line, ch["grid"])
        va.tick_labels.number_format = fmt
        va.tick_labels.number_format_is_linked = False
        if ch["value_span"]:
            self._chart_font(va.tick_labels.font, ch["value_span"])
        else:
            va.visible = False
        if ch["tick_span"]:
            self._chart_font(ca.tick_labels.font, ch["tick_span"])
        for axis, d in ((va, ch["val_axis"]), (ca, ch["cat_axis"])):
            if d is not None:
                self._chart_line(axis.format.line, d)
            else:
                axis.format.line.fill.background()
            axis.major_tick_mark = XL_TICK_MARK.OUTSIDE if ch["ticks"] and d is not None else XL_TICK_MARK.NONE
            axis.minor_tick_mark = XL_TICK_MARK.NONE

        if ch["data_labels"]:
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format, dl.number_format_is_linked = ch["label_fmt"], False
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            self._chart_font(dl.font, ch["data_label_span"])

        legend = ch["legend"]
        chart.has_legend = legend is not None
        if legend is not None:
            px0, py0, px1, py1 = ch["plot"]
            lcx, lcy = (legend[0] + legend[2]) / 2, (legend[1] + legend[3]) / 2
            if legend[1] >= py1:
                pos = XL_LEGEND_POSITION.BOTTOM
            elif legend[3] <= py0:
                pos = XL_LEGEND_POSITION.TOP
            elif lcx > px1:
                pos = XL_LEGEND_POSITION.RIGHT
            else:
                pos = XL_LEGEND_POSITION.LEFT
            chart.legend.position = pos
            chart.legend.include_in_layout = False
            if ch["legend_span"]:
                self._chart_font(chart.legend.font, ch["legend_span"])
            # Ručni okvir legende PowerPoint popunjava razvlačenjem razmaka između stavki,
            # pa legenda ostaje na automatskom mestu uz izabranu ivicu (tako je i u originalu).
        title = ch["title"]
        chart.has_title = title is not None
        if title is not None:
            tf = chart.chart_title.text_frame
            tf.text = title["text"]
            self._chart_font(tf.paragraphs[0].runs[0].font, title["span"])
        px0, py0, px1, py1 = ch["plot"]
        _manual_layout(chart._chartSpace.chart.plotArea, "inner",
                       ((px0 - x0) / cw, (py0 - y0) / chh, (px1 - px0) / cw, (py1 - py0) / chh))
        _chart_area(chart, ch["frame"], self.k)
        self.stats["charts"] += 1

    def _line_series(self, ser, s):
        """Linijska serija: boja i debljina linije, oznake tačaka kao u PDF-u."""
        from pptx.enum.chart import XL_MARKER_STYLE
        from pptx.util import Emu, Pt

        ser.smooth = False
        ln = ser.format.line
        ln.color.rgb = _RGB(_rgb(s["line"]))
        ln.width = Emu(max(3175, int(s.get("width", 1.0) * self.k)))
        mk = ser.marker
        if s.get("marker"):
            mk.style = {"square": XL_MARKER_STYLE.SQUARE, "diamond": XL_MARKER_STYLE.DIAMOND,
                        "triangle": XL_MARKER_STYLE.TRIANGLE}.get(s.get("marker_shape"), XL_MARKER_STYLE.CIRCLE)
            size = s.get("marker_size", 5) * self.k / EMU
            mk.size = max(2, min(72, int(round(size))))
            mk.format.fill.solid()
            mk.format.fill.fore_color.rgb = _RGB(_rgb(s["line"]))
            mk.format.line.color.rgb = _RGB(_rgb(s["line"]))
        else:
            mk.style = XL_MARKER_STYLE.NONE

    def _pie_rest(self, chart, plot, ch, x0, y0, cw, chh):
        """Pita: natpisi podataka, legenda, oblast crtanja (krug) i okvir."""
        from pptx.enum.chart import XL_LABEL_POSITION, XL_LEGEND_POSITION

        if ch["data_labels"]:
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format, dl.number_format_is_linked = ch["label_fmt"], False
            dl.position = {"outside": XL_LABEL_POSITION.OUTSIDE_END, "inside_end": XL_LABEL_POSITION.INSIDE_END
                           }.get(ch.get("label_pos"), XL_LABEL_POSITION.CENTER)
            self._chart_font(dl.font, ch["data_label_span"])
        legend = ch["legend"]
        chart.has_legend = legend is not None
        if legend is not None:
            px0, py0, px1, py1 = ch["plot"]
            lcx = (legend[0] + legend[2]) / 2
            pos = (XL_LEGEND_POSITION.BOTTOM if legend[1] >= py1 else XL_LEGEND_POSITION.TOP if legend[3] <= py0
                   else XL_LEGEND_POSITION.RIGHT if lcx > px1 else XL_LEGEND_POSITION.LEFT)
            chart.legend.position = pos
            chart.legend.include_in_layout = False
            if ch["legend_span"]:
                self._chart_font(chart.legend.font, ch["legend_span"])
        chart.has_title = False
        px0, py0, px1, py1 = ch["plot"]
        _manual_layout(chart._chartSpace.chart.plotArea, "inner",
                       ((px0 - x0) / cw, (py0 - y0) / chh, (px1 - px0) / cw, (py1 - py0) / chh))
        _chart_area(chart, ch["frame"], self.k)
        self.stats["charts"] += 1

    def _chart_font(self, font, span):
        from pptx.util import Pt

        name, flags = span.get("font", ""), span.get("flags", 0)
        font.name = self.fonts.family(name, flags)
        font.size = Pt(_pt(span["size"] * self.k / EMU))
        font.bold = bool(flags & 16) or "bold" in name.lower()
        font.color.rgb = _RGB("%06X" % (span.get("color", 0) & 0xFFFFFF))

    def _chart_line(self, line, d):
        from pptx.util import Emu

        line.color.rgb = _RGB(_rgb(d.get("color")))
        line.width = Emu(max(3175, int((d.get("width") or 0.75) * self.k)))

    def _rotated_text(self, ln):
        from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
        from pptx.util import Emu, Pt

        dx, dy = ln["dir"]
        angle = math.degrees(math.atan2(dy, dx))
        r = ln["bbox"]
        vertical = abs(dy) > abs(dx)
        w = (r.height if vertical else r.width) * 1.04 + 2
        h = ln["size"] * 1.25
        cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        tb = self.slide.shapes.add_textbox(Emu(self.X(cx - w / 2)), Emu(self.Y(cy - h / 2)),
                                           Emu(self.L(w)), Emu(self.L(h)))
        tb.rotation = angle
        tf = tb.text_frame
        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        self._runs(p, ln["spans"], ln["dir"])

    def _runs(self, p, spans, direction=(1, 0)):
        from pptx.util import Pt

        dx, dy = abs(direction[0]), abs(direction[1])
        ref = max(spans, key=lambda sp: sp["size"]) if spans else None
        for i, s in enumerate(spans):
            anchor = None
            if i > 0 and dy < 0.01 and "origin" in s and p.runs:
                prev = p.runs[-1]
                anchor = {"para": self._para, "run": len(p.runs) - 1, "n": max(1, len(prev.text)),
                          "text": s["text"], "x": self.X(s.get("first", s["origin"])[0]),
                          "y": self.Y(s.get("first", s["origin"])[1])}
                self._gaps.append(anchor)
            text = s["text"]
            b = s["bbox"]
            length = (b[2] - b[0]) if dy < 0.01 else (b[3] - b[1]) if dx < 0.01 else (b[2] - b[0]) / max(dx, 1e-6)
            # Praznina do sledećeg dela reda (npr. strelica nabrajanja pa tekst): u PDF-u je
            # to samo pomeren početak, a u PowerPoint-u postaje razmak tačne širine
            gap_after = None
            if dy < 0.01 and i + 1 < len(spans) and text and not text[-1].isspace():
                nxt = spans[i + 1]
                gap = nxt["bbox"][0] - b[2]
                if gap > 0.2 * s["size"] and not nxt["text"][:1].isspace():
                    gap_after = (gap, nxt)
            run = p.add_run()
            run.text = text
            family, size, bold, italic = self._apply_font(run.font, s)
            lead = len(text) - len(text.lstrip())
            if anchor is not None and lead and "first" not in s:
                # provera meri prvo slovo, pa i očekivani početak preskače vodeće razmake
                w = self.fonts.width(family, bold, italic, text[:lead], size)
                anchor["x"] += int(round((w if w is not None else 0.25 * size * lead) * EMU))
            # Indeks (V_N) ili eksponent: deo reda sa spuštenom/podignutom osnovnom linijom
            if dy < 0.01 and ref is not None and s is not ref and "origin" in s and "origin" in ref:
                shift = ref["origin"][1] - s["origin"][1]          # > 0: iznad, < 0: ispod
                if abs(shift) > 0.08 * s["size"] and s["size"] < ref["size"] * 0.95:
                    # PowerPoint deo sa pomerenom osnovnom linijom sam smanji na 2/3 (izmereno):
                    # zadaje se 1,5× veći, pa iscrtan bude tačno originalne veličine
                    shown = _pt(size * SUBSCRIPT_SCALE)
                    run.font.size = Pt(shown)
                    shift_pt = shift * self.k / EMU
                    run.font._rPr.set("baseline", str(int(round(shift_pt / shown * 100000))))
            # Razmak slova tako da reč zauzme tačno onoliko mesta koliko u PDF-u;
            # inače bi se zamenski font „razvukao“ ili „skupio“ i pomerio ostatak reda.
            target = length * self.k / EMU
            actual = self.fonts.width(family, bold, italic, text, size)
            drawn = actual if actual else target          # širina ovog dela u PowerPoint-u
            if actual and len(text) > 1 and target > 0:
                spc = (target - actual) / len(text)
                # Jako sužavanje razmakom sudara slova (zamenski font je širi od originala):
                # razmak se smanjuje najviše za MAX_TIGHTEN, a ostatak ide na veličinu slova
                if spc < -MAX_TIGHTEN * size and len(text.strip()) > 1:
                    n = len(text)
                    f = target / (actual - n * MAX_TIGHTEN * size)
                    f = max(MIN_SHRINK, min(1.0, f))
                    if f < 0.995:
                        size = _pt(size * f)
                        run.font.size = Pt(size)
                        actual = self.fonts.width(family, bold, italic, text, size) or actual * f
                        spc = (target - actual) / n
                spc = max(-MAX_TIGHTEN * size, min(0.5 * size, spc))
                if abs(spc) >= 0.01:
                    # i razmak slova PowerPoint kod indeksa smanji na 2/3
                    k_spc = SUBSCRIPT_SCALE if run.font._rPr.get("baseline") else 1.0
                    run.font._rPr.set("spc", str(int(round(spc * 100 * k_spc))))
                    drawn = actual + spc * len(text)
            if gap_after is not None:
                gap, nxt = gap_after
                sp_run = p.add_run()
                sp_run.text = " "
                fam2, size2, bold2, italic2 = self._apply_font(sp_run.font, {**nxt, "text": " "})
                w = self.fonts.width(fam2, bold2, italic2, " ", size2) or 0.25 * size2
                # do početka sledećeg dela, računato od mesta gde se ovaj stvarno završava
                extra = (nxt["bbox"][0] - b[0]) * self.k / EMU - drawn - w
                if abs(extra) >= 0.01:
                    sp_run.font._rPr.set("spc", str(int(round(extra * 100))))

    def _apply_font(self, font, s):
        from pptx.util import Pt

        name = s.get("font", "")
        flags = s.get("flags", 0)
        low = name.lower()
        size = _pt(s["size"] * self.k / EMU)
        bold = bool(flags & 16) or "bold" in low or "black" in low or "heavy" in low
        italic = bool(flags & 2) or "italic" in low or "oblique" in low
        face = self.fonts.face_for(name, s.get("text", ""))
        if face is not None:
            family, bold, italic = face.family, face.bold, face.italic
        else:
            family = self.fonts.family(name, flags, bold)
        font.name = family
        font.size = Pt(size)
        font.bold, font.italic = bold, italic
        font.color.rgb = _RGB("%06X" % (s.get("color", 0) & 0xFFFFFF))
        return family, size, bold, italic


# ====================================================================== pomoćne

MIN_PT = 1.0                # najmanja veličina slova u PowerPoint-u
MAX_TIGHTEN = 0.03         # najviše toliko (deo veličine slova) se sme smanjiti razmak slova
MIN_SHRINK = 0.75           # slova se smanjuju najviše do 75 % kad zamenski font ne staje


def _pt(size: float) -> float:
    """Veličina slova za PowerPoint: na desetinu poena (sz je u stotim delovima poena)."""
    return max(MIN_PT, round(size, 1))


def _set_dash(ln, dashes, width) -> bool:
    """Isprekidana linija iz PDF-a („[ 0.004 12 ] 0.5 d“) kao a:custDash: dužine crtica i
    razmaka u hiljaditim delovima procenta debljine linije. Crtica dužine 0 sa zaobljenim
    krajem je tačka, kao u PDF-u. False kad linija nije isprekidana ili zapis nije jasan."""
    from lxml import etree
    from pptx.oxml.ns import qn

    text = (dashes or "").strip()
    m = re.match(r"\[\s*([^\]]*)\]", text)
    if not m or ln is None:
        return False
    try:
        nums = [float(v) for v in m.group(1).split()]
    except ValueError:
        return False
    if not nums or all(v <= 0 for v in nums):
        return False
    if len(nums) % 2:
        nums = nums * 2
    w = max(float(width or 0), 0.1)
    for tag in ("a:prstDash", "a:custDash"):
        for old in ln.findall(qn(tag)):
            ln.remove(old)
    cust = etree.SubElement(ln, qn("a:custDash"))
    # Tačke (crtica ≈ 0 sa zaobljenim krajem): PowerPoint crticu ne pravi kraćom od debljine
    # linije, pa bi zaobljena tačka bila kapsula 2:1. Kvadratna tačka iste veličine, ista perioda.
    dots = all(on <= 0.25 * w for on in nums[0::2])
    for on, off in zip(nums[0::2], nums[1::2]):
        ds = etree.SubElement(cust, qn("a:ds"))
        if dots:
            ds.set("d", "100000")
            ds.set("sp", str(max(1, int(round((on + off) / w * 100000)) - 100000)))
        else:
            ds.set("d", str(max(1, int(round(on / w * 100000)))))
            ds.set("sp", str(max(1, int(round(off / w * 100000)))))
    if dots:
        ln.set("cap", "flat")
        ln.set("kfDots", "1")                        # pozivalac ne sme da vrati zaobljen kraj
    # redosled u a:ln: popuna, pa crtice, pa spoj i vrhovi strelica
    ln.remove(cust)
    fill = None
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        fill = ln.find(qn(tag))
        if fill is not None:
            break
    if fill is not None:
        fill.addnext(cust)
    else:
        ln.insert(0, cust)
    return True


def _RGB(hex6):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(hex6)


def _R(b):
    import pymupdf
    return pymupdf.Rect(b)


_NUMBER = re.compile(r"^[-+(]?[\d.,\s\u00a0]*\d[\d.,]*\)?\s*%?$")


def _rgb(c) -> str:
    if c is None:
        return "000000"
    if len(c) == 1:
        c = (c[0], c[0], c[0])
    elif len(c) == 4:  # CMYK
        k = c[3]
        c = ((1 - c[0]) * (1 - k), (1 - c[1]) * (1 - k), (1 - c[2]) * (1 - k))
    return "".join("%02X" % max(0, min(255, int(round(v * 255)))) for v in c[:3])


def _set_av(geom, adj):
    from pptx.oxml.ns import qn

    av = geom.find(qn("a:avLst"))
    if av is None:
        av = geom.makeelement(qn("a:avLst"), {})
        geom.append(av)
    for gd in list(av):
        av.remove(gd)
    for name, val in adj.items():
        av.append(av.makeelement(qn("a:gd"), {"name": name, "fmla": f"val {int(val)}"}))


def _set_preset(sp, m):
    """Pravougaonik iz add_shape postaje prepoznat preset (ime, podešavanja, okretanje)."""
    from pptx.oxml.ns import qn

    sp_pr = sp.spPr
    geom = sp_pr.find(qn("a:prstGeom"))
    geom.set("prst", m["prst"])
    _set_av(geom, m["adj"])
    xfrm = sp_pr.find(qn("a:xfrm"))
    if m["flipH"]:
        xfrm.set("flipH", "1")
    if m["flipV"]:
        xfrm.set("flipV", "1")


def _merge_fill_stroke(drawings):
    """Ista putanja nacrtana dva puta (prvo popuna, pa ivica) postaje jedan oblik."""
    out, skip = [], set()
    for i, d in enumerate(drawings):
        if i in skip:
            continue
        e = drawings[i + 1] if i + 1 < len(drawings) else None
        if (e is not None and d.get("type") == "f" and e.get("type") == "s" and e["seqno"] == d["seqno"] + 1
                and len(d["items"]) == len(e["items"]) and _same_items(d["items"], e["items"])):
            m = dict(d)
            m.update(type="fs", color=e.get("color"), width=e.get("width"), stroke_opacity=e.get("stroke_opacity"),
                     lineCap=e.get("lineCap"), dashes=e.get("dashes"), closePath=e.get("closePath") or d.get("closePath"))
            out.append(m)
            skip.add(i + 1)
        else:
            out.append(d)
    return out


def _same_items(a, b):
    for x, y in zip(a, b):
        if x[0] != y[0]:
            return False
        for p, q in zip(x[1:], y[1:]):
            if hasattr(p, "__len__") and hasattr(q, "__len__"):
                if any(abs(u - v) > 0.01 for u, v in zip(p, q)):
                    return False
    return True


def _manual_layout(parent, target, box):
    """c:layout sa ručnim položajem (udeli okvira grafikona) za oblast crtanja ili legendu."""
    from lxml import etree
    from pptx.oxml.ns import qn

    x, y, w, h = (max(0.0, min(1.0, v)) for v in box)
    old = parent.find(qn("c:layout"))
    target_xml = f'<c:layoutTarget val="{target}"/>' if target else ""
    xml = (f'<c:layout xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:manualLayout>{target_xml}'
           f'<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="{x:.5f}"/><c:y val="{y:.5f}"/>'
           f'<c:w val="{w:.5f}"/><c:h val="{h:.5f}"/></c:manualLayout></c:layout>')
    node = etree.fromstring(xml)
    if old is not None:
        old.addprevious(node)
        parent.remove(old)
    elif parent.tag == qn("c:plotArea"):
        parent.insert(0, node)
    else:  # legenda: posle legendPos/legendEntry
        after = [ch for ch in parent if ch.tag in (qn("c:legendPos"), qn("c:legendEntry"))]
        if after:
            after[-1].addnext(node)
        else:
            parent.insert(0, node)


def _chart_area(chart, frame, k):
    """Okvir grafikona: bez podrazumevane tanke ivice, osim ako je PDF ima; uglovi nisu zaobljeni."""
    from lxml import etree
    from pptx.oxml.ns import qn

    space = chart._chartSpace
    if space.find(qn("c:roundedCorners")) is None:
        rc = space.makeelement(qn("c:roundedCorners"), {"val": "0"})
        first = next(ch for ch in space if ch.tag not in (qn("c:date1904"), qn("c:lang")))
        first.addprevious(rc)
    old = space.find(qn("c:spPr"))
    if old is not None:
        space.remove(old)
    fill = '<a:noFill/>'
    line = '<a:ln><a:noFill/></a:ln>'
    if frame is not None:
        if frame.get("fill") is not None and frame.get("type") in ("f", "fs") and frame.get("fill_opacity") != 0:
            fill = f'<a:solidFill><a:srgbClr val="{_rgb(frame["fill"])}"/></a:solidFill>'
        if frame.get("color") is not None and frame.get("type") in ("s", "fs") and frame.get("stroke_opacity") != 0:
            w = max(1270, int((frame.get("width") or 0.75) * k))
            line = f'<a:ln w="{w}"><a:solidFill><a:srgbClr val="{_rgb(frame["color"])}"/></a:solidFill></a:ln>'
    xml = (f'<c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
           f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{fill}{line}</c:spPr>')
    space.find(qn("c:chart")).addnext(etree.fromstring(xml))


def _set_alpha(solid_fill, opacity):
    from pptx.oxml.ns import qn

    if solid_fill is None or opacity is None or opacity >= 0.999:
        return
    clr = solid_fill.find(qn("a:srgbClr"))
    if clr is not None:
        a = clr.makeelement(qn("a:alpha"), {"val": str(int(max(0.0, opacity) * 100000))})
        clr.append(a)


def _finite(r) -> bool:
    return all(abs(v) < 1e7 for v in (r.x0, r.y0, r.x1, r.y1))


def _close_rect(a, b, tol=1.5) -> bool:
    return all(abs(u - v) <= tol for u, v in zip(a, b))


def _inside(r, box, tol):
    return r[0] >= box[0] - tol and r[1] >= box[1] - tol and r[2] <= box[2] + tol and r[3] <= box[3] + tol


def _is_boxy(d) -> bool:
    return all(it[0] in ("re", "l", "qu") for it in d["items"])


def _union(rects):
    import pymupdf
    u = pymupdf.Rect(rects[0])
    for r in rects[1:]:
        u |= pymupdf.Rect(r)
    return u


def _hidden(bbox, hidden) -> bool:
    if not hidden:
        return False
    import pymupdf
    c = pymupdf.Rect(bbox)
    center = pymupdf.Point((c.x0 + c.x1) / 2, (c.y0 + c.y1) / 2)
    return any(center in h for h in hidden)


def _seq_of(rect, text_seq, exact=False) -> int:
    """Redni broj crtanja teksta u oblasti. exact: za jedan red/raspon teksta uzima se zapis
    koji mu najviše odgovara (najveći presek u odnosu na veći od dva okvira), a ne
    najraniji tekst koji ga samo dodiruje (npr. red dokumenta ispod oblika sa tekstom)."""
    best, best_key = None, None
    area = max(rect.get_area(), 1e-6)
    for r, s in text_seq:
        if not r.intersects(rect):
            continue
        if exact:
            cover = (r & rect).get_area() / max(area, r.get_area(), 1e-6)
            key = (-round(cover, 2), s)
        else:
            key = (0, s)
        if best_key is None or key < best_key:
            best, best_key = s, key
    return best if best is not None else 10 ** 9


def _drop_collinear(pts, tol=0.6):
    """Tačke koje leže na pravoj između susednih (i duplikati) se uklanjaju."""
    out = []
    for p in pts:
        if out and abs(p[0] - out[-1][0]) < 0.05 and abs(p[1] - out[-1][1]) < 0.05:
            continue
        out.append(p)
    i = 1
    while 0 < i < len(out) - 1:
        (ax, ay), (bx, by), (cx, cy) = out[i - 1], out[i], out[i + 1]
        cross = (bx - ax) * (cy - ay) - (by - ay) * (cx - ax)
        length = math.hypot(cx - ax, cy - ay) or 1.0
        dot = (bx - ax) * (cx - ax) + (by - ay) * (cy - ay)
        if abs(cross) / length <= tol and 0 <= dot <= length * length:
            del out[i]
        else:
            i += 1
    return out


def _geom_rect(d):
    """Okvir tačaka putanje (bez debljine ivice), ili None."""
    import pymupdf

    xs, ys = [], []
    for it in d["items"]:
        if it[0] == "c":                                   # tačke na krivoj, ne kontrolne tačke
            p0, p1, p2, p3 = it[1:5]
            for k in range(9):
                t = k / 8
                mt = 1 - t
                xs.append(mt ** 3 * p0.x + 3 * mt * mt * t * p1.x + 3 * mt * t * t * p2.x + t ** 3 * p3.x)
                ys.append(mt ** 3 * p0.y + 3 * mt * mt * t * p1.y + 3 * mt * t * t * p2.y + t ** 3 * p3.y)
            continue
        for p in it[1:]:
            if isinstance(p, pymupdf.Rect):
                xs += [p.x0, p.x1]
                ys += [p.y0, p.y1]
            elif isinstance(p, pymupdf.Quad):
                xs += [q.x for q in (p.ul, p.ur, p.ll, p.lr)]
                ys += [q.y for q in (p.ul, p.ur, p.ll, p.lr)]
            elif hasattr(p, "x") and hasattr(p, "y"):
                xs.append(p.x)
                ys.append(p.y)
    if not xs:
        return None
    return pymupdf.Rect(min(xs), min(ys), max(xs), max(ys))


def _intersect_all(rects):
    out = rects[0]
    for r in rects[1:]:
        out = out & r
    return out


def _clip_segment(p, q, r):
    """Duž p–q sečena pravougaonikom r (Liang–Barsky); None kad je cela van."""
    x0, y0, x1, y1 = p[0], p[1], q[0], q[1]
    dx, dy = x1 - x0, y1 - y0
    t0, t1 = 0.0, 1.0
    for pp, qq in ((-dx, x0 - r.x0), (dx, r.x1 - x0), (-dy, y0 - r.y0), (dy, r.y1 - y0)):
        if abs(pp) < 1e-12:
            if qq < 0:
                return None
            continue
        t = qq / pp
        if pp < 0:
            t0 = max(t0, t)
        else:
            t1 = min(t1, t)
        if t0 > t1:
            return None
    return (x0 + t0 * dx, y0 + t0 * dy), (x0 + t1 * dx, y0 + t1 * dy)


def text_blocks(page):
    """Blokovi teksta kao get_text("dict"), ali iz „rawdict“: svaki deo reda dobija i
    "first" — položaj prvog stvarnog slova. PyMuPDF između delova reda ubacuje veštačke
    razmake čiji je položaj kraj prethodnog dela (npr. indeksa), pa "origin" dela koji
    počinje takvim razmakom nije početak njegovog teksta."""
    import pymupdf

    blocks = page.get_text("rawdict", flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)["blocks"]
    for b in blocks:
        for ln in b.get("lines", []):
            for sp in ln["spans"]:
                chars = sp.pop("chars", [])
                sp["text"] = "".join(c["c"] for c in chars)
                real = next((c for c in chars if not c["c"].isspace()), None)
                if real is not None:
                    sp["first"] = tuple(real["origin"])
    return blocks


def _garbled(text: str) -> bool:
    bad = sum(1 for ch in text if ch == "�" or 0xE000 <= ord(ch) <= 0xF8FF)
    return bad > 0.3 * max(1, len(text.strip()))


def _fully_transparent(pix) -> bool:
    if not pix.alpha:
        return False
    samples = pix.samples_mv if hasattr(pix, "samples_mv") else pix.samples
    alpha = bytes(samples[pix.n - 1::pix.n])
    return max(alpha, default=0) < 8


def _path_points(items):
    pts = []
    for it in items:
        kind = it[0]
        if kind == "l":
            pts += [it[1], it[2]]
        elif kind == "c":
            pts += [it[1], it[2], it[3], it[4]]
        elif kind == "re":
            r = it[1]
            pts += [(r.x0, r.y0), (r.x1, r.y1)]
        elif kind == "qu":
            q = it[1]
            pts += [q.ul, q.ur, q.lr, q.ll]
    return [(p[0], p[1]) for p in pts]


def _cust_geom(items, x0, y0, bw, bh, k, close, filled):
    """Putanja iz PDF-a kao PowerPoint custGeom: prave linije i kubne Bezier krive."""
    from lxml import etree
    from pptx.oxml.ns import nsdecls

    def pt(p):
        x = int(round((p[0] - x0) * k))
        y = int(round((p[1] - y0) * k))
        return f'<a:pt x="{min(max(x, 0), bw)}" y="{min(max(y, 0), bh)}"/>'

    parts, cur, start = [], None, None

    def move(p):
        nonlocal cur, start
        if cur is not None and close:
            parts.append("<a:close/>")
        parts.append(f"<a:moveTo>{pt(p)}</a:moveTo>")
        cur = start = p

    def near(a, b):
        return a is not None and abs(a[0] - b[0]) < 0.01 and abs(a[1] - b[1]) < 0.01

    for it in items:
        kind = it[0]
        if kind == "l":
            a, b = (it[1][0], it[1][1]), (it[2][0], it[2][1])
            if not near(cur, a):
                move(a)
            parts.append(f"<a:lnTo>{pt(b)}</a:lnTo>")
            cur = b
        elif kind == "c":
            a = (it[1][0], it[1][1])
            if not near(cur, a):
                move(a)
            parts.append(f"<a:cubicBezTo>{pt(it[2])}{pt(it[3])}{pt(it[4])}</a:cubicBezTo>")
            cur = (it[4][0], it[4][1])
        elif kind in ("re", "qu"):
            if kind == "re":
                r = it[1]
                corners = [(r.x0, r.y0), (r.x1, r.y0), (r.x1, r.y1), (r.x0, r.y1)]
            else:
                q = it[1]
                corners = [q.ul, q.ur, q.lr, q.ll]
            if cur is not None and close:
                parts.append("<a:close/>")
            parts.append(f"<a:moveTo>{pt(corners[0])}</a:moveTo>")
            parts += [f"<a:lnTo>{pt(c)}</a:lnTo>" for c in corners[1:]]
            parts.append("<a:close/>")
            cur = None
    if cur is not None and (close or filled):
        parts.append("<a:close/>")

    fill_attr = "" if filled else ' fill="none"'
    xml = (f"<a:custGeom {nsdecls('a')}><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>"
           f'<a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
           f'<a:path w="{bw}" h="{bh}"{fill_attr}>{"".join(parts)}</a:path></a:pathLst></a:custGeom>')
    return etree.fromstring(xml)


def _dominant_format(spans):
    if not spans:
        return None
    weights = Counter()
    for s in spans:
        weights[(s.get("font", ""), round(s["size"], 1), s.get("flags", 0), s.get("color", 0))] += len(s["text"])
    font, size, flags, color = weights.most_common(1)[0][0]
    return {"font": font, "size": size, "flags": flags, "color": color}


# ---------------------------------------------------------------------- fontovi

_STYLE_WORDS = re.compile(
    r"(bold|italic|oblique|regular|roman|book|medium|semibold|demibold|light|black|heavy|"
    r"condensed|narrow|thin|extralight|ultralight|extrabold|ultrabold)$", re.I)
_RIBBI = {"regular", "bold", "italic", "oblique", "normal", "roman"}
# Vrsta nepoznatog fonta po imenu. MuPDF-ova zastavica „serif“ (4) nije pouzdana: imaju je i
# Aptos i NimbusSans, pa bi svaki nepoznat sans font postao Cambria.
_SERIF_HINT = re.compile(r"serif|times|roman|georgia|garamond|cambria|palatino|bookman|baskerville|bodoni|"
                         r"century|minion|constantia|didot|merriweather|tiro|antiqua|caslon|charter|cheltenham|"
                         r"oldstyle|iowan|hoefler|sabon|plantin|bembo|janson|utopia|lora|playfair|"
                         r"^(sf|ec|cm|lm)(rm|bx|ti|sl|sc|cc|r\d|b\d|bx\d)|lmroman|cmunrm|nimbusrom|termes|pagella|stix", re.I)
_SANS_HINT = re.compile(r"sans|grotesk|gothic|helvet|arial|aptos|calibri|segoe|verdana|tahoma|roboto|lato|"
                        r"inter|frutiger|univers|myriad|futura|gill|franklin|trebuchet|corbel|candara|nimbussan", re.I)

# Standardni PDF fontovi i njihovi Windows parnjaci sa istim širinama slova
_ALIASES = {"helvetica": "Arial", "helv": "Arial", "arial": "Arial", "times": "Times New Roman",
            "timesroman": "Times New Roman", "tiro": "Times New Roman", "courier": "Courier New",
            "cour": "Courier New", "symbol": "Symbol", "zapfdingbats": "Segoe UI Symbol", "zapfdingbatsitc": "Segoe UI Symbol",
            "dingbats": "Segoe UI Symbol",
            "nimbussans": "Arial", "nimbussansl": "Arial", "liberationsans": "Arial", "arimo": "Arial",
            "nimbusroman": "Times New Roman", "nimbusromno9l": "Times New Roman", "liberationserif": "Times New Roman",
            "tinos": "Times New Roman", "nimbusmono": "Courier New", "nimbusmonops": "Courier New",
            "liberationmono": "Courier New", "cousine": "Courier New"}
_FALLBACK = {"serif": ("Cambria", "Georgia", "Times New Roman"), "mono": ("Consolas", "Courier New"),
             "sans": ("Calibri", "Arial", "Segoe UI")}
# Kandidati za font koji nije instaliran: bira se onaj čija je širina najbliža originalu
# (uski „DIN Condensed“ -> Arial Narrow, a ne Calibri sa slovima nagurana jedno na drugo)
_WIDTH_CANDIDATES = {
    "sans": ("Calibri", "Arial", "Segoe UI", "Aptos", "Verdana", "Tahoma", "Trebuchet MS",
             "Century Gothic", "Avenir Next LT Pro", "Aptos Narrow", "Arial Narrow", "Arial Nova Cond",
             "Gill Sans Nova Cond", "Tw Cen MT Condensed", "Franklin Gothic Medium Cond",
             "Franklin Gothic Demi Cond"),
    "serif": ("Cambria", "Georgia", "Times New Roman", "Book Antiqua", "Bodoni MT Condensed"),
    "mono": ("Consolas", "Courier New", "Cascadia Mono", "Lucida Console"),
}
_CONDENSED_HINT = re.compile(r"cond|narrow|compress|compact", re.I)


def _is_bold(name: str, flags: int) -> bool:
    low = name.lower()
    return bool(flags & 16) or "bold" in low or "black" in low or "heavy" in low


def _norm(name: str) -> str:
    return re.sub(r"[\s_-]", "", name).lower()


class _Fonts:
    """Instalirani fontovi (Windows + Office fontovi iz oblaka) i merenje širine teksta.

    Kad PDF koristi font koji nije instaliran, bira se sličan (serif, sans, mono), a
    razmak slova se podešava tako da svaka reč zauzme istu širinu kao u PDF-u."""

    def __init__(self):
        self.families: dict[str, str] = {}
        self.files: dict[tuple[str, bool, bool], str] = {}
        self.chosen: dict[str, str] = {}     # neinstaliran font -> zamena po širini (calibrate)
        self.cloud: set[str] = set()         # porodice samo iz Office oblaka (malim slovima)
        self.faces: dict = {}                # (porodica, bold, italic) -> pdf_fonts.EmbeddedFace
        self.used_faces: set = set()         # ključevi iz faces koji su stvarno upotrebljeni
        self._measure_cache: dict = {}
        self._load_registry()
        self._load_cloud()

    def _add(self, family, bold, italic, path):
        if not family:
            return
        self.families.setdefault(_norm(family), family)
        self.files.setdefault((family.lower(), bold, italic), path)

    def _load_registry(self):
        import os
        import winreg

        windir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                key = winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
            except OSError:
                continue
            i = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, i)
                except OSError:
                    break
                i += 1
                if not value:
                    continue
                path = value if os.path.isabs(value) else os.path.join(windir, value)
                name = re.sub(r"\s*\((TrueType|OpenType|All res)\)\s*$", "", name, flags=re.I)
                first = name.split("&")[0].strip()
                bold = bool(re.search(r"\b(bold|black|heavy|fett)\b", first, re.I))
                italic = bool(re.search(r"\b(italic|oblique|kursiv)\b", first, re.I))
                # Skidaju se samo Bold/Italic/Regular: „Times New Roman“, „Arial Narrow“ i
                # „Segoe UI Light“ su imena porodica. Lokalizovani Office upisuje i nemačka
                # imena stilova („Arial Narrow Fett Kursiv“)
                fam = first
                while True:
                    stripped = re.sub(r"\s+(bold|italic|oblique|regular|fett|kursiv|standard)$", "",
                                      fam, flags=re.I).strip()
                    if stripped == fam:
                        break
                    fam = stripped
                self._add(fam, bold, italic, path)
                for extra in name.split("&")[1:]:
                    self.families.setdefault(_norm(extra.strip()), extra.strip())
            winreg.CloseKey(key)

    def _load_cloud(self):
        """Office fontovi iz oblaka (Aptos…) imaju fajlove sa brojevima, pa ime čitamo iz fajla."""
        import glob
        import os

        from PIL import ImageFont

        root = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "FontCache", "4", "CloudFonts")
        for path in glob.glob(os.path.join(root, "*", "*.tt[fc]")):
            try:
                family, style = ImageFont.truetype(path, 10).getname()
            except Exception:
                continue
            # getname() daje tipografsku porodicu („Aptos“, „Display Bold“); Office i PDF koriste
            # klasičnu („Aptos Display“, podebljan): reči stila van Regular/Bold/Italic idu u ime
            words = (style or "").split()
            extra = [w for w in words if w.lower() not in _RIBBI]
            fam = f"{family} {' '.join(extra)}" if extra else family
            low = [w.lower() for w in words]
            if _norm(fam) not in self.families:
                self.cloud.add(fam.lower())
            self._add(fam, "bold" in low, "italic" in low or "oblique" in low, path)

    def installed(self, pdf_name: str) -> str | None:
        """„ABCDEF+TimesNewRomanPS-BoldMT“ -> „Times New Roman“. Ime se skraćuje korak po
        korak (bez stila, pa bez reči stila), a staje se na prvom instaliranom fontu, pa
        „Aptos Narrow“ i „Aptos Display“ ostaju svoje porodice, a ne „Aptos“. None kad
        font (ni njegov standardni parnjak) nije instaliran."""
        name = pdf_name.split("+", 1)[-1].strip()
        cands = [name]
        for part in re.split(r"[,-]", name)[:1]:
            cands.append(part)
        base = re.sub(r"(PSMT|PS|MT)$", "", cands[-1])
        cands.append(base)
        while True:
            stripped = re.sub(r"[\s_]*" + _STYLE_WORDS.pattern, "", base, flags=re.I).strip()
            if stripped == base or not stripped:
                break
            base = stripped
            cands.append(base)
        for cand in cands:
            key = _norm(cand)
            if key in self.families:
                return self.families[key]
            if key in _ALIASES and _norm(_ALIASES[key]) in self.families:
                return _ALIASES[key]
        return None

    def family(self, pdf_name: str, flags: int, bold: bool | None = None) -> str:
        """Instaliran font iz PDF-a, a ako ga nema, zamena (po širini, vidi calibrate).
        Podebljan i običan tekst mogu dobiti različitu zamenu (nema svaki font Bold)."""
        found = self.installed(pdf_name)
        if found:
            return found
        name = pdf_name.split("+", 1)[-1].strip()
        if bold is None:
            bold = _is_bold(name, flags)
        chosen = self.chosen.get(self._fallback_key(pdf_name) + ("|b" if bold else ""))
        if chosen:
            return chosen
        kind = self._kind(name, flags)
        if kind == "sans" and _CONDENSED_HINT.search(name):
            for cand in ("Arial Narrow", "Aptos Narrow"):
                if _norm(cand) in self.families:
                    return self.families[_norm(cand)]
        for cand in _FALLBACK[kind]:
            if _norm(cand) in self.families:
                return self.families[_norm(cand)]
        return "Arial"

    @staticmethod
    def _kind(name: str, flags: int) -> str:
        if flags & 8 or re.search(r"mono|courier|consol|code|menlo|^(sf|ec|cm|lm)tt|lmmono|inconsolata", name, re.I):
            return "mono"
        if _SANS_HINT.search(name):
            return "sans"
        if _SERIF_HINT.search(name):
            return "serif"
        return "sans"

    @staticmethod
    def _fallback_key(pdf_name: str) -> str:
        """„ABCDEF+DINCondensed-Bold“ -> „dincondensed“: svi stilovi jedne porodice dele zamenu."""
        name = pdf_name.split("+", 1)[-1].strip()
        return _norm(re.split(r"[,-]", name)[0])

    def calibrate(self, doc, max_pages: int = 40, max_samples: int = 400):
        """Za svaki neinstaliran font iz PDF-a izabere instaliran font najsličnije širine.

        Meri se vodoravni tekst sa prvih strana: ukupna širina u PDF-u naspram iste
        reči u kandidatu. Podrazumevani zamenski font ima malu prednost, da se ne bi
        menjao zbog razlike od par procenata."""
        samples: dict[str, list] = {}
        names: dict[str, tuple[str, int]] = {}
        for page in list(doc)[:max_pages]:
            try:
                blocks = page.get_text("dict")["blocks"]
            except Exception:
                continue
            for b in blocks:
                for ln in b.get("lines", []):
                    if abs(ln.get("dir", (1, 0))[1]) > 0.01:
                        continue
                    for s in ln["spans"]:
                        text = s["text"].strip()
                        if len(text) < 3 or s["size"] <= 0:
                            continue
                        if self.installed(s["font"]) or (self.faces and self._has_face(s["font"])):
                            continue
                        flags = s["flags"]
                        low = s["font"].lower()
                        bold = _is_bold(low, flags)
                        italic = bool(flags & 2) or "italic" in low or "oblique" in low
                        key = self._fallback_key(s["font"]) + ("|b" if bold else "")
                        lst = samples.setdefault(key, [])
                        if len(lst) >= max_samples:
                            continue
                        names.setdefault(key, (s["font"], s["flags"]))
                        # širina samo vidljivog dela (bez razmaka na krajevima)
                        width = s["bbox"][2] - s["bbox"][0]
                        lead = len(s["text"]) - len(s["text"].lstrip())
                        trail = len(s["text"]) - len(s["text"].rstrip())
                        if lead or trail:
                            width *= len(text) / max(1, len(s["text"]))
                        lst.append((text, width, s["size"], bold, italic))
        for key, lst in samples.items():
            name, flags = names[key]
            kind = self._kind(name, flags)
            default = self.family(name, flags)      # self.chosen još nema ovaj ključ
            base_key = key.split("|")[0]
            target = sum(w for _, w, _, _, _ in lst)
            if target <= 0:
                continue
            bold_share = sum(1 for *_, bold, _ in lst if bold) / len(lst)
            best, best_err = None, None
            for cand in _WIDTH_CANDIDATES[kind]:
                fam = self.families.get(_norm(cand))
                if not fam:
                    continue
                total = 0.0
                for text, _, size, bold, italic in lst:
                    w = self.width(fam, bold, italic, text, size)
                    if w is None:
                        total = None
                        break
                    total += w
                if not total:
                    continue
                err = abs(math.log(total / target))
                if fam == default:
                    err -= 0.03                  # bez jasnog razloga ostaje uobičajena zamena
                if base_key[:6] == _norm(fam)[:6]:
                    err -= 0.08                  # „AvenirNext“ -> „Avenir Next LT Pro“
                if key.endswith("|b") and fam.lower() in self.cloud and fam.lower() != "aptos":
                    continue                     # PowerPoint ih pri izvozu ne podebljava
                if bold_share and (fam.lower(), True, False) not in self.files:
                    # PowerPoint bi podebljao veštački: deblja i šira slova koja se sudaraju
                    err += 0.10 * bold_share
                if best_err is None or err < best_err:
                    best, best_err = fam, err
            if best:
                self.chosen[key] = best

    def load_embedded(self, doc):
        """Originalni fontovi iz PDF-a (samo oni koji nisu instalirani)."""
        import pdf_fonts

        self.faces = pdf_fonts.collect(doc, skip=lambda n: bool(self.installed(n)))

    def face_for(self, pdf_name: str, text: str):
        """Ugrađeni original za font iz PDF-a, ako postoji i ima sva slova iz teksta."""
        if not self.faces or not pdf_name:
            return None
        import pdf_fonts

        key = pdf_fonts.split_name(pdf_name)
        face = self.faces.get(key)
        if face is None or not face.covers(text):
            return None
        self.used_faces.add(key)
        return face

    def _has_face(self, pdf_name: str) -> bool:
        import pdf_fonts

        return pdf_fonts.split_name(pdf_name) in self.faces

    def width(self, family: str, bold: bool, italic: bool, text: str, size: float) -> float | None:
        """Širina teksta u poenima u datom fontu, ili None ako fajl fonta nije poznat."""
        from PIL import ImageFont

        face = self.faces.get((family, bold, italic)) if self.faces else None
        if face is not None:
            w = face.width(text, size)
            if w is not None:
                return w

        fam = family.lower()
        path = (self.files.get((fam, bold, italic)) or self.files.get((fam, bold, False))
                or self.files.get((fam, False, False)))
        if not path:
            return None
        font = self._measure_cache.get(path)
        if font is None:
            try:
                font = ImageFont.truetype(path, 200)
            except Exception:
                font = False
            self._measure_cache[path] = font
        if not font:
            return None
        return font.getlength(text) * size / 200


# ====================================================================== provera kroz PowerPoint

def refine_positions(path, expect, export_pdf, slide_w_emu) -> int:
    """Izvoz .pptx-a kroz PowerPoint, merenje gde je prvi red svakog text box-a stvarno
    završio i pomeranje okvira za tu razliku. PowerPoint stavlja osnovnu liniju zavisno od
    fonta, proreda i zaokruživanja, pa je merenje pouzdanije od svake formule.
    Vraća broj pomerenih okvira."""
    import os
    import tempfile

    import pymupdf
    from pptx import Presentation

    fd, tmp_pdf = tempfile.mkstemp(suffix=".pdf", prefix="kf_ref_")
    os.close(fd)
    try:
        export_pdf(path, tmp_pdf)
        rendered = pymupdf.open(tmp_pdf)
        prs = Presentation(str(path))
        moved = 0
        by_slide: dict[int, list] = {}
        for e in expect:
            by_slide.setdefault(e["slide"], []).append(e)
        for idx, items in by_slide.items():
            if idx >= len(rendered) or idx >= len(prs.slides):
                continue
            page = rendered[idx]
            k = page.rect.width * EMU / slide_w_emu          # poeni izvoza po poenu slajda
            lines = []
            spans_at = []                                       # (tekst, x, y) svakog dela reda
            for b in page.get_text("rawdict")["blocks"]:
                for ln in b.get("lines", []):
                    if abs(ln["dir"][1]) > 0.01 or not ln["spans"]:
                        continue
                    for sp in ln["spans"]:
                        # početak dela = prvi znak koji nije razmak (PowerPoint razmak spaja sa rečju)
                        chars = [c for c in sp.get("chars", []) if not c["c"].isspace()]
                        if chars:
                            spans_at.append(("".join(c["c"] for c in chars), chars[0]["origin"][0] / k * EMU,
                                             chars[0]["origin"][1] / k * EMU))
                    txt = "".join(c["c"] for sp in ln["spans"] for c in sp.get("chars", []))
                    big = max(ln["spans"], key=lambda sp: sp["size"])
                    lines.append((_norm_text(txt), big["origin"][1] / k * EMU,
                                  ln["spans"][0]["origin"][0] / k * EMU))
            shapes = {sh.shape_id: sh for sh in prs.slides[idx].shapes}
            for e in items:
                sh = shapes.get(e["id"])
                want = _norm_text(e["text"])[:12]
                if sh is None or len(want) < 2:
                    continue
                cands = [ln for ln in lines if ln[0].startswith(want) or (len(ln[0]) >= 2 and want.startswith(ln[0][:12]))]
                dy = 0.0
                if cands:
                    got = min(cands, key=lambda ln: abs(ln[1] - e["base"]) + abs(ln[2] - e["x"]))
                    ddy = got[1] - e["base"]
                    # predaleko: verovatno drugi red sa istim tekstom
                    if abs(ddy) <= 0.6 * e["size"] and abs(got[2] - e["x"]) <= 2 * e["size"]:
                        dy = ddy
                if abs(dy) >= 0.05 * EMU:
                    sh.top = int(round(sh.top - dy))
                    moved += 1
                done: dict[int, float] = {}                   # pasus -> već ispravljen pomak
                for g in e.get("gaps") or []:
                    _fix_gap(sh, g, spans_at, dy, e["size"], done)
        prs.save(str(path))
        rendered.close()
        return moved
    finally:
        try:
            os.remove(tmp_pdf)
        except OSError:
            pass


def _fix_gap(sh, g, spans_at, dy, size, done):
    """Svaki deo reda mora da počne tačno gde i u PDF-u. Znakovi iz zamenskih fontova
    (strelica iz Segoe UI Symbol, Σ, …) u PowerPoint-u su često drugačije širine nego po
    merenju fonta, pa se širina prethodnog dela (razmak slova) ispravi za izmerenu razliku.
    `done` pamti koliko je pomaka u pasusu već ispravljeno ranijim granicama."""
    want = _norm_text(g["text"])[:10]
    if len(want) < 1:
        return
    y = g["y"] + dy                                    # pre pomeranja okvira
    cands = [sp for sp in spans_at if sp[0] and (sp[0].startswith(want) or want.startswith(sp[0][:10]))
             and abs(sp[2] - y) < 0.6 * size]
    if not cands:
        return
    got = min(cands, key=lambda sp: abs(sp[1] - g["x"]))
    dx = got[1] - g["x"]
    if abs(dx) > 3 * size:
        return
    delta = dx - done.get(g["para"], 0.0)
    done[g["para"]] = dx
    if abs(delta) < 0.05 * EMU:
        return
    try:
        run = sh.text_frame.paragraphs[g["para"]].runs[g["run"]]
    except IndexError:
        return
    old = int(run.font._rPr.get("spc") or 0)
    k_spc = SUBSCRIPT_SCALE if run.font._rPr.get("baseline") else 1.0   # indeks: PowerPoint primeni 2/3
    run.font._rPr.set("spc", str(int(round(old - delta / EMU * 100 / g.get("n", 1) * k_spc))))


def _norm_text(t: str) -> str:
    return re.sub(r"\s+", "", t)
