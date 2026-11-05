"""PDF -> PowerPoint u kome se sve može uređivati.

Svaka strana PDF-a postaje slajd, a na slajdu su pravi PowerPoint elementi:
  * tekst  -> text box-ovi (font, veličina, boja, podebljano/kurziv, poravnanje)
  * vektorski oblici, linije, strelice -> oblici (prave linije i Bezier krive)
  * tabele -> prave PowerPoint tabele (boje ćelija, ivice, spojene ćelije)
  * slike i prelivi boja -> slike na tačnom mestu (sa providnošću)

Elementi se dodaju istim redom kojim ih PDF crta, pa ostaje i ko je ispred koga.
"""

from __future__ import annotations

import io
import math
import re
import statistics
from collections import Counter

EMU = 12700                 # EMU u jednom tipografskom poenu
MAX_PATHS = 2500            # preko ovoga je strana „mapa/grafika“: vektori idu kao jedna slika
CROP_DPI = 220
MAX_CROP_PIXELS = 12_000_000
NO_STYLE_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # „No Style, No Grid“
BASELINE = 0.765            # gde PowerPoint stavlja osnovnu liniju u redu sa tačnim proredom (izmereno)


def convert(src, dst, progress=None):
    import pymupdf
    from pptx import Presentation
    from pptx.util import Emu

    doc = pymupdf.open(str(src))
    if doc.needs_pass:
        raise RuntimeError("PDF je zaštićen lozinkom.")
    if len(doc) == 0:
        raise RuntimeError("PDF nema nijednu stranu.")

    prs = Presentation()
    # PowerPoint ima jednu veličinu slajda: uzmi najčešću veličinu strane, ostale se uklapaju
    sizes = Counter((round(p.rect.width), round(p.rect.height)) for p in doc)
    w0, h0 = sizes.most_common(1)[0][0]
    slide_w = max(914400, min(int(w0 * EMU), 51206400))   # PowerPoint: 1 do 56 inča
    slide_h = max(914400, min(int(h0 * EMU), 51206400))
    prs.slide_width, prs.slide_height = Emu(slide_w), Emu(slide_h)
    blank = prs.slide_layouts[6]
    fonts = _Fonts()

    for i, page in enumerate(doc):
        slide = prs.slides.add_slide(blank)
        scale = min(slide_w / (page.rect.width * EMU), slide_h / (page.rect.height * EMU))
        off_x = (slide_w - page.rect.width * EMU * scale) / 2
        off_y = (slide_h - page.rect.height * EMU * scale) / 2
        _PageBuilder(doc, page, slide, scale, off_x, off_y, fonts).build()
        if progress:
            progress(i + 1, len(doc))
    prs.save(str(dst))


# ====================================================================== strana

class _PageBuilder:
    def __init__(self, doc, page, slide, scale, off_x, off_y, fonts):
        self.doc, self.page, self.slide = doc, page, slide
        self.k = scale * EMU
        self.ox, self.oy = off_x, off_y
        self.fonts = fonts
        self._clean = None

    # --- koordinate (PDF poeni -> EMU na slajdu)
    def X(self, v): return int(round(self.ox + v * self.k))
    def Y(self, v): return int(round(self.oy + v * self.k))
    def L(self, v): return max(1, int(round(v * self.k)))

    def build(self):
        import pymupdf

        page = self.page
        prect = page.rect
        log = page.get_bboxlog()
        drawings = page.get_drawings()
        trace = page.get_texttrace()
        blocks = page.get_text("dict", flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)["blocks"]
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

        dense = len(drawings) > MAX_PATHS
        tables = [] if dense else self._find_tables()
        used_drawings: set[int] = set()
        used_spans: set[int] = set()

        if dense:
            # Mapa, tehnički crtež ili grafikon sa hiljadama linija: vektori i slike kao
            # jedna slika u pozadini, tekst iznad ostaje izmenjiv.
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

            for idx, d in enumerate(drawings):
                if id(d) in used_drawings:
                    continue
                if idx == 0 and self._is_background(d):
                    continue
                add(d["seqno"], lambda d=d: self._path(d))

            for seq, (kind, r) in enumerate(log):
                if kind == "fill-image":
                    r = pymupdf.Rect(r) & prect
                    if r.width > 0.5 and r.height > 0.5:
                        add(seq, lambda r=r, seq=seq: self._picture(r, self._image_layer(), seq))
                elif kind == "fill-shade":
                    # Preliv boja: često je „beskonačan“ i ograničen tek okvirom za isecanje.
                    # Briše se zajedno sa vektorima, pa se seče sa kopije koja čuva vektore.
                    r = pymupdf.Rect(r)
                    if not _finite(r):
                        r = self._shade_clip(seq, log)
                    r &= prect
                    if r.width > 0.5 and r.height > 0.5:
                        add(seq, lambda r=r, seq=seq: self._picture(r, self._text_free(), seq))

        for group in self._text_groups(blocks, used_spans, hidden):
            seq = min(_seq_of(pymupdf.Rect(s["bbox"]), text_seq) for ln in group["lines"] for s in ln["spans"])
            add(seq, lambda g=group: self._text(g))

        for _, _, fn in sorted(elements, key=lambda e: (e[0], e[1])):
            try:
                fn()
            except Exception:
                pass  # jedan neobičan element ne sme da obori ceo slajd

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
                graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED if remove_vectors
                else pymupdf.PDF_REDACT_LINE_ART_NONE,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE,
            )
            cache[remove_vectors] = (tmp, p)
            self._clean = cache
        return cache[remove_vectors][1]

    def _picture(self, rect, src_page, seq, alpha=True, dpi=CROP_DPI):
        area_in2 = (rect.width / 72) * (rect.height / 72)
        if area_in2 <= 0:
            return
        dpi = int(min(dpi, math.sqrt(MAX_CROP_PIXELS / area_in2)))
        pix = src_page.get_pixmap(clip=rect, dpi=max(dpi, 30), alpha=alpha)
        if alpha and _fully_transparent(pix):
            return
        stream = io.BytesIO(pix.tobytes("png"))
        self.slide.shapes.add_picture(stream, self.X(rect.x0), self.Y(rect.y0), self.L(rect.width), self.L(rect.height))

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
        bw, bh = self.L(x1 - x0), self.L(y1 - y0)

        shp = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(self.X(x0)), Emu(self.Y(y0)), Emu(bw), Emu(bh))
        sp = shp._element
        style = sp.find(qn("p:style"))
        if style is not None:
            sp.remove(style)  # bez teme: boje i ivice dolaze samo iz PDF-a

        simple_rect = len(items) == 1 and items[0][0] == "re"
        if not simple_rect:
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
            dashes = (d.get("dashes") or "").strip()
            if dashes and not dashes.startswith("[]"):
                from pptx.enum.dml import MSO_LINE
                shp.line.dash_style = MSO_LINE.DASH
            cap = d.get("lineCap")
            cap = cap[0] if isinstance(cap, (tuple, list)) else cap
            if cap in (1, 2):
                ln.set("cap", "rnd" if cap == 1 else "sq")
        else:
            shp.line.fill.background()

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
            rows = [[tuple(c) if c else None for c in r.cells] for r in t.rows]
            result.append({"bbox": _R(t.bbox), "rows": rows, "data": data,
                           "row_bbox": [_R(r.bbox) for r in t.rows]})
        return result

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
                    elif right_gap < left_gap - 4:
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

    def _text(self, group):
        from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
        from pptx.util import Emu, Pt

        lines = group["lines"]
        if group["rotated"]:
            return self._rotated_text(lines[0])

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

        tb = self.slide.shapes.add_textbox(Emu(self.X(left)), Emu(self.Y(top)),
                                           Emu(self.L(width)), Emu(self.L(spacing * n)))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP
        pp_align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        for i, ln in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = pp_align
            p.line_spacing = Pt(spacing * self.k / EMU)
            p.space_before = p.space_after = Pt(0)
            self._runs(p, ln["spans"])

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
        self._runs(p, ln["spans"])

    def _runs(self, p, spans):
        for s in spans:
            run = p.add_run()
            run.text = s["text"]
            family, size, bold, italic = self._apply_font(run.font, s)
            # Razmak slova tako da reč zauzme tačno onoliko mesta koliko u PDF-u;
            # inače bi se zamenski font „razvukao“ ili „skupio“ i pomerio ostatak reda.
            text = s["text"]
            target = (s["bbox"][2] - s["bbox"][0]) * self.k / EMU
            actual = self.fonts.width(family, bold, italic, text, size)
            if actual and len(text) > 1 and target > 0:
                spc = (target - actual) / len(text)
                spc = max(-0.25 * size, min(0.5 * size, spc))
                if abs(spc) >= 0.01:
                    run.font._rPr.set("spc", str(int(round(spc * 100))))

    def _apply_font(self, font, s):
        from pptx.util import Pt

        name = s.get("font", "")
        flags = s.get("flags", 0)
        low = name.lower()
        family = self.fonts.family(name, flags)
        size = max(1.0, round(s["size"] * self.k / EMU * 2) / 2)
        bold = bool(flags & 16) or "bold" in low or "black" in low or "heavy" in low
        italic = bool(flags & 2) or "italic" in low or "oblique" in low
        font.name = family
        font.size = Pt(size)
        font.bold, font.italic = bold, italic
        font.color.rgb = _RGB("%06X" % (s.get("color", 0) & 0xFFFFFF))
        return family, size, bold, italic


# ====================================================================== pomoćne

def _RGB(hex6):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(hex6)


def _R(b):
    import pymupdf
    return pymupdf.Rect(b)


def _rgb(c) -> str:
    if c is None:
        return "000000"
    if len(c) == 1:
        c = (c[0], c[0], c[0])
    elif len(c) == 4:  # CMYK
        k = c[3]
        c = ((1 - c[0]) * (1 - k), (1 - c[1]) * (1 - k), (1 - c[2]) * (1 - k))
    return "".join("%02X" % max(0, min(255, int(round(v * 255)))) for v in c[:3])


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


def _seq_of(rect, text_seq) -> int:
    best = None
    for r, s in text_seq:
        if r.intersects(rect) and (best is None or s < best):
            best = s
    return best if best is not None else 10 ** 9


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

# Standardni PDF fontovi i njihovi Windows parnjaci sa istim širinama slova
_ALIASES = {"helvetica": "Arial", "helv": "Arial", "arial": "Arial", "times": "Times New Roman",
            "timesroman": "Times New Roman", "tiro": "Times New Roman", "courier": "Courier New",
            "cour": "Courier New", "symbol": "Symbol", "zapfdingbats": "Wingdings"}
_FALLBACK = {"serif": ("Cambria", "Georgia", "Times New Roman"), "mono": ("Consolas", "Courier New"),
             "sans": ("Calibri", "Arial", "Segoe UI")}


def _norm(name: str) -> str:
    return re.sub(r"[\s_-]", "", name).lower()


class _Fonts:
    """Instalirani fontovi (Windows + Office fontovi iz oblaka) i merenje širine teksta.

    Kad PDF koristi font koji nije instaliran, bira se sličan (serif, sans, mono), a
    razmak slova se podešava tako da svaka reč zauzme istu širinu kao u PDF-u."""

    def __init__(self):
        self.families: dict[str, str] = {}
        self.files: dict[tuple[str, bool, bool], str] = {}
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
                bold = bool(re.search(r"\b(bold|black|heavy)\b", first, re.I))
                italic = bool(re.search(r"\b(italic|oblique)\b", first, re.I))
                fam = first
                while True:
                    stripped = re.sub(r"\s+" + _STYLE_WORDS.pattern, "", fam, flags=re.I).strip()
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
            self._add(family, "Bold" in style or "Black" in style, "Italic" in style, path)

    def family(self, pdf_name: str, flags: int) -> str:
        """„ABCDEF+TimesNewRomanPS-BoldMT“ -> „Times New Roman“."""
        name = pdf_name.split("+", 1)[-1]
        base = re.split(r"[,-]", name)[0]
        base = re.sub(r"(PSMT|PS|MT)$", "", base)
        while True:
            stripped = _STYLE_WORDS.sub("", base)
            if stripped == base or not stripped:
                break
            base = stripped
        key = _norm(base)
        if key in self.families:
            return self.families[key]
        if key in _ALIASES and _norm(_ALIASES[key]) in self.families:
            return _ALIASES[key]
        kind = "mono" if flags & 8 else "serif" if flags & 4 else "sans"
        for cand in _FALLBACK[kind]:
            if _norm(cand) in self.families:
                return self.families[_norm(cand)]
        return "Arial"

    def width(self, family: str, bold: bool, italic: bool, text: str, size: float) -> float | None:
        """Širina teksta u poenima u datom fontu, ili None ako fajl fonta nije poznat."""
        from PIL import ImageFont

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
