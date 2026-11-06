"""Word iz skena po strukturi strane (doc_structure + OCR): tekući dokument umesto okvira.

    scan_docx.build(pdf, pages, out)   # pdf: PDF posle OCR-a, pages: ocr.STRUCT[...] (poeni)

* naslov / podnaslov -> stilovi „Heading 1/2“ (vidljivi u navigaciji), veličina i boja sa skena;
* pasus -> redovi spojeni u pasus (rastavljene reči na kraju reda se spajaju), poravnanje i
  uvlačenje sa skena, podebljano/kurziv po reči;
* tabela -> prava Word tabela (spojene ćelije, širine kolona; ivice samo ako ih je bilo);
* formula -> prava Word jednačina (LaTeX -> MathML -> OMML preko Office-ovog MML2OMML.XSL),
  sa brojem formule desno; bez modela formula ili bez XSL-a: slika formule;
* slika / grafikon -> isečak strane; broj strane se izostavlja (Word ima svoje brojeve).
"""

from __future__ import annotations

import io
import os
import re
from pathlib import Path

FONT = "Calibri"
TEXT_KINDS = ("text", "caption", "header", "footer")
_XSL = None


# ---------------------------------------------------------------------- jednačine

def _xsl_path() -> Path | None:
    roots = [os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("ProgramFiles(x86)", "")]
    for root in filter(None, roots):
        for rel in (r"Microsoft Office\root\Office16", r"Microsoft Office\Office16", r"Microsoft Office\root\Office15"):
            p = Path(root) / rel / "MML2OMML.XSL"
            if p.is_file():
                return p
    return None


def omml(latex: str):
    """LaTeX -> <m:oMath> element (lxml) ili None ako pretvaranje ne uspe."""
    global _XSL
    try:
        from latex2mathml.converter import convert
        from lxml import etree

        if _XSL is None:
            p = _xsl_path()
            _XSL = etree.XSLT(etree.parse(str(p))) if p else False
        if not _XSL:
            return None
        mml = convert(latex)
        out = _XSL(etree.fromstring(mml.encode("utf-8")))
        root = out.getroot()
        return root if root is not None and root.tag.endswith("oMath") else None
    except Exception:
        return None


# ---------------------------------------------------------------------- dokument

def build(pdf, pages: dict, out, progress=None) -> Path:
    import docx
    import pymupdf
    from docx.enum.section import WD_SECTION
    from docx.shared import Pt

    out = Path(out)
    doc = docx.Document()
    _base_styles(doc)
    src = pymupdf.open(str(pdf))
    first = True
    numbers = sorted(pages)
    for n, pno in enumerate(numbers):
        page = pages[pno]
        w, h = page["size"]
        blocks = [b for b in page["blocks"] if b["kind"] not in ("page_number", "absorbed", "formula_number")]
        margins = _margins(blocks, w, h)
        if first:
            sec = doc.sections[0]
        else:
            sec = doc.add_section(WD_SECTION.NEW_PAGE)
        sec.page_width, sec.page_height = Pt(w), Pt(h)
        sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = (Pt(v) for v in margins)
        if first and doc.paragraphs and not doc.paragraphs[0].text:
            pass
        first = False
        prev_bottom = margins[1]
        body = _body_size(blocks)
        for b in sorted(blocks, key=lambda b: b["order"]):
            gap = max(0.0, b["bbox"][1] - prev_bottom)
            kind = b["kind"]
            if kind in ("title", "heading"):
                _heading(doc, b, w, margins, gap)
            elif kind == "table" and b.get("table"):
                _table(doc, b, margins, gap)
            elif kind == "formula":
                _formula(doc, b, src[pno], w, margins, gap)
            elif kind == "figure":
                _picture(doc, src[pno], b, w, margins, gap)
            else:
                _paragraphs(doc, b, w, margins, gap, body)
            prev_bottom = b["bbox"][3]
        if progress:
            progress(n + 1, len(numbers))
    _drop_empty_first(doc)
    doc.save(str(out))
    return out


def _base_styles(doc) -> None:
    from docx.shared import Pt

    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(11)
    pf = st.paragraph_format
    pf.space_before, pf.space_after = Pt(0), Pt(0)
    pf.line_spacing = 1.0


def _drop_empty_first(doc) -> None:
    body = doc.element.body
    first = body[0] if len(body) else None
    if first is not None and first.tag.endswith("}p") and not "".join(first.itertext()).strip() \
            and not first.xpath(".//w:drawing|.//m:oMath"):
        body.remove(first)


def _margins(blocks, w, h) -> tuple[float, float, float, float]:
    """(levo, gore, desno, dole) iz položaja sadržaja, u razumnim granicama."""
    if not blocks:
        return 72.0, 72.0, 72.0, 72.0
    x0 = min(b["bbox"][0] for b in blocks)
    y0 = min(b["bbox"][1] for b in blocks)
    x1 = max(b["bbox"][2] for b in blocks)
    y1 = max(b["bbox"][3] for b in blocks)
    clamp = lambda v: max(18.0, min(108.0, v))  # noqa: E731
    left, right = clamp(x0 - 2), clamp(w - x1 - 2)
    return left, clamp(y0 - 4), right, clamp(h - y1 - 4)


def _space(p, gap, size) -> None:
    from docx.shared import Pt

    p.paragraph_format.space_before = Pt(round(min(gap, 3 * size) * 2) / 2) if gap > 0.3 * size else Pt(0)


def _align(p, b, w, margins, lines=None) -> None:
    """Centrirano kad je blok na sredini, obostrano kad redovi pune širinu, inače levo."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    x0, _, x1, _ = b["bbox"]
    left, right = margins[0], w - margins[2]
    mid, width = (x0 + x1) / 2, right - left
    if abs(mid - (left + right) / 2) < 0.04 * width and (x1 - x0) < 0.8 * width and x0 - left > 0.08 * width:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return
    if lines and len(lines) >= 3:
        ends = [max(wd["b"][2] for wd in ln["words"]) for ln in lines[:-1]]
        if ends and max(ends) - min(ends) < 0.03 * width and min(ends) > right - 0.15 * width:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    indent = x0 - left
    if indent > 6:
        p.paragraph_format.left_indent = Pt(round(indent))


def _size(lines, default=11.0) -> float:
    sizes = sorted(ln["size"] for ln in lines if ln.get("size"))
    return sizes[len(sizes) // 2] if sizes else default


def _runs(p, words, size, base_bold=False) -> None:
    """Reči u run-ove: susedne reči istog stila idu zajedno."""
    from docx.shared import Pt, RGBColor

    groups = []
    for i, wd in enumerate(words):
        key = (wd.get("bold", False) or base_bold, wd.get("italic", False), _rgb(wd.get("color")))
        text = wd["t"] + (" " if i < len(words) - 1 else "")
        if groups and groups[-1][0] == key:
            groups[-1][1].append(text)
        else:
            groups.append((key, [text]))
    for (bold, italic, color), parts in groups:
        r = p.add_run("".join(parts))
        r.bold = bold or None
        r.italic = italic or None
        r.font.size = Pt(size)
        if color and color != (0, 0, 0):
            r.font.color.rgb = RGBColor(*color)


def _rgb(c):
    if not c:
        return None
    vals = tuple(int(round(v * 255)) if isinstance(v, float) and v <= 1 else int(v) for v in c)
    return (0, 0, 0) if max(vals) < 60 else vals          # skoro crno je crno (šum skenera)


_BULLET = re.compile(r"^([•▪◦‣∙·\-–—*]|\d{1,3}[.)]|[a-zA-Z][.)]|[ivxIVX]{1,4}[.)])$")


def _split_paragraphs(lines, b) -> list[list[dict]]:
    """Redovi bloka u pasuse: novi pasus kod nabrajanja ili kad je prethodni red kratak i
    završava rečenicu, ili kod uvučenog prvog reda."""
    if not lines:
        return []
    x0, _, x1, _ = b["bbox"]
    width = max(1.0, x1 - x0)
    paras, cur = [], []
    for ln in lines:
        words = ln["words"]
        first = words[0]["t"]
        start = words[0]["b"][0]
        if cur:
            prev = cur[-1]["words"]
            prev_end = prev[-1]["b"][2]
            short = prev_end < x1 - 0.12 * width and prev[-1]["t"][-1:] in ".:!?;)"
            indented = start - x0 > 0.03 * width and len(lines) > 2
            if _BULLET.match(first) or short or indented:
                paras.append(cur)
                cur = []
        cur.append(ln)
    if cur:
        paras.append(cur)
    return paras


def _join(lines) -> list[dict]:
    """Reči pasusa; reč rastavljena crticom na kraju reda se spaja sa nastavkom."""
    out: list[dict] = []
    for ln in lines:
        for i, wd in enumerate(ln["words"]):
            if i == 0 and out and out[-1]["t"].endswith("-") and len(out[-1]["t"]) > 2 \
                    and wd["t"][:1].islower():
                joined = dict(out[-1])
                joined["t"] = out[-1]["t"][:-1] + wd["t"]
                out[-1] = joined
                continue
            out.append(wd)
    return out


def _body_size(blocks) -> float | None:
    """Veličina glavnog teksta strane: medijana redova pasusa."""
    sizes = sorted(ln["size"] for b in blocks if b["kind"] in TEXT_KINDS for ln in b.get("lines") or []
                   if ln.get("size"))
    return sizes[len(sizes) // 2] if sizes else None


def _paragraphs(doc, b, w, margins, gap, body=None) -> None:
    lines = b.get("lines") or []
    if not lines:
        return
    size = _size(lines)
    if body and abs(size - body) <= 0.15 * body:
        size = body                         # procena po bloku je šum ±1 pt: pasusi su iste veličine
    size = round(size * 2) / 2
    for i, para in enumerate(_split_paragraphs(lines, b)):
        words = _join(para)
        bullet = words and words[0]["t"] in ("•", "▪", "◦", "‣", "∙", "·", "-", "–", "—", "*") and len(words) > 1
        p = doc.add_paragraph(style="List Bullet" if bullet else None)
        _space(p, gap if i == 0 else 0.4 * size, size)
        if bullet:
            words = words[1:]
        else:
            _align(p, b, w, margins, para)
        _runs(p, words, size)
        if b["kind"] == "caption":
            for r in p.runs:
                r.italic = r.italic if r.italic is not None else None


def _heading(doc, b, w, margins, gap) -> None:
    from docx.shared import RGBColor

    lines = b.get("lines") or []
    if not lines:
        return
    level = 1 if b["kind"] == "title" else 2
    p = doc.add_paragraph(style=f"Heading {level}")
    size = round(_size(lines) * 2) / 2
    _space(p, gap, size)
    p.paragraph_format.space_after = None
    _align(p, b, w, margins)
    words = _join(lines)
    bold = sum(1 for wd in words if wd.get("bold")) >= 0.5 * len(words)
    _runs(p, words, size, base_bold=bold)
    for r in p.runs:
        r.font.name = FONT
        if r.font.color.rgb is None:
            r.font.color.rgb = RGBColor(0, 0, 0)
        if not bold:
            r.bold = False


def _table(doc, b, margins, gap) -> None:
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt

    t = b["table"]
    rows, cols = t["rows"], t["cols"]
    nr, nc = len(rows) - 1, len(cols) - 1
    if gap > 4:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.line_spacing = Pt(max(1, min(gap, 18)) * 0.8)
    table = doc.add_table(rows=nr, cols=nc)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    if t.get("wired"):
        table.style = doc.styles["Table Grid"]
        _borders(table, t)
    for k in range(nc):
        width = Pt(max(12, cols[k + 1] - cols[k]))
        for cell in table.columns[k].cells:
            cell.width = width
    indent = cols[0] - margins[0]
    if abs(indent) > 2:
        tblPr = table._tbl.tblPr
        ind = OxmlElement("w:tblInd")
        ind.set(qn("w:w"), str(int(round(indent * 20))))
        ind.set(qn("w:type"), "dxa")
        tblPr.append(ind)
    tsize = round(_size([ln for c in t["cells"] for ln in c[4]]) * 2) / 2   # cela tabela: ista veličina
    for c in t["cells"]:
        r, k, rs, cs, lines = c
        cell = table.cell(r, k)
        if rs > 1 or cs > 1:
            cell = cell.merge(table.cell(min(nr - 1, r + rs - 1), min(nc - 1, k + cs - 1)))
        p = cell.paragraphs[0]
        words = [wd for ln in lines for wd in ln["words"]]
        if words:
            _runs(p, words, tsize)
            if _numeric(" ".join(wd["t"] for wd in words)) and _right_aligned(words, cols[k], cols[k + cs]):
                from docx.enum.text import WD_ALIGN_PARAGRAPH

                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for i in range(nr):
        h = rows[i + 1] - rows[i]
        tr = table.rows[i]
        tr.height = Pt(max(8, h))
        from docx.enum.table import WD_ROW_HEIGHT_RULE

        tr.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    after = doc.add_paragraph()
    after.paragraph_format.space_before = Pt(0)


def _borders(table, t) -> None:
    """Debljina ivica sa skena (Word: osmine poena, 2–24)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    sz = str(max(2, min(24, int(round(t.get("line_width", 0.75) * 8)))))
    color = _rgb(t.get("line_color")) or (0, 0, 0)
    hexcolor = "%02X%02X%02X" % color
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), hexcolor)
        borders.append(el)
    tblPr.append(borders)


def _numeric(s: str) -> bool:
    return bool(re.fullmatch(r"[\s\d.,%+\-−–()€$RSDdin]*\d[\s\d.,%+\-−–()€$RSDdin]*", s))


def _right_aligned(words, c0, c1) -> bool:
    left = min(wd["b"][0] for wd in words) - c0
    right = c1 - max(wd["b"][2] for wd in words)
    return right < left * 0.6


def _formula(doc, b, page, w, margins, gap) -> None:
    from lxml import etree

    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    el = omml(b["latex"]) if b.get("latex") else None
    if el is None:
        _picture(doc, page, b, w, margins, gap)
        return
    p = doc.add_paragraph()
    _space(p, gap, 11)

    para = etree.SubElement(p._p, qn("m:oMathPara"))
    if b.get("number"):
        # numerisana jednačina kao u Wordu („…#(1)“): eqArr sa brojem, jednačina centrirana, broj desno
        math = etree.SubElement(para, qn("m:oMath"))
        arr = etree.SubElement(math, qn("m:eqArr"))
        pr = etree.SubElement(arr, qn("m:eqArrPr"))
        etree.SubElement(pr, qn("m:maxDist")).set(qn("m:val"), "1")
        e = etree.SubElement(arr, qn("m:e"))
        for child in list(el):
            e.append(child)
        e.append(_math_run("#"))
        num = b["number"].strip()
        inner = re.fullmatch(r"\((.+)\)", num)
        if inner:
            d = etree.SubElement(e, qn("m:d"))
            etree.SubElement(d, qn("m:e")).append(_math_run(inner.group(1)))
        else:
            e.append(_math_run(num))
    else:
        para.append(el)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _math_run(text: str):
    from lxml import etree

    from docx.oxml.ns import qn

    r = etree.Element(qn("m:r"))
    etree.SubElement(r, qn("m:t")).text = text
    return r


def _picture(doc, page, b, w, margins, gap) -> None:
    import pymupdf
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    x0, y0, x1, y1 = b["bbox"]
    rect = pymupdf.Rect(x0, y0, x1, y1) & page.rect
    if rect.is_empty or rect.width < 2 or rect.height < 2:
        return
    pix = page.get_pixmap(clip=rect, dpi=200)
    buf = io.BytesIO(pix.tobytes("png"))
    p = doc.add_paragraph()
    _space(p, gap, 11)
    avail = w - margins[0] - margins[2]
    p.add_run().add_picture(buf, width=Pt(min(rect.width, avail)))
    left = margins[0]
    mid = (x0 + x1) / 2
    if abs(mid - (left + w - margins[2]) / 2) < 0.06 * avail:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif x0 - left > 6:
        p.paragraph_format.left_indent = Pt(round(x0 - left))
