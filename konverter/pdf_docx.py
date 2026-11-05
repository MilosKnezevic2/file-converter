"""PDF -> Word u režimu „Verni izgled“ (sopstveni konverter, bez Word-ovog PDF Reflow-a).

Svaka strana PDF-a postaje strana Word dokumenta iste veličine:
  * u pozadini je tačna slika strane BEZ teksta (oblici, slike, linije, prelivi),
  * sav tekst je izmenjiv, u okvirima (w:framePr) na tačnim pozicijama, u originalnim
    fontovima iz PDF-a (ugrađenim u .docx, word_fonts),
  * posle pravljenja Word iscrta dokument, izmeri se gde je svaki red stvarno završio,
    pa se okviri i razmaci pomere tačno na mesto iz PDF-a (kao pdf_pptx.refine_positions).

Za obične dokumente koje korisnik dalje piše bolji je „Tok teksta“ (Word Reflow +
word_fonts), jer daje pasuse koji teku; ovaj režim je za slajdove i složen izgled.
"""

from __future__ import annotations

import io
import os
import re
import shutil
import tempfile
import zipfile
from xml.sax.saxutils import escape

import pdf_pptx
from i18n import t
from pdf_pptx import MAX_TIGHTEN, _garbled, _hidden, _norm_text

WORD_MAX_PT = 22 * 72 - 4
EDGE_RATIO = 0.78          # približno gde Word stavlja osnovnu liniju u redu sa tačnim proredom
BG_PIXELS = 8_000_000
JPEG_QUALITY = 90

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')


def tw(pt: float) -> int:
    """Poeni -> twip (1/20 poena)."""
    return int(round(pt * 20))


# ---------------------------------------------------------------------- automatski izbor

def looks_like_slides(src) -> bool:
    """PDF iz PowerPoint-a/Keynote-a: vodoravne strane i krupan tekst. Za takve je
    „Verni izgled“ bolji od Word-ovog Reflow-a (koji seče slike i preliva strane)."""
    import pymupdf

    with pymupdf.open(str(src)) as doc:
        pages = list(doc)[:12]
        if not pages:
            return False
        landscape = sum(1 for p in pages if p.rect.width > p.rect.height * 1.15)
        sizes = []
        for p in pages:
            for b in p.get_text("dict")["blocks"]:
                for ln in b.get("lines", []):
                    for s in ln["spans"]:
                        if s["text"].strip():
                            sizes.append(s["size"] / max(p.rect.height, 1) * 540)   # kao na slajdu 16:9
        if landscape < len(pages) * 0.6:
            return False
        sizes.sort()
        return bool(sizes) and sizes[len(sizes) // 2] >= 13


# ---------------------------------------------------------------------- konverzija

class _Doc:
    def __init__(self):
        self.body: list[str] = []
        self.media: dict[str, bytes] = {}
        self.rels: list[tuple[str, str, str]] = []      # (id, tip, cilj)
        self.next_id = 1
        self.frames: list[dict] = []                    # očekivanja za proveru kroz Word

    def rid(self):
        self.next_id += 1
        return f"rIdKF{self.next_id}"


def convert(src, dst, progress=None, embed_fonts=True, export_pdf=None) -> dict:
    """PDF -> .docx (verni izgled). export_pdf(docx, pdf): izvoz kroz Word za proveru
    položaja; bez njega se preskače. Vraća izveštaj."""
    import pymupdf

    import word_fonts

    report = {"pages": 0, "frames": 0, "embedded": [], "refined": 0}
    doc = pymupdf.open(str(src))
    if doc.needs_pass:
        raise RuntimeError(t("PDF je zaštićen lozinkom."))
    if len(doc) == 0:
        raise RuntimeError(t("PDF nema nijednu stranu."))
    fonts = pdf_pptx._Fonts()
    if embed_fonts:
        try:
            fonts.load_embedded(doc)
        except Exception:
            pass
    try:
        fonts.calibrate(doc)
    except Exception:
        pass

    out = _Doc()
    used_faces: dict[str, object] = {}
    for i, page in enumerate(doc):
        f = min(1.0, WORD_MAX_PT / max(page.rect.width, page.rect.height))
        _page(out, doc, page, i, f, fonts, used_faces, last=(i == len(doc) - 1))
        report["pages"] += 1
        if progress:
            progress(i + 1, len(doc))
    report["frames"] = len(out.frames)
    files = _package(out)
    if used_faces:
        word_fonts._embed(files, list(used_faces.values()))
        report["embedded"] = sorted(used_faces)
    word_fonts._write(dst, files)

    if export_pdf is not None and out.frames:
        try:
            # dva kruga: posle prvog pomeranja Word ponekad drugačije zaokruži raspored
            report["refined"] = _refine(dst, out, export_pdf)
            report["refined"] += _refine(dst, out, export_pdf)
        except Exception:
            try:
                from applog import log
                log.exception("Provera položaja teksta kroz Word nije uspela")
            except Exception:
                pass
    doc.close()
    return report


def _page(out: _Doc, doc, page, index, f, fonts, used_faces, last):
    import pymupdf

    W, H = page.rect.width * f, page.rect.height * f
    blocks = pdf_pptx.text_blocks(page)
    spans = [s for b in blocks if b["type"] == 0 for ln in b["lines"] for s in ln["spans"] if s["text"].strip()]
    garbled = spans and sum(_garbled(s["text"]) for s in spans) / len(spans) > 0.2
    trace = page.get_texttrace()
    hidden = [pymupdf.Rect(t["bbox"]) for t in trace if t["type"] == 3 or t.get("opacity", 1) == 0]

    # grupe teksta (isto kao u PowerPoint-u); okrenut tekst ostaje u slici pozadine
    builder = pdf_pptx._PageBuilder(doc, page, None, f, 0, 0, fonts)
    groups = [] if garbled else [g for g in builder._text_groups(blocks, set(), hidden) if not g["rotated"]]
    keep_text = garbled or any(True for g in builder._text_groups(blocks, set(), hidden) if g["rotated"])

    # pozadina: strana bez (vodoravnog) teksta
    bg = _background(doc, page, groups, keep_all_text=garbled, rotated_only=keep_text and not garbled)
    name = f"media/strana{index + 1}.jpeg"
    out.media[name] = bg
    rid = out.rid()
    out.rels.append((rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", name))
    emu_w, emu_h = int(W * 12700), int(H * 12700)
    pid = index * 1000 + 1
    out.body.append(
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
        '<w:rPr><w:sz w:val="2"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:drawing>'
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" '
        f'locked="1" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{emu_w}" cy="{emu_h}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{pid}" name="Pozadina {index + 1}"/><wp:cNvGraphicFramePr>'
        f'<a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic>'
        f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>'
        f'<pic:nvPicPr><pic:cNvPr id="{pid}" name="strana{index + 1}.jpeg"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu_w}" cy="{emu_h}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
        f'</wp:anchor></w:drawing></w:r></w:p>')

    for gi, g in enumerate(groups):
        _frame(out, builder, g, index, gi, f, fonts, used_faces, H)

    sect = (f'<w:sectPr><w:pgSz w:w="{tw(W)}" w:h="{tw(H)}"{" w:orient=\"landscape\"" if W > H else ""}/>'
            f'<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>'
            f'</w:sectPr>')
    if last:
        out.body.append(sect)          # poslednji sectPr ide u w:body
    else:
        out.body.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
                        f'{sect}<w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>')


def _background(doc, page, groups, keep_all_text=False, rotated_only=False) -> bytes:
    """Slika strane bez teksta koji postaje izmenjiv (JPEG)."""
    import math

    import pymupdf

    tmp = pymupdf.open()
    tmp.insert_pdf(doc, from_page=page.number, to_page=page.number)
    p = tmp[0]
    if not keep_all_text:
        if rotated_only:
            # samo vodoravni tekst koji ide u okvire; okrenut ostaje na slici
            for g in groups:
                for ln in g["lines"]:
                    for s in ln["spans"]:
                        p.add_redact_annot(pymupdf.Rect(s["bbox"]))
        else:
            p.add_redact_annot(p.rect)
        p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                           text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    area = (p.rect.width / 72) * (p.rect.height / 72)
    dpi = max(60, int(min(220, math.sqrt(BG_PIXELS / max(area, 1e-6)))))
    pix = p.get_pixmap(dpi=dpi, alpha=False)
    data = pix.tobytes("jpeg", jpg_quality=JPEG_QUALITY)
    tmp.close()
    return data


def _frame(out: _Doc, builder, group, page_index, group_index, f, fonts, used_faces, page_h):
    """Grupa redova -> uzastopni pasusi sa istim w:framePr (Word ih spaja u jedan okvir)."""
    import word_fonts

    lines = group["lines"]
    lay = builder._layout(lines)
    spacing = lay["spacing"] * f
    x, y = lay["left"] * f, lay["top"] * f
    w = lay["width"] * f + 0.12 * max(ln["size"] for ln in lines) * f   # rezerva: red se ne sme prelomiti
    h = spacing * lay["n"]
    # Word ne dozvoljava okvir van strane (sam ga pomeri unutra): red uz gornju ili donju
    # ivicu dobija manji prored, tako da okvir stane, a osnovna linija ostane na mestu
    if lay["n"] == 1 and (y < 0 or y + h > page_h):
        base = lines[0]["base"] * f
        size = lines[0]["size"] * f
        if y < 0:                                  # uz gornju ivicu: okvir od vrha strane
            y = 0.0
            spacing = max(1.0, base / EDGE_RATIO)
            h = spacing
        else:                                      # uz donju ivicu: od vrha slova do dna strane
            y = max(0.0, base - 0.95 * size)
            spacing = max(1.0, (base - y) / EDGE_RATIO)
            h = page_h - y
    frame = (f'<w:framePr w:w="{tw(w)}" w:h="{tw(h)}" w:hRule="exact" w:wrap="none" w:vAnchor="page" '
             f'w:hAnchor="page" w:x="{tw(x)}" w:y="{tw(y)}"/>')
    jc = {"left": "left", "center": "center", "right": "right"}[lay["align"]]
    expect = {"page": page_index, "group": group_index, "paras": [], "size": lines[0]["size"] * f}
    for li, ln in enumerate(lines):
        runs_xml, anchors = _runs(ln["spans"], f, fonts, used_faces, word_fonts)
        for a in anchors:
            a["para"] = li
        expect["paras"].append({"anchors": anchors})
        out.body.append(f'<w:p><w:pPr>{frame}<w:spacing w:before="0" w:after="0" w:line="{tw(spacing)}" '
                        f'w:lineRule="exact"/><w:jc w:val="{jc}"/></w:pPr>{runs_xml}</w:p>')
    first = lines[0]
    ref = max(first["spans"], key=lambda s: s["size"])
    s0 = first["spans"][0]
    x0 = s0["first"][0] * f if "first" in s0 else s0["origin"][0] * f + _lead_width(s0, f, fonts)
    expect.update({"text": "".join(s["text"] for s in first["spans"]), "base": ref["origin"][1] * f,
                   "x": x0, "frame": (x, y, w, h)})
    out.frames.append(expect)


def _lead_width(span, f, fonts):
    text = span["text"]
    lead = len(text) - len(text.lstrip())
    if not lead:
        return 0.0
    w = fonts.width(*_font_of(span, fonts)[:3], text[:lead], span["size"] * f)
    return w if w is not None else 0.25 * span["size"] * f * lead


def _font_of(span, fonts):
    """(porodica, bold, italic, face) za Word; ugrađen font ide kao zasebna porodica po stilu."""
    import word_fonts

    name, flags = span.get("font", ""), span.get("flags", 0)
    low = name.lower()
    bold = bool(flags & 16) or "bold" in low or "black" in low or "heavy" in low
    italic = bool(flags & 2) or "italic" in low or "oblique" in low
    face = fonts.face_for(name, span.get("text", ""))
    if face is not None:
        wf = word_fonts.word_face(face)
        return face.family, face.bold, face.italic, wf
    return fonts.family(name, flags, bold), bold, italic, None


def _runs(spans, f, fonts, used_faces, word_fonts):
    """Runovi jednog reda: font, veličina, boja, razmak slova da širina bude kao u PDF-u,
    pomeraj za indekse; sidra za proveru početka svakog dela reda."""
    parts, anchors = [], []
    ref = max(spans, key=lambda s: s["size"])
    nrun = 0
    for i, s in enumerate(spans):
        text = s["text"]
        if not text:
            continue
        family, bold, italic, wf = _font_of(s, fonts)
        size = s["size"] * f
        if i > 0 and nrun > 0:
            lead = len(text) - len(text.lstrip())
            lw = 0.0
            if "first" in s:                        # tačan početak prvog slova
                anchors.append({"run": nrun - 1, "n": max(1, len(spans[i - 1]["text"])), "text": text,
                                "x": s["first"][0] * f, "y": s["first"][1] * f})
                lead = 0
            elif lead:
                w0 = fonts.width(family, bold, italic, text[:lead], size)
                lw = w0 if w0 is not None else 0.25 * size * lead
            if "first" not in s:
                anchors.append({"run": nrun - 1, "n": max(1, len(spans[i - 1]["text"])), "text": text,
                                "x": s["origin"][0] * f + lw, "y": s["origin"][1] * f})
        b = s["bbox"]
        target = (b[2] - b[0]) * f
        # praznina do sledećeg dela reda (strelica nabrajanja pa tekst)
        gap_to = None
        if i + 1 < len(spans) and not text[-1].isspace() and not spans[i + 1]["text"][:1].isspace():
            gap = spans[i + 1]["bbox"][0] - b[2]
            if gap > 0.2 * s["size"]:
                gap_to = spans[i + 1]
        actual = fonts.width(family, bold, italic, text, size)
        spc = 0.0
        if actual and len(text) > 1 and target > 0:
            spc = (target - actual) / len(text)
            spc = max(-MAX_TIGHTEN * size, min(0.5 * size, spc))
        drawn = (actual + spc * len(text)) if actual else target
        pos = 0
        if s is not ref and abs(ref["origin"][1] - s["origin"][1]) > 0.08 * s["size"] and s["size"] < ref["size"] * 0.95:
            pos = (ref["origin"][1] - s["origin"][1]) * f        # Word w:position u polu-poenima, bez smanjenja
        if wf is not None:
            used_faces[wf.family] = wf
            fam_xml, b_on, i_on = wf.family, False, False
        else:
            fam_xml, b_on, i_on = family, bold, italic
        parts.append(_run_xml(text, fam_xml, b_on, i_on, size, s.get("color", 0), spc, pos))
        nrun += 1
        if gap_to is not None:
            g_fam, g_b, g_i, g_wf = _font_of({**gap_to, "text": " "}, fonts)
            gsize = gap_to["size"] * f
            sw = fonts.width(g_fam, g_b, g_i, " ", gsize) or 0.25 * gsize
            extra = (gap_to["bbox"][0] - b[0]) * f - drawn - sw
            fam2 = g_wf.family if g_wf is not None else g_fam
            if g_wf is not None:
                used_faces[g_wf.family] = g_wf
            parts.append(_run_xml(" ", fam2, g_b and g_wf is None, g_i and g_wf is None, gsize,
                                  gap_to.get("color", 0), extra, 0))
            nrun += 1
    return "".join(parts), anchors


def _run_xml(text, family, bold, italic, size, color, spc, pos) -> str:
    fam = escape(family, {'"': "&quot;"})
    rpr = [f'<w:rFonts w:ascii="{fam}" w:hAnsi="{fam}" w:cs="{fam}" w:eastAsia="{fam}"/>']
    if bold:
        rpr.append("<w:b/><w:bCs/>")
    if italic:
        rpr.append("<w:i/><w:iCs/>")
    rpr.append(f'<w:color w:val="{color & 0xFFFFFF:06X}"/>')
    if abs(spc) >= 0.05:
        rpr.append(f'<w:spacing w:val="{tw(spc)}"/>')
    if pos:
        rpr.append(f'<w:position w:val="{int(round(pos * 2))}"/>')
    half = max(2, int(round(size * 2)))
    rpr.append(f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>')
    body = escape(text)
    return f'<w:r><w:rPr>{"".join(rpr)}</w:rPr><w:t xml:space="preserve">{body}</w:t></w:r>'


# ---------------------------------------------------------------------- paket

def _package(out: _Doc) -> dict:
    files: dict[str, bytes] = {}
    files["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        '<Override PartName="/word/fontTable.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>'
        '</Types>').encode()
    files["_rels/.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        'officeDocument" Target="word/document.xml"/></Relationships>').encode()
    rels = ['<Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'styles" Target="styles.xml"/>',
            '<Relationship Id="rIdS2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'settings" Target="settings.xml"/>',
            '<Relationship Id="rIdS3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'fontTable" Target="fontTable.xml"/>']
    for rid, typ, target in out.rels:
        rels.append(f'<Relationship Id="{rid}" Type="{typ}" Target="{target}"/>')
    files["word/_rels/document.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels) + "</Relationships>").encode()
    files["word/styles.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" '
        'w:eastAsia="Calibri"/><w:sz w:val="22"/><w:lang w:val="sr-Latn-RS"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
        '<w:qFormat/></w:style></w:styles>').encode()
    files["word/settings.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:embedTrueTypeFonts/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>'
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
        'w:val="15"/></w:compat></w:settings>').encode()
    files["word/fontTable.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>').encode()
    files["word/document.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>'
        + "".join(out.body) + "</w:body></w:document>").encode("utf-8")
    for name, data in out.media.items():
        files["word/" + name] = data
    return files


# ---------------------------------------------------------------------- provera kroz Word

def _refine(path, out: _Doc, export_pdf) -> int:
    """Word iscrta dokument; svaki okvir se pomeri tako da prvi red bude tačno na mestu iz
    PDF-a, a razmaci posle delova reda (strelice, simboli, indeksi) se izravnaju."""
    import pymupdf
    from lxml import etree

    import word_fonts

    fd, tmp_pdf = tempfile.mkstemp(suffix=".pdf", prefix="kf_wref_")
    os.close(fd)
    try:
        export_pdf(path, tmp_pdf)
        rendered = pymupdf.open(tmp_pdf)
        with zipfile.ZipFile(path) as z:
            files = {n: z.read(n) for n in z.namelist()}
        root = etree.fromstring(files["word/document.xml"])
        Wn = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        # okviri redom kojim su napisani: grupe uzastopnih pasusa sa istim framePr
        paras = [p for p in root.iter(Wn + "p") if p.find(f"{Wn}pPr/{Wn}framePr") is not None]
        groups, cur, last_key = [], None, None
        for p in paras:
            fp = p.find(f"{Wn}pPr/{Wn}framePr")
            key = tuple(sorted(fp.attrib.items()))
            if cur is None or key != last_key:
                cur = []
                groups.append(cur)
                last_key = key
            cur.append(p)
        if len(groups) != len(out.frames):
            return 0
        moved = 0
        by_page: dict[int, list] = {}
        for g, e in zip(groups, out.frames):
            by_page.setdefault(e["page"], []).append((g, e))
        for pi, items in by_page.items():
            if pi >= len(rendered):
                continue
            page = rendered[pi]
            spans_at, lines = [], []
            for b in page.get_text("rawdict")["blocks"]:
                for ln in b.get("lines", []):
                    if abs(ln["dir"][1]) > 0.01 or not ln["spans"]:
                        continue
                    for sp in ln["spans"]:
                        ch = [c for c in sp.get("chars", []) if not c["c"].isspace()]
                        if ch:
                            spans_at.append(("".join(c["c"] for c in ch), ch[0]["origin"][0], ch[0]["origin"][1]))
                    txt = "".join(c["c"] for sp in ln["spans"] for c in sp.get("chars", []))
                    big = max(ln["spans"], key=lambda sp: sp["size"])
                    first = next((c for sp in ln["spans"] for c in sp.get("chars", []) if not c["c"].isspace()), None)
                    if first:
                        lines.append((_norm_text(txt), big["origin"][1], first["origin"][0]))
            for g, e in items:
                want = _norm_text(e["text"])[:12]
                dy = dx = 0.0
                cands = [ln for ln in lines if want and (ln[0].startswith(want) or want.startswith(ln[0][:12]))]
                if cands:
                    got = min(cands, key=lambda ln: abs(ln[1] - e["base"]) + abs(ln[2] - e["x"]))
                    if abs(got[1] - e["base"]) <= 0.6 * e["size"] and abs(got[2] - e["x"]) <= 2 * e["size"]:
                        dy, dx = got[1] - e["base"], got[2] - e["x"]
                elif e["paras"] and e["paras"][0]["anchors"]:
                    # prvi red nije prepoznat (npr. broj liste je izvezen kao zaseban red):
                    # vertikalni pomak iz delova reda koji jesu prepoznati
                    dys = []
                    for a in e["paras"][0]["anchors"]:
                        wa = _norm_text(a["text"])[:10]
                        c2 = [sp for sp in spans_at if wa and sp[0].startswith(wa) and abs(sp[2] - a["y"]) < 0.6 * e["size"]
                              and abs(sp[1] - a["x"]) < 2 * e["size"]]
                        if c2:
                            g2 = min(c2, key=lambda sp: abs(sp[1] - a["x"]) + abs(sp[2] - a["y"]))
                            dys.append(g2[2] - a["y"])
                    if dys:
                        dys.sort()
                        dy = dys[len(dys) // 2]
                if abs(dy) >= 0.05 or abs(dx) >= 0.05:
                    ph = page.rect.height * 20
                    for p in g:
                        fp = p.find(f"{Wn}pPr/{Wn}framePr")
                        fh = int(fp.get(Wn + "h"))
                        ny = int(round(int(fp.get(Wn + "y")) - dy * 20))
                        clamped = min(max(0, ny), max(0, int(ph) - fh))
                        fp.set(Wn + "y", str(clamped))
                        fp.set(Wn + "x", str(max(0, int(round(int(fp.get(Wn + "x")) - dx * 20)))))
                        if clamped != ny and len(g) == 1:
                            # okvir je već uz ivicu: ostatak pomaka ide na prored
                            sp = p.find(f"{Wn}pPr/{Wn}spacing")
                            line = int(sp.get(Wn + "line"))
                            sp.set(Wn + "line", str(max(20, int(round(line - (clamped - ny) / EDGE_RATIO)))))
                    moved += 1
                # razmaci između delova reda
                for li, (p, pe) in enumerate(zip(g, e["paras"])):
                    runs = p.findall(Wn + "r")
                    done = 0.0
                    for a in pe["anchors"]:
                        want_a = _norm_text(a["text"])[:10]
                        if not want_a:
                            continue
                        y = a["y"] + dy
                        c2 = [sp for sp in spans_at if sp[0] and (sp[0].startswith(want_a) or want_a.startswith(sp[0][:10]))
                              and abs(sp[2] - y) < 0.6 * e["size"]]
                        if not c2:
                            continue
                        got = min(c2, key=lambda sp: abs(sp[1] - (a["x"] + dx)))
                        off = got[1] - (a["x"] + dx)
                        if abs(off) > 3 * e["size"]:
                            continue
                        delta, done = off - done, off
                        if abs(delta) < 0.05 or a["run"] >= len(runs):
                            continue
                        rpr = runs[a["run"]].find(Wn + "rPr")
                        sp_el = rpr.find(Wn + "spacing")
                        old = int(sp_el.get(Wn + "val")) if sp_el is not None else 0
                        new = int(round(old - delta * 20 / a["n"]))
                        if sp_el is None:
                            sp_el = etree.Element(Wn + "spacing")
                            rpr.insert(word_fonts._rpr_pos(rpr, "spacing"), sp_el)
                        sp_el.set(Wn + "val", str(new))
        files["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        rendered.close()
        word_fonts._write(path, files)
        return moved
    finally:
        try:
            os.remove(tmp_pdf)
        except OSError:
            pass
