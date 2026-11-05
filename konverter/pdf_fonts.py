"""Originalni fontovi iz PDF-a za izmenjivi PowerPoint.

PDF iz Keynote-a, Worda i sličnih programa nosi u sebi podskupove fontova (samo slova
koja se u dokumentu koriste). Ti fontovi nemaju tabele koje Windows i PowerPoint traže
(Unicode mapa, OS/2), a isti font je često podeljen u više podskupova. Ovaj modul:

  1. za svaki ugrađeni TrueType font pročita koje slovo (Unicode) je koji glif,
  2. spoji podskupove istog fonta u jedan font sa svim tim slovima,
  3. napravi ispravan TrueType (FontBuilder) sa porodicom i stilom (Regular/Bold/…),
  4. upiše ga u .pptx kao ugrađeni font (ppt/fonts/*.fntdata, EOT omot),

pa PowerPoint prikazuje tekst u originalnom fontu i na računaru koji ga nema.

Fontovi koji su već instalirani se ne ugrađuju. CFF (Type1/OpenType CFF) i CID fontovi
se preskaču i za njih ostaje zamena po širini (pdf_pptx._Fonts).
"""

from __future__ import annotations

import io
import re
import struct
import zipfile
from dataclasses import dataclass, field

_RIBBI_STYLE = re.compile(r"^(regular|roman|book|normal|plain|bold|italic|oblique|bolditalic|boldoblique)$", re.I)


@dataclass
class EmbeddedFace:
    family: str            # porodica u PowerPoint-u, npr. „DIN Condensed“
    bold: bool
    italic: bool
    data: bytes            # gotov TrueType
    ps_name: str
    cmap: dict = field(default_factory=dict)   # unicode -> ime glifa
    advances: dict = field(default_factory=dict)  # ime glifa -> širina (font units)
    upm: int = 1000

    def width(self, text: str, size: float) -> float | None:
        """Širina teksta u poenima; None ako neko slovo ne postoji u fontu."""
        total = 0
        for ch in text:
            g = self.cmap.get(ord(ch))
            if g is None:
                if ch.isspace():
                    g = self.cmap.get(0x20)
                if g is None:
                    return None
            total += self.advances.get(g, 0)
        return total * size / self.upm

    def covers(self, text: str) -> bool:
        return all(ord(ch) in self.cmap or ch in "\r\n\t" for ch in text)


def split_name(pdf_name: str) -> tuple[str, bool, bool]:
    """„ABCDEF+DINCondensed-Bold“ -> („DIN Condensed“, True, False).
    Stil van Regular/Bold/Italic (Medium, Demi, Light…) ostaje u imenu porodice."""
    name = pdf_name.split("+", 1)[-1].strip()
    name = re.sub(r"(PSMT|PS|MT)$", "", name)
    if "-" in name:
        base, style = name.split("-", 1)
    elif "," in name:
        base, style = name.split(",", 1)
    else:
        base, style = name, ""
    base = re.sub(r"(PSMT|PS|MT)$", "", base)
    low = style.lower()
    bold = bool(re.search(r"bold|black|heavy", low)) and "semibold" not in low and "demibold" not in low
    italic = bool(re.search(r"italic|oblique|slanted", low))
    rest = re.sub(r"(bold|italic|oblique|regular|roman)", "", style, flags=re.I).strip()
    family = _spaced(base) + (" " + _spaced(rest) if rest else "")
    if not bold and re.search(r"semibold|demibold", low):
        family = _spaced(base) + " " + ("SemiBold" if "semi" in low else "DemiBold")
    return family.strip(), bold, italic


def _spaced(s: str) -> str:
    """„DINCondensed“ -> „DIN Condensed“, „AvenirNext“ -> „Avenir Next“."""
    s = re.sub(r"(?<=[a-z0-9])(?=[A-Z])", " ", s)
    s = re.sub(r"(?<=[A-Z])(?=[A-Z][a-z])", " ", s)
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------------- čitanje iz PDF-a

def _tounicode(doc, font_xref) -> dict[int, str]:
    """Kod -> tekst iz ToUnicode CMap-a (bfchar i bfrange)."""
    kind, val = doc.xref_get_key(font_xref, "ToUnicode")
    if kind != "xref":
        return {}
    try:
        data = doc.xref_stream(int(val.split()[0])).decode("latin-1")
    except Exception:
        return {}

    def hx(h):
        b = bytes.fromhex(h)
        try:
            return b.decode("utf-16-be")
        except UnicodeDecodeError:
            return ""

    out: dict[int, str] = {}
    for block in re.findall(r"beginbfchar(.*?)endbfchar", data, re.S):
        for src, dst in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>", block):
            out[int(src, 16)] = hx(dst)
    for block in re.findall(r"beginbfrange(.*?)endbfrange", data, re.S):
        for m in re.finditer(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(\[[^\]]*\]|<[0-9A-Fa-f]*>)", block):
            lo, hi, dst = int(m.group(1), 16), int(m.group(2), 16), m.group(3)
            if dst.startswith("["):
                items = re.findall(r"<([0-9A-Fa-f]*)>", dst)
                for i, h in enumerate(items):
                    out[lo + i] = hx(h)
            else:
                base = bytes.fromhex(dst[1:-1])
                if not base:
                    continue
                start = int.from_bytes(base, "big")
                for i, code in enumerate(range(lo, min(hi, lo + 4096) + 1)):
                    try:
                        out[code] = (start + i).to_bytes(len(base), "big").decode("utf-16-be")
                    except (UnicodeDecodeError, OverflowError):
                        pass
    return out


def _encoding_names(doc, font_xref) -> tuple[str, dict[int, str]]:
    """Osnovno kodiranje (/Encoding) i /Differences (kod -> ime glifa)."""
    kind, val = doc.xref_get_key(font_xref, "Encoding")
    base, diffs = "", {}
    if kind == "name":
        base = val.lstrip("/")
    elif kind in ("xref", "dict"):
        target = int(val.split()[0]) if kind == "xref" else font_xref
        key = "BaseEncoding" if kind == "xref" else "Encoding/BaseEncoding"
        k2, v2 = doc.xref_get_key(target, key)
        if k2 == "name":
            base = v2.lstrip("/")
        k3, v3 = doc.xref_get_key(target, "Differences" if kind == "xref" else "Encoding/Differences")
        if k3 == "array":
            code = 0
            for tok in re.findall(r"/[^\s/\[\]]+|\d+", v3):
                if tok.startswith("/"):
                    diffs[code] = tok[1:]
                    code += 1
                else:
                    code = int(tok)
    return base, diffs


def _code_to_unicode(code: int, base: str, diffs: dict[int, str], tounicode: dict[int, str]) -> str:
    if code in tounicode and tounicode[code]:
        return tounicode[code]
    if code in diffs:
        try:
            from fontTools.agl import toUnicode
            u = toUnicode(diffs[code])
            if u:
                return u
        except Exception:
            pass
    enc = {"MacRomanEncoding": "mac_roman", "WinAnsiEncoding": "cp1252"}.get(base, "cp1252")
    try:
        return bytes([code]).decode(enc)
    except (UnicodeDecodeError, ValueError):
        return ""


def _subset_map(doc, xref, ttf) -> dict[str, str]:
    """Unicode znak -> ime glifa u ovom podskupu (preko kodova iz PDF-a)."""
    from fontTools.agl import toUnicode

    base, diffs = _encoding_names(doc, xref)
    tounicode = _tounicode(doc, xref)
    cmap_tables = {(t.platformID, t.platEncID): t.cmap for t in ttf["cmap"].tables} if "cmap" in ttf else {}
    out: dict[str, str] = {}
    symbolic = cmap_tables.get((3, 0))
    mac = cmap_tables.get((1, 0))
    uni = cmap_tables.get((3, 1)) or cmap_tables.get((0, 3))
    for code in range(256):
        ch = _code_to_unicode(code, base, diffs, tounicode)
        if len(ch) != 1:
            continue
        glyph = None
        if mac and code in mac:
            glyph = mac[code]
        elif symbolic and (0xF000 + code) in symbolic:
            glyph = symbolic[0xF000 + code]
        elif uni and ord(ch) in uni:
            glyph = uni[ord(ch)]
        elif code in diffs and diffs[code] in ttf.getGlyphOrder():
            glyph = diffs[code]
        if glyph and glyph != ".notdef":
            out.setdefault(ch, glyph)
    # podskupovi bez mape: imena glifova po Adobe listi
    if not out:
        for g in ttf.getGlyphOrder():
            u = toUnicode(g)
            if len(u) == 1:
                out.setdefault(u, g)
    return out


def collect(doc, skip=lambda pdf_name: False) -> dict[tuple[str, bool, bool], EmbeddedFace]:
    """Svi TrueType fontovi iz PDF-a kao gotovi fontovi, po (porodica, bold, italic).
    skip(ime) -> True za fontove koje ne treba praviti (npr. već instalirane)."""
    from fontTools.ttLib import TTFont

    groups: dict[tuple[str, bool, bool], list] = {}
    seen = set()
    for page in doc:
        for xref, ext, ftype, name, *_ in page.get_fonts(full=True):
            if xref in seen or ext != "ttf" or ftype != "TrueType":
                continue
            seen.add(xref)
            if skip(name):
                continue
            try:
                _, _, _, buf = doc.extract_font(xref)
                ttf = TTFont(io.BytesIO(buf), lazy=False)
                if "glyf" not in ttf:
                    continue
                mapping = _subset_map(doc, xref, ttf)
            except Exception:
                continue
            if not mapping:
                continue
            key = split_name(name)
            groups.setdefault(key, []).append((name, ttf, mapping))
    faces = {}
    for (family, bold, italic), parts in groups.items():
        try:
            face = _build(family, bold, italic, parts)
        except Exception:
            face = None
        if face:
            faces[(family, bold, italic)] = face
    return faces


# ---------------------------------------------------------------------- pravljenje fonta

def _build(family, bold, italic, parts) -> EmbeddedFace | None:
    from fontTools.fontBuilder import FontBuilder
    from fontTools.pens.recordingPen import DecomposingRecordingPen
    from fontTools.pens.ttGlyphPen import TTGlyphPen

    parts = sorted(parts, key=lambda p: -len(p[2]))
    upm = parts[0][1]["head"].unitsPerEm
    hhea = parts[0][1]["hhea"]
    order = [".notdef", "space"]
    glyphs, metrics, cmap = {}, {}, {}

    def take(ttf, src_name, new_name):
        gs = ttf.getGlyphSet()
        rec = DecomposingRecordingPen(gs)
        gs[src_name].draw(rec)
        pen = TTGlyphPen(None)
        rec.replay(pen)
        g = pen.glyph()
        scale = upm / ttf["head"].unitsPerEm
        adv = ttf["hmtx"][src_name][0] * scale
        lsb = 0
        if g.numberOfContours > 0:
            if scale != 1:
                g.coordinates.scale((scale, scale))
            lsb = min(x for x, _ in g.coordinates)       # levi rub = najmanji x (hmtx lsb)
        glyphs[new_name] = g
        metrics[new_name] = (int(round(adv)), int(round(lsb)))

    # .notdef i razmak
    empty = TTGlyphPen(None).glyph()
    glyphs[".notdef"], metrics[".notdef"] = empty, (upm // 2, 0)
    space_adv = None
    for _, ttf, mapping in parts:
        g = mapping.get(" ")
        if g:
            space_adv = ttf["hmtx"][g][0] * upm / ttf["head"].unitsPerEm
            break
    glyphs["space"], metrics["space"] = TTGlyphPen(None).glyph(), (int(space_adv or upm * 0.25), 0)
    cmap[0x20] = "space"
    cmap[0xA0] = "space"

    n = 0
    for _, ttf, mapping in parts:
        for ch, src in sorted(mapping.items()):
            if ord(ch) in cmap or ch.isspace():
                continue
            n += 1
            new = f"g{n}"
            try:
                take(ttf, src, new)
            except Exception:
                continue
            order.append(new)
            cmap[ord(ch)] = new
    if n == 0:
        return None

    style = ("Bold " if bold else "") + ("Italic" if italic else "")
    style = style.strip() or "Regular"
    ps = re.sub(r"[^A-Za-z0-9-]", "", f"{family.replace(' ', '')}-{style.replace(' ', '')}")[:63]
    fb = FontBuilder(upm, isTTF=True)
    fb.setupGlyphOrder(order)
    fb.setupCharacterMap(cmap)
    fb.setupGlyf(glyphs)
    fb.setupHorizontalMetrics(metrics)
    fb.setupHorizontalHeader(ascent=hhea.ascent, descent=hhea.descent)
    fb.setupNameTable({"familyName": family, "styleName": style, "uniqueFontIdentifier": f"KF:{ps}",
                       "fullName": f"{family} {style}" if style != "Regular" else family,
                       "psName": ps, "version": "Version 1.0"})
    fs_sel = (0x01 if italic else 0) | (0x20 if bold else 0) | (0x40 if not (bold or italic) else 0)
    fb.setupOS2(sTypoAscender=hhea.ascent, sTypoDescender=hhea.descent, sTypoLineGap=hhea.lineGap,
                usWinAscent=max(hhea.ascent, 1), usWinDescent=max(-hhea.descent, 0),
                usWeightClass=700 if bold else 400, fsSelection=fs_sel, fsType=0,
                achVendID="KONV", ulUnicodeRange1=0x00000007)   # latinica, latinica-1 i proširena A
    fb.setupPost()
    fb.font["head"].macStyle = (1 if bold else 0) | (2 if italic else 0)
    out = io.BytesIO()
    fb.save(out)
    data = out.getvalue()
    advances = {g: m[0] for g, m in metrics.items()}
    return EmbeddedFace(family, bold, italic, data, ps, cmap=cmap, advances=advances, upm=upm)


# ---------------------------------------------------------------------- ugrađivanje u .pptx

def _eot(face: EmbeddedFace) -> bytes:
    """Embedded OpenType (verzija 0x00020001, bez kompresije) oko TrueType fonta:
    oblik u kome PowerPoint čuva ugrađene fontove (ppt/fonts/*.fntdata)."""
    from fontTools.ttLib import TTFont

    tt = TTFont(io.BytesIO(face.data))
    os2, head = tt["OS/2"], tt["head"]
    panose = os2.panose
    pan = bytes([panose.bFamilyType, panose.bSerifStyle, panose.bWeight, panose.bProportion,
                 panose.bContrast, panose.bStrokeVariation, panose.bArmStyle, panose.bLetterForm,
                 panose.bMidline, panose.bXHeight])

    def s(text):
        b = text.encode("utf-16-le")
        return struct.pack("<H", len(b)) + b

    names = tt["name"]
    family = names.getDebugName(1) or face.family
    style = names.getDebugName(2) or "Regular"
    version = names.getDebugName(5) or "Version 1.0"
    full = names.getDebugName(4) or family
    body = (struct.pack("<I", 0x00020001) + struct.pack("<I", 0) + pan + bytes([1, 1 if face.italic else 0])
            + struct.pack("<I", os2.usWeightClass) + struct.pack("<H", 0) + struct.pack("<H", 0x504C)
            + struct.pack("<4I", os2.ulUnicodeRange1, os2.ulUnicodeRange2, os2.ulUnicodeRange3, os2.ulUnicodeRange4)
            + struct.pack("<2I", getattr(os2, "ulCodePageRange1", 1), getattr(os2, "ulCodePageRange2", 0))
            + struct.pack("<I", head.checkSumAdjustment) + struct.pack("<4I", 0, 0, 0, 0)
            + struct.pack("<H", 0) + s(family) + struct.pack("<H", 0) + s(style)
            + struct.pack("<H", 0) + s(version) + struct.pack("<H", 0) + s(full)
            + struct.pack("<H", 0) + struct.pack("<H", 0))   # RootString: prazan
    total = 8 + len(body) + len(face.data)
    return struct.pack("<II", total, len(face.data)) + body + face.data


_FONT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
_SLOTS = {(False, False): "regular", (True, False): "bold", (False, True): "italic", (True, True): "boldItalic"}


def embed_into_pptx(path, faces: list[EmbeddedFace]):
    """Upisuje fontove u gotov .pptx (ppt/fonts/fontN.fntdata + p:embeddedFontLst)."""
    if not faces:
        return
    import os
    import shutil
    import tempfile

    from lxml import etree

    ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
          "ct": "http://schemas.openxmlformats.org/package/2006/content-types"}
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}

    ct = etree.fromstring(files["[Content_Types].xml"])
    if not ct.xpath("ct:Default[@Extension='fntdata']", namespaces=ns):
        d = etree.SubElement(ct, f"{{{ns['ct']}}}Default")
        d.set("Extension", "fntdata")
        d.set("ContentType", "application/x-fontdata")

    rels_name = "ppt/_rels/presentation.xml.rels"
    rels = etree.fromstring(files[rels_name])
    used = {r.get("Id") for r in rels}
    pres = etree.fromstring(files["ppt/presentation.xml"])
    lst = pres.find("p:embeddedFontLst", ns)
    if lst is None:
        lst = etree.Element(f"{{{ns['p']}}}embeddedFontLst")
        anchor = pres.find("p:notesSz", ns)
        if anchor is None:
            anchor = pres.find("p:sldSz", ns)
        anchor.addnext(lst)

    by_family: dict[str, list[EmbeddedFace]] = {}
    for f in faces:
        by_family.setdefault(f.family, []).append(f)
    n = 0
    for family, fl in by_family.items():
        ef = etree.SubElement(lst, f"{{{ns['p']}}}embeddedFont")
        fe = etree.SubElement(ef, f"{{{ns['p']}}}font")
        fe.set("typeface", family)
        fe.set("charset", "0")
        # redosled u šemi: regular, bold, italic, boldItalic
        for slot in ("regular", "bold", "italic", "boldItalic"):
            face = next((f for f in fl if _SLOTS[(f.bold, f.italic)] == slot), None)
            if face is None:
                continue
            n += 1
            part = f"ppt/fonts/font{n}.fntdata"
            while part in files:
                n += 1
                part = f"ppt/fonts/font{n}.fntdata"
            files[part] = _eot(face)
            rid = 1
            while f"rIdF{rid}" in used:
                rid += 1
            rid = f"rIdF{rid}"
            used.add(rid)
            rel = etree.SubElement(rels, f"{{{ns['rel']}}}Relationship")
            rel.set("Id", rid)
            rel.set("Type", _FONT_REL)
            rel.set("Target", part.split("ppt/", 1)[1])
            se = etree.SubElement(ef, f"{{{ns['p']}}}{slot}")
            se.set(f"{{{ns['r']}}}id", rid)
    pres.set("embedTrueTypeFonts", "1")

    files["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
    files[rels_name] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    files["ppt/presentation.xml"] = etree.tostring(pres, xml_declaration=True, encoding="UTF-8", standalone=True)
    fd, tmp = tempfile.mkstemp(suffix=".pptx", dir=os.path.dirname(os.path.abspath(path)))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in files.items():
                z.writestr(name, data, compress_type=zipfile.ZIP_STORED if name.endswith(".fntdata") else zipfile.ZIP_DEFLATED)
        shutil.move(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
