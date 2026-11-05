"""Originalni fontovi iz PDF-a za izmenjivi PowerPoint.

PDF iz Keynote-a, Worda i sličnih programa nosi u sebi podskupove fontova (samo slova
koja se u dokumentu koriste). Ti fontovi nemaju tabele koje Windows i PowerPoint traže
(Unicode mapa, OS/2), a isti font je često podeljen u više podskupova. Ovaj modul:

  1. za svaki ugrađeni TrueType font pročita koje slovo (Unicode) je koji glif,
  2. spoji podskupove istog fonta u jedan font sa svim tim slovima,
  3. napravi ispravan TrueType (FontBuilder) sa porodicom i stilom (Regular/Bold/…),
  4. upiše ga u .pptx kao ugrađeni font (ppt/fonts/*.fntdata, EOT omot),

pa PowerPoint prikazuje tekst u originalnom fontu i na računaru koji ga nema.

Podržani su TrueType, CFF (Type1C, OpenType CFF), Type1 (LaTeX) i Type0/CID fontovi;
PostScript krive se pretvaraju u TrueType (cu2qu). Fontovi koji su već instalirani se ne
ugrađuju, a Type3 (crtani) fontovi ostaju na zameni po širini (pdf_pptx._Fonts).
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


class _Source:
    """Glifovi jednog ugrađenog fonta iz PDF-a, nezavisno od formata (TrueType, CFF, Type1).
    draw(ime, pen) crta glif, advance(ime) daje širinu u jedinicama upm, cubic=True za
    PostScript krive (CFF/Type1) koje se pretvaraju u TrueType (kvadratne)."""

    def __init__(self, glyphset, upm, advance, cubic, ascent, descent, line_gap=0):
        self.glyphset, self.upm, self._advance, self.cubic = glyphset, upm, advance, cubic
        self.ascent, self.descent, self.line_gap = ascent, descent, line_gap

    def advance(self, name):
        return self._advance(name)


def _descriptor(doc, xref):
    """(Ascent, Descent) iz /FontDescriptor (u 1/1000 em), ili None."""
    for key in ("FontDescriptor", "DescendantFonts"):
        kind, val = doc.xref_get_key(xref, key)
        if key == "DescendantFonts" and kind == "array":
            m = re.search(r"(\d+)\s+0\s+R", val)
            if m:
                return _descriptor(doc, int(m.group(1)))
        if key == "FontDescriptor" and kind == "xref":
            fd = int(val.split()[0])
            try:
                a = float(doc.xref_get_key(fd, "Ascent")[1])
                d = float(doc.xref_get_key(fd, "Descent")[1])
                return a, d
            except (ValueError, TypeError):
                return None
    return None


def _pdf_widths(doc, xref) -> dict[int, float]:
    """Kod -> širina iz PDF-a (1/1000 em): /FirstChar + /Widths kod prostih fontova."""
    out = {}
    try:
        first = int(doc.xref_get_key(xref, "FirstChar")[1])
        kind, val = doc.xref_get_key(xref, "Widths")
        if kind == "xref":
            val = doc.xref_object(int(val.split()[0]))
        nums = [float(v) for v in re.findall(r"-?\d+(?:\.\d+)?", val)]
        for i, w in enumerate(nums):
            out[first + i] = w
    except (ValueError, TypeError):
        pass
    return out


def _ttf_source(ttf, desc):
    hh = ttf["hhea"]
    return _Source(ttf.getGlyphSet(), ttf["head"].unitsPerEm, lambda n: ttf["hmtx"][n][0], False,
                   hh.ascent, hh.descent, hh.lineGap)


def _cff_source(buf, desc):
    from fontTools.cffLib import CFFFontSet

    cff = CFFFontSet()
    cff.decompile(io.BytesIO(buf), None)
    top = cff[cff.fontNames[0]]
    cs = top.CharStrings
    fm = getattr(top, "FontMatrix", [0.001, 0, 0, 0.001, 0, 0])
    upm = int(round(1 / fm[0])) if fm and fm[0] else 1000

    def adv(name):
        c = cs[name]
        if getattr(c, "width", None) is None:
            from fontTools.pens.basePen import NullPen
            c.draw(NullPen())
        return c.width

    a, d = desc if desc else (upm * 0.8, -upm * 0.2)
    return _Source(cs, upm, adv, True, int(a * upm / 1000), int(d * upm / 1000)), top


def _t1_source(buf, desc):
    import os
    import tempfile

    from fontTools.t1Lib import T1Font

    if buf[:1] != b"\x80" and b"cleartomark" not in buf[-600:]:
        # Type1 iz PDF-a (FontFile) često nema završni deo (Length3 = 0): 512 nula + cleartomark
        buf = buf.rstrip(b"\x00") + b"\n" + (b"0" * 64 + b"\n") * 8 + b"cleartomark\n"
    fd, path = tempfile.mkstemp(suffix=".pfb" if buf[:1] == b"\x80" else ".pfa")
    os.close(fd)
    try:
        with open(path, "wb") as f:
            f.write(buf)
        t1 = T1Font(path)
        t1.parse()
        gs = t1.getGlyphSet()
    finally:
        try:
            os.remove(path)
        except OSError:
            pass
    fm = t1.font.get("FontMatrix", [0.001])
    upm = int(round(1 / fm[0])) if fm and fm[0] else 1000

    def adv(name):
        g = gs[name]
        return getattr(g, "width", upm // 2)

    a, d = desc if desc else (upm * 0.8, -upm * 0.2)
    return _Source(gs, upm, adv, True, int(a * upm / 1000), int(d * upm / 1000)), t1


def _cid_to_gid(doc, xref, n_glyphs) -> dict[int, int] | None:
    """CIDToGIDMap potomka Type0 fonta: None = Identity (CID je GID)."""
    kind, val = doc.xref_get_key(xref, "DescendantFonts")
    m = re.search(r"(\d+)\s+0\s+R", val or "")
    if not m:
        return None
    desc = int(m.group(1))
    k2, v2 = doc.xref_get_key(desc, "CIDToGIDMap")
    if k2 == "xref":
        data = doc.xref_stream(int(v2.split()[0]))
        return {cid: (data[2 * cid] << 8) | data[2 * cid + 1] for cid in range(len(data) // 2)}
    return None


def _load(doc, xref, ext, ftype, name):
    """(izvor, unicode -> ime glifa) za ugrađen font, ili None kad format nije podržan."""
    from fontTools.agl import toUnicode
    from fontTools.ttLib import TTFont

    _, _, _, buf = doc.extract_font(xref)
    if not buf:
        return None
    desc = _descriptor(doc, xref)
    tounicode = _tounicode(doc, xref)
    if ftype == "Type0":
        if ext == "ttf":
            ttf = TTFont(io.BytesIO(buf), lazy=False)
            if "glyf" not in ttf:
                return None
            order = ttf.getGlyphOrder()
            cmap_gid = _cid_to_gid(doc, xref, len(order))
            mapping = {}
            for code, text in tounicode.items():
                if len(text) != 1:
                    continue
                gid = cmap_gid.get(code, 0) if cmap_gid is not None else code
                if 0 < gid < len(order):
                    mapping.setdefault(text, order[gid])
            return (_ttf_source(ttf, desc), mapping) if mapping else None
        if ext in ("cff", "otf"):
            src, top = _cff_source(_cff_bytes(buf, ext), desc)
            names = set(top.CharStrings.keys())
            mapping = {}
            for code, text in tounicode.items():
                if len(text) != 1:
                    continue
                for cand in (f"cid{code:05d}", f"cid{code}", top.charset[code] if code < len(top.charset) else None):
                    if cand and cand in names:
                        mapping.setdefault(text, cand)
                        break
            return (src, mapping) if mapping else None
        return None
    if ext == "ttf":
        ttf = TTFont(io.BytesIO(buf), lazy=False)
        if "glyf" not in ttf:
            return None
        mapping = _subset_map(doc, xref, ttf)
        return (_ttf_source(ttf, desc), mapping) if mapping else None
    # prosti PostScript fontovi: kod -> ime glifa (Differences, ugrađeno ili standardno kodiranje)
    if ext in ("cff", "otf"):
        src, top = _cff_source(_cff_bytes(buf, ext), desc)
        names = set(top.CharStrings.keys())
        builtin = getattr(top, "Encoding", None)
        builtin = builtin if isinstance(builtin, list) else None
    elif ext in ("pfa", "pfb", "n/a", "") or buf[:2] in (b"%!", b"\x80\x01"):
        src, t1 = _t1_source(buf, desc)
        names = set(src.glyphset.keys())
        enc = t1.font.get("Encoding")
        builtin = enc if isinstance(enc, list) else None
    else:
        return None
    base, diffs = _encoding_names(doc, xref)
    from fontTools.encodings.StandardEncoding import StandardEncoding

    mapping = {}
    for code in range(256):
        gname = diffs.get(code)
        if gname is None and builtin is not None and code < len(builtin) and builtin[code] != ".notdef":
            gname = builtin[code]
        if gname is None:
            ch = _code_to_unicode(code, base, {}, {})
            gname = _AGL_REVERSE.get(ch) if ch else None
            if gname is None and code < len(StandardEncoding) and StandardEncoding[code] != ".notdef":
                gname = StandardEncoding[code]
        if not gname or gname not in names:
            continue
        text = tounicode.get(code) or toUnicode(gname)
        if len(text) == 1 and not text.isspace():
            mapping.setdefault(text, gname)
    return (src, mapping) if mapping else None


def _cff_bytes(buf, ext):
    """OpenType sa CFF tabelom -> sirov CFF."""
    if buf[:4] == b"OTTO":
        from fontTools.ttLib import TTFont

        return TTFont(io.BytesIO(buf)).getTableData("CFF ")
    return buf


def _agl_reverse():
    try:
        from fontTools.agl import UV2AGL
        return {chr(k): v for k, v in UV2AGL.items()}
    except Exception:
        return {}


_AGL_REVERSE = _agl_reverse()


def collect(doc, skip=lambda pdf_name: False) -> dict[tuple[str, bool, bool], EmbeddedFace]:
    """Svi ugrađeni fontovi iz PDF-a (TrueType, CFF, Type1, CID) kao gotovi TrueType
    fontovi, po (porodica, bold, italic). skip(ime) -> True za fontove koje ne treba
    praviti (npr. već instalirane)."""
    groups: dict[tuple[str, bool, bool], list] = {}
    seen = set()
    for page in doc:
        for xref, ext, ftype, name, *_ in page.get_fonts(full=True):
            if xref in seen or ftype in ("Type3",):
                continue
            seen.add(xref)
            if skip(name):
                continue
            try:
                loaded = _load(doc, xref, ext, ftype, name)
            except Exception:
                loaded = None
            if not loaded:
                continue
            src, mapping = loaded
            groups.setdefault(split_name(name), []).append((name, src, mapping))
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
    from fontTools.pens.cu2quPen import Cu2QuPen
    from fontTools.pens.recordingPen import DecomposingRecordingPen
    from fontTools.pens.ttGlyphPen import TTGlyphPen

    parts = sorted(parts, key=lambda p: -len(p[2]))
    src0 = parts[0][1]
    upm = src0.upm if 16 <= src0.upm <= 16384 else 1000
    order = [".notdef", "space"]
    glyphs, metrics, cmap = {}, {}, {}

    def take(src, src_name, new_name):
        rec = DecomposingRecordingPen(src.glyphset)
        src.glyphset[src_name].draw(rec)
        pen = TTGlyphPen(None)
        if src.cubic:
            rec.replay(Cu2QuPen(pen, max_err=max(1.0, src.upm / 1000), reverse_direction=True))
        else:
            rec.replay(pen)
        g = pen.glyph()
        scale = upm / src.upm
        adv = src.advance(src_name) * scale
        lsb = 0
        if g.numberOfContours > 0:
            if scale != 1:
                g.coordinates.scale((scale, scale))
            lsb = min(x for x, _ in g.coordinates)       # levi rub = najmanji x (hmtx lsb)
        glyphs[new_name] = g
        metrics[new_name] = (int(round(adv)), int(round(lsb)))

    # .notdef i razmak
    glyphs[".notdef"], metrics[".notdef"] = TTGlyphPen(None).glyph(), (upm // 2, 0)
    space_adv = None
    for _, src, mapping in parts:
        g = mapping.get(" ")
        if g:
            try:
                space_adv = src.advance(g) * upm / src.upm
            except Exception:
                pass
            break
    glyphs["space"], metrics["space"] = TTGlyphPen(None).glyph(), (int(space_adv or upm * 0.25), 0)
    cmap[0x20] = "space"
    cmap[0xA0] = "space"

    n = 0
    for _, src, mapping in parts:
        for ch, name in sorted(mapping.items()):
            if ord(ch) in cmap or ch.isspace():
                continue
            n += 1
            new = f"g{n}"
            try:
                take(src, name, new)
            except Exception:
                continue
            order.append(new)
            cmap[ord(ch)] = new
    if n == 0:
        return None
    ascent = int(round(src0.ascent * upm / src0.upm)) or int(upm * 0.8)
    descent = int(round(src0.descent * upm / src0.upm)) or -int(upm * 0.2)
    if descent > 0:
        descent = -descent
    line_gap = int(round(getattr(src0, "line_gap", 0) * upm / src0.upm))
    if src0.cubic and ascent - descent < 1.15 * upm:
        # Type1/CFF iz PDF-a nose samo visinu slova (npr. LaTeX 0,89 em); Word u toku teksta
        # visinu reda računa iz metrike fonta, pa bi redovi bili zbijeni. Uobičajeno je 1,2 em.
        k = 1.2 * upm / max(1, ascent - descent)
        ascent, descent = int(round(ascent * k)), int(round(descent * k))

    class _H:
        pass

    hhea = _H()
    hhea.ascent, hhea.descent, hhea.lineGap = ascent, descent, line_gap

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
    # Unicode opsezi i kodne stranice prema stvarnim slovima: Word odbija ugrađen font
    # sa praznim kodnim stranicama (ulCodePageRange = 0), PowerPoint ga prihvata
    os2 = fb.font["OS/2"]
    try:
        os2.recalcUnicodeRanges(fb.font)
        os2.recalcCodePageRanges(fb.font)
    except Exception:
        pass
    if not (getattr(os2, "ulCodePageRange1", 0) or getattr(os2, "ulCodePageRange2", 0)):
        os2.ulCodePageRange1 = 1                          # Latin 1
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
