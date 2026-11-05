"""Originalni fontovi u Word dokumentu napravljenom iz PDF-a.

Word-ov PDF Reflow ne zna fontove koji nisu instalirani: piše tekst u Calibri/Aptos
(ili Courier New) i razvuče ga ili suzi (w:w, w:spacing) da zauzme istu širinu, pa se
naslovi sabijaju, a tekst izgleda drugačije. Ovaj modul posle Word-a:

  1. uparuje tekst iz .docx sa tekstom iz PDF-a (pasus po pasus, pa slovo po slovo),
  2. svakom delu teksta vraća font koji ima u PDF-u (podebljan/kurziv iz samog fonta),
  3. uklanja Word-ovo veštačko suženje/razvlačenje tamo gde je vraćen pravi font,
  4. ugrađuje fontove iz PDF-a u .docx (word/fonts/*.odttf, zamaskirani po ECMA-376),

pa dokument izgleda kao original i na računaru koji te fontove nema.
"""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import uuid
import zipfile
from collections import Counter, defaultdict
from difflib import SequenceMatcher

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
FONT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
FONT_TABLE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable"
ODTTF_TYPE = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
NGRAM = 8

_LIGATURES = {"ﬀ": "ff", "ﬁ": "fi", "ﬂ": "fl", "ﬃ": "ffi", "ﬄ": "ffl", "­": ""}


def _w(tag):
    return f"{{{W}}}{tag}"


# ---------------------------------------------------------------------- tekst iz PDF-a

class _PdfText:
    """Sav tekst iz PDF-a kao niz slova bez razmaka, uz font svakog slova."""

    def __init__(self, doc):
        chars, fonts = [], []
        for page in doc:
            for b in page.get_text("dict")["blocks"]:
                for ln in b.get("lines", []):
                    for s in ln["spans"]:
                        for ch in _norm(s["text"]):
                            chars.append(ch)
                            fonts.append((s["font"], s["flags"]))
        self.text = "".join(chars)
        self.fonts = fonts
        self.index: dict[str, list[int]] = defaultdict(list)
        for i in range(0, max(0, len(self.text) - NGRAM + 1)):
            self.index[self.text[i:i + NGRAM]].append(i)

    def locate(self, para: str) -> int | None:
        """Početak pasusa u tekstu PDF-a (glasanje n-gramima), ili None."""
        votes: Counter = Counter()
        step = max(1, len(para) // 40)
        for i in range(0, len(para) - NGRAM + 1, step):
            hits = self.index.get(para[i:i + NGRAM])
            if hits:
                for h in hits[:50]:
                    votes[h - i] += 1
        if not votes:
            return None
        start, n = votes.most_common(1)[0]
        return start if n >= 1 else None


def _norm(text: str) -> str:
    out = []
    for ch in text:
        ch = _LIGATURES.get(ch, ch)
        out.extend(c for c in ch if not c.isspace())
    return "".join(out)


# ---------------------------------------------------------------------- glavni posao

def apply(docx_path, pdf_path, fonts=None) -> dict:
    """Vraća originalne fontove u .docx i ugrađuje ih. Izveštaj: koliko runova je
    promenjeno i koji fontovi su ugrađeni."""
    import pymupdf
    from lxml import etree

    import pdf_fonts
    import pdf_pptx

    report = {"runs": 0, "embedded": []}
    with pymupdf.open(str(pdf_path)) as doc:
        if fonts is None:
            fonts = pdf_pptx._Fonts()
        faces = pdf_fonts.collect(doc, skip=lambda n: bool(fonts.installed(n)))
        pdf_text = _PdfText(doc)
        try:
            fonts.faces = faces
            fonts.calibrate(doc)
        except Exception:
            pass
    if not pdf_text.text:
        return report

    with zipfile.ZipFile(docx_path) as z:
        files = {n: z.read(n) for n in z.namelist()}

    parts = [n for n in files if re.match(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$", n)]
    used_faces: dict[tuple, object] = {}
    for name in parts:
        root = etree.fromstring(files[name])
        changed = _fix_part(root, pdf_text, faces, fonts, used_faces, report)
        if changed:
            files[name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    if used_faces:
        _embed(files, list(used_faces.values()))
        report["embedded"] = sorted({f.family for f in used_faces.values()})
    _write(docx_path, files)
    return report


def _family_for(pdf_name: str, flags: int, faces, fonts):
    """(porodica, bold, italic, face ili None) za font iz PDF-a."""
    import pdf_fonts

    key = pdf_fonts.split_name(pdf_name)
    face = faces.get(key)
    if face is not None:
        face = word_face(face)
        return face.family, False, False, face
    installed = fonts.installed(pdf_name)
    low = pdf_name.lower()
    bold = bool(flags & 16) or "bold" in low or "black" in low or "heavy" in low
    italic = bool(flags & 2) or "italic" in low or "oblique" in low
    if installed:
        return installed, bold, italic, None
    return fonts.family(pdf_name, flags, bold), bold, italic, None


def _fix_part(root, pdf_text, faces, fonts, used_faces, report) -> bool:
    changed = False
    for p in root.iter(_w("p")):
        runs = [r for r in p.iter(_w("r")) if r.getparent() is not None]
        # samo runovi koji su direktno u ovom pasusu (ne u ugnježdenom okviru za tekst)
        runs = [r for r in runs if _owner_p(r) is p]
        texts = ["".join(t.text or "" for t in r.iter(_w("t"))) for r in runs]
        para = _norm("".join(texts))
        if len(para) < 2:
            continue
        start = pdf_text.locate(para) if len(para) >= NGRAM else _short_locate(pdf_text, para)
        if start is None:
            continue
        lo = max(0, start - 8)
        window = pdf_text.text[lo:start + len(para) + 8]
        sm = SequenceMatcher(None, para, window, autojunk=False)
        mapping = {}
        for a, b, n in sm.get_matching_blocks():
            for k in range(n):
                mapping[a + k] = lo + b + k
        if len(mapping) < 0.6 * len(para):
            continue                                  # pasus nije pouzdano pronađen
        pos = 0
        decided = []
        for r, t in zip(runs, texts):
            nt = _norm(t)
            idxs = [mapping[pos + k] for k in range(len(nt)) if pos + k in mapping]
            pos += len(nt)
            decided.append(Counter(pdf_text.fonts[i] for i in idxs).most_common(1)[0][0] if idxs else None)
        last = next((f for f in decided if f), None)
        for k, f in enumerate(decided):              # razmaci i neupareni: font prethodnog/sledećeg runa
            if f is None:
                decided[k] = last
            else:
                last = f
        for r, t, pdf_font in zip(runs, texts, decided):
            if pdf_font is None:
                continue
            family, bold, italic, face = _family_for(pdf_font[0], pdf_font[1], faces, fonts)
            if face is not None and not face.covers(t.replace("\t", "")):
                continue                              # slovo kog nema u fontu iz PDF-a
            if _set_font(r, family, bold, italic, exact=face is not None):
                changed = True
                report["runs"] += 1
            if face is not None:
                used_faces[face.family] = face
    return changed


_WORD_FACES: dict = {}


def word_face(face):
    """Word ne koristi ugrađen podebljan/kurzivni font iz mesta embedBold/embedItalic, nego
    sam podeblja običan (deblja slova). Zato svaki stil ide kao zasebna porodica u mestu
    embedRegular („DIN Condensed Bold“), a tekst nije označen kao podebljan."""
    if not face.bold and not face.italic:
        return face
    key = id(face)
    if key in _WORD_FACES:
        return _WORD_FACES[key]
    import io

    from fontTools.ttLib import TTFont

    import pdf_fonts

    style = ("Bold " if face.bold else "") + ("Italic" if face.italic else "")
    family = f"{face.family} {style.strip()}"
    tt = TTFont(io.BytesIO(face.data))
    for rec in tt["name"].names:
        if rec.nameID in (1, 4, 16):
            rec.string = family
        elif rec.nameID == 2:
            rec.string = "Regular"
    tt["OS/2"].fsSelection = 0x40
    tt["head"].macStyle = 0
    buf = io.BytesIO()
    tt.save(buf)
    out = pdf_fonts.EmbeddedFace(family, False, False, buf.getvalue(), face.ps_name,
                                 cmap=face.cmap, advances=face.advances, upm=face.upm)
    _WORD_FACES[key] = out
    return out


def _short_locate(pdf_text, para):
    i = pdf_text.text.find(para)
    return i if i >= 0 else None


def _owner_p(r):
    el = r.getparent()
    while el is not None and el.tag != _w("p"):
        el = el.getparent()
    return el


def _set_font(r, family, bold, italic, exact) -> bool:
    """Postavi font runa; kod tačnog (ugrađenog) fonta skini Word-ovo suženje i razmak."""
    from lxml import etree

    rpr = r.find(_w("rPr"))
    if rpr is None:
        rpr = etree.Element(_w("rPr"))
        r.insert(0, rpr)
    fonts_el = rpr.find(_w("rFonts"))
    current = fonts_el.get(_w("ascii")) if fonts_el is not None else None
    if current == family and not exact:
        return False
    if fonts_el is None:
        fonts_el = etree.Element(_w("rFonts"))
        rpr.insert(_rpr_pos(rpr, "rFonts"), fonts_el)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts_el.attrib.pop(_w(attr), None)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        fonts_el.set(_w(attr), family)
    for tag, on in (("b", bold), ("i", italic)):
        el = rpr.find(_w(tag))
        if on and el is None:
            rpr.insert(_rpr_pos(rpr, tag), etree.Element(_w(tag)))
        elif not on and el is not None:
            rpr.remove(el)
    if exact:
        for tag in ("w", "spacing"):
            el = rpr.find(_w(tag))
            if el is not None:
                rpr.remove(el)
    return True


# redosled elemenata u w:rPr (CT_RPr) — Word odbija dokument kad je redosled pogrešan
_RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
              "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
              "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
              "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]


def _rpr_pos(rpr, tag) -> int:
    want = _RPR_ORDER.index(tag)
    for i, child in enumerate(rpr):
        name = child.tag.split("}")[-1]
        if name in _RPR_ORDER and _RPR_ORDER.index(name) > want:
            return i
    return len(rpr)


# ---------------------------------------------------------------------- ugrađivanje fontova

def _obfuscate(data: bytes, guid: str) -> bytes:
    """ECMA-376 deo 1, 17.8.1: prva 32 bajta fonta XOR ključem iz GUID-a (obrnut redosled)."""
    hexs = guid.strip("{}").replace("-", "")
    key = bytes(int(hexs[i:i + 2], 16) for i in range(30, -1, -2))
    head = bytes(b ^ key[i % 16] for i, b in enumerate(data[:32]))
    return head + data[32:]


_SLOTS = {(False, False): "embedRegular", (True, False): "embedBold", (False, True): "embedItalic",
          (True, True): "embedBoldItalic"}


def _embed(files: dict, faces: list):
    from lxml import etree

    # [Content_Types].xml
    ct = etree.fromstring(files["[Content_Types].xml"])
    if not any(d.get("Extension") == "odttf" for d in ct):
        d = etree.SubElement(ct, f"{{{CT}}}Default")
        d.set("Extension", "odttf")
        d.set("ContentType", ODTTF_TYPE)
    files["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    # fontTable.xml (+ rels)
    ft_name = "word/fontTable.xml"
    if ft_name not in files:
        files[ft_name] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                          f'<w:fonts xmlns:w="{W}" xmlns:r="{R}"/>').encode()
        _add_rel(files, "word/_rels/document.xml.rels", FONT_TABLE_REL, "fontTable.xml")
    ft = etree.fromstring(files[ft_name])
    rels_name = "word/_rels/fontTable.xml.rels"
    if rels_name not in files:
        files[rels_name] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                            f'<Relationships xmlns="{PKG_REL}"/>').encode()
    rels = etree.fromstring(files[rels_name])
    used_ids = {r.get("Id") for r in rels}
    by_family: dict[str, list] = defaultdict(list)
    for f in faces:
        by_family[f.family].append(f)
    n = sum(1 for k in files if k.startswith("word/fonts/"))
    for family, fl in by_family.items():
        font_el = next((f for f in ft.findall(_w("font")) if f.get(_w("name")) == family), None)
        if font_el is None:
            font_el = etree.SubElement(ft, _w("font"))
            font_el.set(_w("name"), family)
        # isti oblik kao kad Word sam ugrađuje font: panose1, charset, family, pitch, sig, embed*
        for c in list(font_el):
            font_el.remove(c)
        panose, sig = _os2_info(fl[0].data)
        etree.SubElement(font_el, _w("panose1")).set(_w("val"), panose)
        etree.SubElement(font_el, _w("charset")).set(_w("val"), "00")
        etree.SubElement(font_el, _w("family")).set(_w("val"), "auto")
        etree.SubElement(font_el, _w("pitch")).set(_w("val"), "variable")
        s_el = etree.SubElement(font_el, _w("sig"))
        for k, v in sig.items():
            s_el.set(_w(k), v)
        for old in [c for c in font_el if c.tag.split("}")[-1].startswith("embed")]:
            font_el.remove(old)
        for slot in ("embedRegular", "embedBold", "embedItalic", "embedBoldItalic"):
            face = next((f for f in fl if _SLOTS[(f.bold, f.italic)] == slot), None)
            if face is None:
                continue
            n += 1
            guid = "{" + str(uuid.uuid4()).upper() + "}"
            part = f"word/fonts/font{n}.odttf"
            files[part] = _obfuscate(face.data, guid)
            rid = 1
            while f"rIdKF{rid}" in used_ids:
                rid += 1
            rid = f"rIdKF{rid}"
            used_ids.add(rid)
            rel = etree.SubElement(rels, f"{{{PKG_REL}}}Relationship")
            rel.set("Id", rid)
            rel.set("Type", FONT_REL)
            rel.set("Target", f"fonts/font{n}.odttf")
            emb = etree.SubElement(font_el, _w(slot))
            emb.set(f"{{{R}}}id", rid)
            emb.set(_w("fontKey"), guid)
    files[ft_name] = etree.tostring(ft, xml_declaration=True, encoding="UTF-8", standalone=True)
    files[rels_name] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # settings.xml: ugrađeni fontovi se koriste i čuvaju
    st_name = "word/settings.xml"
    if st_name in files:
        st = etree.fromstring(files[st_name])
        if st.find(_w("embedTrueTypeFonts")) is None:
            # u CT_Settings dolazi posle writeProtection/view/zoom/removePersonalInformation/removeDateAndTime/doNotDisplayPageBoundaries/displayBackgroundShape/printPostScriptOverText/printFractionalCharacterWidth/printFormsData
            el = etree.Element(_w("embedTrueTypeFonts"))
            before = {"writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
                      "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
                      "printFractionalCharacterWidth", "printFormsData"}
            pos = 0
            for i, c in enumerate(st):
                if c.tag.split("}")[-1] in before:
                    pos = i + 1
            st.insert(pos, el)
            files[st_name] = etree.tostring(st, xml_declaration=True, encoding="UTF-8", standalone=True)


def _os2_info(data: bytes) -> tuple[str, dict]:
    import io

    from fontTools.ttLib import TTFont

    os2 = TTFont(io.BytesIO(data))["OS/2"]
    p = os2.panose
    panose = "".join(f"{v:02X}" for v in (p.bFamilyType, p.bSerifStyle, p.bWeight, p.bProportion, p.bContrast,
                                            p.bStrokeVariation, p.bArmStyle, p.bLetterForm, p.bMidline, p.bXHeight))
    sig = {"usb0": f"{os2.ulUnicodeRange1:08X}", "usb1": f"{os2.ulUnicodeRange2:08X}",
           "usb2": f"{os2.ulUnicodeRange3:08X}", "usb3": f"{os2.ulUnicodeRange4:08X}",
           "csb0": f"{getattr(os2, 'ulCodePageRange1', 1):08X}", "csb1": f"{getattr(os2, 'ulCodePageRange2', 0):08X}"}
    return panose, sig


def _add_rel(files, rels_name, rel_type, target):
    from lxml import etree

    rels = etree.fromstring(files[rels_name])
    ids = {r.get("Id") for r in rels}
    i = 1
    while f"rIdKFT{i}" in ids:
        i += 1
    rel = etree.SubElement(rels, f"{{{PKG_REL}}}Relationship")
    rel.set("Id", f"rIdKFT{i}")
    rel.set("Type", rel_type)
    rel.set("Target", target)
    files[rels_name] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)


def _write(path, files: dict):
    fd, tmp = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(os.path.abspath(str(path))))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            # [Content_Types].xml mora biti prvi
            order = ["[Content_Types].xml"] + [n for n in files if n != "[Content_Types].xml"]
            for name in order:
                z.writestr(name, files[name])
        shutil.move(tmp, str(path))
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
