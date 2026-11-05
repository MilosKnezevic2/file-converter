"""Podešavanja izlaza: ime izlaznog fajla, šta kad fajl već postoji, kvalitet i
PDF/A za Office → PDF i šta se radi posle konverzije.

    opts = OutputOptions.from_settings(load_settings())
    name = render_name(src, "pdf", opts, n=3)            # „Izveštaj_PDF.pdf“
    dst = resolve_destination(folder, name, opts)         # Path ili None = preskoči
    export = pdf_exporter(converter.WORD, opts)           # export(session, src, dst)

Modul ne uvozi converter na vrhu (converter uvozi ovaj modul), pa sve što iz
njega treba uvozi tek unutar funkcija.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import uuid
from dataclasses import asdict, dataclass, fields
from datetime import datetime, timezone
from pathlib import Path

from i18n import t

FIELDS = ("ime", "format", "datum", "vreme", "brojac", "ext")
# Engleska imena polja (interfejs na engleskom); šablon sme da koristi oba
FIELD_ALIASES = {"name": "ime", "date": "datum", "time": "vreme", "counter": "brojac"}
_EN_FIELDS = {v: k for k, v in FIELD_ALIASES.items()}
PRESETS = ("{ime}", "{ime}_{format}", "{datum}_{ime}")
CONFLICTS = ("broj", "prepisi", "preskoci", "pitaj")
QUALITIES = ("stampa", "velicina")
OPEN_LIMIT = 5        # više rezultata od ovoga: umesto fajlova otvara se fascikla
MAX_STEM = 180        # ime bez ekstenzije; ostaje mesta za „ (12)“ i ekstenziju (limit je 255)

_FORMAT_LABELS = {"pdf": "PDF", "docx": "Word", "pptx": "PowerPoint", "xlsx": "Excel"}
_FIELD = re.compile(r"\{(\w+)(?::([^{}]*))?\}")
_BAD_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = re.compile(r"^(con|prn|aux|nul|com[0-9¹²³]|lpt[0-9¹²³])(\..*)?$", re.I)

# Ključevi u podesavanja.json
_KEYS = {
    "name_template": "izlaz_sablon",
    "conflict": "izlaz_sukob",
    "pdf_quality": "izlaz_pdf_kvalitet",
    "pdf_a": "izlaz_pdf_a",
    "open_result": "izlaz_otvori_rezultat",
    "open_folder_after": "izlaz_otvori_fasciklu",
    "keep_dates": "izlaz_zadrzi_datume",
}


class Skipped(Exception):
    """Fajl nije konvertovan jer izlaz već postoji, a izabrano je „Preskoči“."""


@dataclass
class OutputOptions:
    name_template: str = "{ime}"
    conflict: str = "broj"          # broj | prepisi | preskoci | pitaj
    pdf_quality: str = "stampa"     # stampa | velicina
    pdf_a: bool = False
    open_result: bool = False
    open_folder_after: bool = False
    keep_dates: bool = False

    @classmethod
    def from_settings(cls, s: dict) -> "OutputOptions":
        o = cls()
        for f in fields(cls):
            val = s.get(_KEYS[f.name])
            if isinstance(val, type(getattr(o, f.name))):
                setattr(o, f.name, val)
        if o.conflict not in CONFLICTS:
            o.conflict = "broj"
        if o.pdf_quality not in QUALITIES:
            o.pdf_quality = "stampa"
        if validate_template(o.name_template):
            o.name_template = "{ime}"
        return o

    def to_settings(self) -> dict:
        return {_KEYS[k]: v for k, v in asdict(self).items()}


# ---------------------------------------------------------------- ime izlaza

def _canon(name: str) -> str:
    return FIELD_ALIASES.get(name, name)


def _english() -> bool:
    import i18n

    return i18n.language() != i18n.SR


def field_label(name: str) -> str:
    """Ime polja kako ga korisnik vidi (na engleskom {name}, {date}…)."""
    return _EN_FIELDS.get(name, name) if _english() else name


def _f(name: str, spec: str | None = None) -> str:
    """„{ime}“ / „{name}“ za poruke (polje na jeziku interfejsa)."""
    return "{" + field_label(name) + (":" + spec if spec else "") + "}"


def fields_help() -> str:
    """Objašnjenje polja šablona za podešavanja, sa imenima polja na jeziku interfejsa."""
    return t("{a} ime originala · {b} PDF, Word… · {c} ekstenzija originala · {d} · {e} · "
             "{f} redni broj u seriji (npr. {g})", a=_f("ime"), b=_f("format"), c=_f("ext"), d=_f("datum"),
             e=_f("vreme"), f=_f("brojac"), g=_f("brojac", "03"))


def localize_template(template: str) -> str:
    """Šablon sa imenima polja na jeziku interfejsa (za prikaz u podešavanjima)."""
    def sub(m):
        name = _canon(m.group(1))
        if name not in FIELDS:
            return m.group(0)
        return "{" + field_label(name) + (":" + m.group(2) if m.group(2) is not None else "") + "}"

    return _FIELD.sub(sub, template)


def validate_template(template: str) -> str | None:
    """Poruka o grešci ili None ako je šablon ispravan."""
    if not template.strip():
        return t("Šablon imena ne sme biti prazan.")
    for m in _FIELD.finditer(template):
        name = _canon(m.group(1))
        if name not in FIELDS:
            return t("Nepoznato polje {{{name}}}. Dozvoljena su: {fields}.", name=m.group(1),
                     fields=", ".join("{" + field_label(f) + "}" for f in FIELDS))
        if name == "brojac" and m.group(2) and not re.fullmatch(r"\d{1,2}d?", m.group(2)):
            return t("Za {polje} je dozvoljen samo broj cifara, npr. {primer}.", polje=_f("brojac"),
                     primer=_f("brojac", "03"))
        if name in ("ime", "format", "ext") and m.group(2) is not None:
            return t("Polje {{{name}}} nema dodatna podešavanja posle dvotačke.", name=m.group(1))
    rest = _FIELD.sub("", template)
    if "{" in rest or "}" in rest:
        return t("Vitičaste zagrade moraju da okružuju ime polja, npr. {primer}.", primer=_f("ime"))
    used = {_canon(m.group(1)) for m in _FIELD.finditer(template)}
    if not used & {"ime", "brojac", "vreme"}:
        return t("Šablon bez {a}, {b} ili {c} daje isto ime svim fajlovima.", a=_f("ime"), b=_f("brojac"),
                 c=_f("vreme"))
    return None


def safe_filename(stem: str, fallback: str = "fajl") -> str:
    """Ime koje Windows prihvata: bez zabranjenih znakova, rezervisanih imena i
    tačaka/razmaka na kraju, najviše MAX_STEM znakova."""
    stem = _BAD_CHARS.sub("_", stem)
    stem = re.sub(r"\s+", " ", stem).strip()
    stem = stem[:MAX_STEM].rstrip(" .")
    if not stem.strip("_ "):
        stem = fallback
    if _RESERVED.match(stem):
        stem = "_" + stem
    return stem


def render_name(src: str | Path, target: str, opts: OutputOptions, n: int = 1,
                now: datetime | None = None) -> str:
    """Ime izlaznog fajla (sa ekstenzijom cilja) po šablonu iz opts."""
    src = Path(src)
    now = now or datetime.now()
    labels = {**_FORMAT_LABELS, **getattr(sys.modules.get("converter"), "TARGET_LABELS", {})}

    def field(m: re.Match) -> str:
        name, spec = _canon(m.group(1)), m.group(2)
        try:
            if name == "ime":
                return src.stem
            if name == "format":
                return labels.get(target, target.upper())
            if name == "ext":
                return src.suffix.lstrip(".").lower()
            if name == "datum":
                return now.strftime(spec or "%Y-%m-%d")
            if name == "vreme":
                return now.strftime(spec or "%H-%M")
            if name == "brojac":
                digits = re.sub(r"\D", "", spec or "")
                return str(n).zfill(int(digits)) if digits else str(n)
        except (ValueError, TypeError):
            pass
        return m.group(0)

    template = opts.name_template if not validate_template(opts.name_template) else "{ime}"
    stem = safe_filename(_FIELD.sub(field, template), fallback=safe_filename(src.stem))
    return f"{stem}.{target}"


# ---------------------------------------------------------------- odredište

def _long(path: Path) -> str:
    s = str(path)
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


def _exists(path: Path) -> bool:
    return os.path.lexists(_long(path))


def numbered(path: Path, reserved: set | None = None) -> Path:
    """„ime (1).pdf“, „ime (2).pdf“… prvo slobodno ime."""
    taken = lambda p: _exists(p) or (reserved is not None and p in reserved)
    if not taken(path):
        return path
    n = 1
    while taken(cand := path.with_name(f"{path.stem} ({n}){path.suffix}")):
        n += 1
    return cand


def resolve_destination(folder: str | Path, name: str, opts: OutputOptions, ask=None,
                        reserved: set | None = None) -> Path | None:
    """Putanja izlaza ili None kad fajl treba preskočiti.

    ask(path) -> 'broj' | 'prepisi' | 'preskoci' zove se za „pitaj“ (bez ask: 'broj').
    reserved: putanje koje je ova serija već napravila; one se nikad ne prepisuju,
    pa dva izvora sa istim imenom ne gaze jedan drugog. Dobijena putanja se dodaje u njega."""
    path = Path(folder) / name
    if (reserved is not None and path in reserved) or os.path.isdir(_long(path)):
        path = numbered(path, reserved)
    elif _exists(path):
        choice = opts.conflict
        if choice == "pitaj":
            choice = ask(path) if ask else "broj"
        if choice not in ("broj", "prepisi"):
            return None   # „preskoči“ ili dijalog zatvoren bez odgovora
        if choice == "broj":
            path = numbered(path, reserved)
    if reserved is not None:
        reserved.add(path)
    return path


def remembering(asker):
    """Pravi ask(path) za resolve_destination od asker(path) -> (izbor, primeni_na_sve).
    Kad korisnik štiklira „primeni na sve“, ostatak serije ga više ne pita."""
    memo: dict[str, str] = {}

    def ask(path: Path) -> str:
        if "all" in memo:
            return memo["all"]
        choice, apply_all = asker(path)
        if apply_all and choice:
            memo["all"] = choice
        return choice

    return ask


def work_path(dst: Path) -> Path:
    """Gde konverzija piše. Postojeći fajl koji se prepisuje ostaje netaknut dok
    novi nije gotov (greška ga ne sme obrisati); vidi finalize()."""
    if not _exists(dst):
        return dst
    return dst.with_name(f"~kf{uuid.uuid4().hex[:8]}{dst.suffix}")


def finalize(work: Path, dst: Path) -> Path:
    if work != dst:
        os.replace(_long(work), _long(dst))
    return dst


# ---------------------------------------------------------------- PDF opcije

# Word: wdExportOptimizeForPrint = 0, wdExportOptimizeForOnScreen = 1
# PowerPoint: ppFixedFormatIntentPrint = 2, ppFixedFormatIntentScreen = 1
# Excel: xlQualityStandard = 0, xlQualityMinimum = 1; Excel nema PDF/A u COM-u
def apply_pdf_options(app: str, opts: OutputOptions) -> dict:
    """Imenovani argumenti za ExportAsFixedFormat date Office aplikacije."""
    small = opts.pdf_quality == "velicina"
    if app == "Word":
        return {"OptimizeFor": 1 if small else 0, "UseISO19005_1": bool(opts.pdf_a)}
    if app == "PowerPoint":
        return {"Intent": 1 if small else 2, "UseISO19005_1": bool(opts.pdf_a)}
    if app == "Excel":
        return {"Quality": 1 if small else 0}
    raise ValueError(app)


def word_to_pdf(session, src: Path, dst: Path, opts: OutputOptions):
    from converter import retry

    word = session.app("Word")
    doc = retry(lambda: word.Documents.Open(
        str(src), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False,
        PasswordDocument="", Visible=False,
    ))
    try:
        retry(lambda: doc.ExportAsFixedFormat(
            OutputFileName=str(dst), ExportFormat=17, OpenAfterExport=False,  # 17 = PDF
            CreateBookmarks=1, DocStructureTags=True, **apply_pdf_options("Word", opts),
        ))
    finally:
        retry(lambda: doc.Close(SaveChanges=0))


def ppt_to_pdf(session, src: Path, dst: Path, opts: OutputOptions):
    """ExportAsFixedFormat umesto SaveAs(…, 32): samo on prima kvalitet i PDF/A.
    PrintRange=None je obavezan, inače pywin32 javlja „Type mismatch“."""
    from converter import retry

    ppt = session.app("PowerPoint")
    pres = retry(lambda: ppt.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False))
    try:
        retry(lambda: pres.ExportAsFixedFormat(
            str(dst), 2, PrintRange=None, OutputType=1, PrintHiddenSlides=False,  # 2 = PDF, 1 = slajdovi
            IncludeDocProperties=True, DocStructureTags=True, BitmapMissingFonts=True,
            **apply_pdf_options("PowerPoint", opts),
        ))
    finally:
        retry(lambda: pres.Close())


def excel_to_pdf(session, src: Path, dst: Path, opts: OutputOptions):
    from applog import log
    from converter import _with_pdf_printer, retry

    excel = session.app("Excel")
    wb = retry(lambda: excel.Workbooks.Open(str(src), UpdateLinks=0, ReadOnly=True, Password="", AddToMru=False))
    quality = apply_pdf_options("Excel", opts)["Quality"]
    try:
        _with_pdf_printer(excel, lambda: retry(lambda: wb.ExportAsFixedFormat(0, str(dst), quality)))
    finally:
        retry(lambda: wb.Close(SaveChanges=False))
    if opts.pdf_a and not make_pdfa(dst):
        log.info("PDF/A nije moguć za %s (fontovi nisu ugrađeni); ostaje običan PDF", src)


def pdf_exporter(kind: str, opts: OutputOptions):
    """fn(session, src, dst) za converter._via_temp_copy; kind je converter.WORD/PPT/EXCEL."""
    fn = {"docx": word_to_pdf, "pptx": ppt_to_pdf, "xlsx": excel_to_pdf}[kind]
    return lambda session, src, dst: fn(session, src, dst, opts)


# ---------------------------------------------------------------- PDF/A za Excel

_SRGB_WIN = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32/spool/drivers/color/sRGB Color Space Profile.icm"


def _srgb_icc() -> bytes:
    try:
        return _SRGB_WIN.read_bytes()
    except OSError:
        from PIL import ImageCms

        return ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()


def _xmp_date(pdf_date: str) -> str | None:
    m = re.match(r"D:(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)([Z+-])?(\d\d)?'?(\d\d)?", pdf_date or "")
    if not m:
        return None
    y, mo, d, h, mi, s, sign, tzh, tzm = m.groups()
    tz = "Z" if sign in (None, "Z") else f"{sign}{tzh or '00'}:{tzm or '00'}"
    return f"{y}-{mo}-{d}T{h}:{mi}:{s}{tz}"


def _esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _xmp(meta: dict, part: int, conformance: str) -> str:
    rows = []
    if meta.get("producer"):
        rows.append(f"<pdf:Producer>{_esc(meta['producer'])}</pdf:Producer>")
    if meta.get("keywords"):
        rows.append(f"<pdf:Keywords>{_esc(meta['keywords'])}</pdf:Keywords>")
    if meta.get("creator"):
        rows.append(f"<xmp:CreatorTool>{_esc(meta['creator'])}</xmp:CreatorTool>")
    for key, tag in (("creationDate", "xmp:CreateDate"), ("modDate", "xmp:ModifyDate")):
        if d := _xmp_date(meta.get(key, "")):
            rows.append(f"<{tag}>{d}</{tag}>")
    if meta.get("title"):
        rows.append(f'<dc:title><rdf:Alt><rdf:li xml:lang="x-default">{_esc(meta["title"])}</rdf:li></rdf:Alt></dc:title>')
    if meta.get("author"):
        rows.append(f"<dc:creator><rdf:Seq><rdf:li>{_esc(meta['author'])}</rdf:li></rdf:Seq></dc:creator>")
    if meta.get("subject"):
        rows.append(f'<dc:description><rdf:Alt><rdf:li xml:lang="x-default">{_esc(meta["subject"])}'
                    f"</rdf:li></rdf:Alt></dc:description>")
    doc_id = f"uuid:{uuid.uuid4()}"
    rows += [f"<xmpMM:DocumentID>{doc_id}</xmpMM:DocumentID>", f"<xmpMM:InstanceID>{doc_id}</xmpMM:InstanceID>",
             f"<pdfaid:part>{part}</pdfaid:part>", f"<pdfaid:conformance>{conformance}</pdfaid:conformance>"]
    return ('<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>'
            '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            '<rdf:Description rdf:about="" xmlns:pdf="http://ns.adobe.com/pdf/1.3/" '
            'xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">'
            + "".join(rows) + "</rdf:Description></rdf:RDF></x:xmpmeta>"
            + "\n" + (" " * 99 + "\n") * 20 + '<?xpacket end="w"?>')


def make_pdfa(path: Path) -> bool:
    """Naknadna obrada u PDF/A-2b (Excel ga ne pravi sam): sRGB OutputIntent, XMP sa
    pdfaid oznakom usklađen sa Info rečnikom, štampanje anotacija, bez Interpolate.
    Ako neki font nije ugrađen, PDF/A nije moguć: fajl ostaje kakav je i vraća False.
    Ovo nije provereno validatorom (veraPDF), samo ovde navedeni uslovi."""
    import pymupdf

    path = Path(path)
    doc = pymupdf.open(path)
    try:
        if doc.needs_pass or doc.is_encrypted:
            return False
        for page in doc:
            for xref, ext, ftype, *_ in page.get_fonts(full=True):
                if ext == "n/a" and ftype != "Type3":
                    return False
        cat = doc.pdf_catalog()
        icc = doc.get_new_xref()
        doc.update_object(icc, "<< /N 3 >>")
        doc.update_stream(icc, _srgb_icc(), compress=True)
        intent = doc.get_new_xref()
        doc.update_object(intent, "<< /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB IEC61966-2.1)"
                                  f" /RegistryName (http://www.color.org) /Info (sRGB IEC61966-2.1) /DestOutputProfile {icc} 0 R >>")
        doc.xref_set_key(cat, "OutputIntents", f"[{intent} 0 R]")
        for page in doc:
            for xref, subtype, *_ in page.annot_xrefs():
                if subtype != pymupdf.PDF_ANNOT_POPUP:
                    doc.xref_set_key(xref, "F", "4")   # 4 = Print
        for xref in range(1, doc.xref_length()):
            try:
                if doc.xref_get_key(xref, "Interpolate")[1] == "true":
                    doc.xref_set_key(xref, "Interpolate", "false")
            except Exception:
                continue
        doc.set_xml_metadata(_xmp(doc.metadata, 2, "B"))
        tmp = path.with_name(f"~kf{uuid.uuid4().hex[:8]}.pdf")
        doc.save(_long(tmp), garbage=1, deflate=False)
    finally:
        doc.close()
    os.replace(_long(tmp), _long(path))
    return True


def pdfa_info(path: str | Path) -> tuple[str, str] | None:
    """(deo, usaglašenost) iz XMP pdfaid oznake, npr. ('3', 'A'), ili None."""
    import pymupdf

    with pymupdf.open(path) as doc:
        xmp = doc.get_xml_metadata() or ""
    part = re.search(r"pdfaid:part(?:>|=[\"'])\s*(\d)", xmp)
    conf = re.search(r"pdfaid:conformance(?:>|=[\"'])\s*([A-Za-z])", xmp)
    return (part.group(1), conf.group(1).upper() if conf else "") if part else None


# ---------------------------------------------------------------- posle konverzije

def after_file(src: Path, dst: Path, opts: OutputOptions):
    """Posle uspešne konverzije jednog fajla (pozadinski thread je u redu)."""
    if not opts.keep_dates:
        return
    st = os.stat(_long(src))
    os.utime(_long(dst), (st.st_atime, st.st_mtime))
    try:
        import pywintypes
        import win32file

        h = win32file.CreateFile(_long(dst), 0x0100, 0, None, 3, 0x80, None)  # FILE_WRITE_ATTRIBUTES, OPEN_EXISTING
        try:
            created = pywintypes.Time(datetime.fromtimestamp(st.st_birthtime, timezone.utc))
            win32file.SetFileTime(h, created, None, None, UTCTimes=True)
        finally:
            h.Close()
    except Exception:
        pass   # datum izmene je bitniji i već je postavljen


def _startfile(path: Path):
    os.startfile(_long(path))


def _reveal(path: Path):
    subprocess.Popen(["explorer", "/select,", str(path)])


def after_batch(results: list[Path], opts: OutputOptions, open_file=_startfile, reveal=_reveal) -> list[tuple]:
    """Na kraju serije (glavni thread). Vraća šta je urađeno: [('open'|'folder', putanja)]."""
    results = [Path(r) for r in results if r]
    done: list[tuple] = []
    if not results:
        return done
    show_folders = opts.open_folder_after
    if opts.open_result:
        if len(results) <= OPEN_LIMIT:
            for r in results:
                open_file(r)
                done.append(("open", r))
        else:
            show_folders = True   # previše fajlova za otvaranje jedan po jedan
    if show_folders:
        last: dict[Path, Path] = {}
        for r in results:
            last[r.parent] = r
        for folder, r in list(last.items())[:3]:
            reveal(r)
            done.append(("folder", r))
    return done
