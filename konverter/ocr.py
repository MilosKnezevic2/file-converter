"""OCR za skenirane PDF-ove — lokalno, preko ugrađenog Windows OCR-a (Windows.Media.Ocr).

Strana koja je samo slika (sken) dobija tekstualni sloj. Postoje dva oblika sloja:

  * MODE_SEARCHABLE — originalna slika ostaje netaknuta, a preko nje ide nevidljiv
    tekst (render mode 3), reč po reč na tačnom mestu. To je klasičan „pretraživ PDF“;
    pdfplumber (Excel) i PDFium (beleške u PowerPointu „kao slike“) taj tekst čitaju.
  * MODE_EDITABLE — strana se pravi iznova: uspravna i ispravljena (iskošen ili
    postrance skeniran list), reči su vidljiv tekst u boji slova, linije tabela i okvira
    postaju vektorske linije, a ostatak slike (logo, pečat, fotografija) ide kao zasebne
    slike. Za Word, Excel i PowerPoint (izmenjivo).

Koji oblik koji cilj traži: mode_for(). Za konverziju: with for_target(...) as pdf.
Samostalno: py ocr.py --jezici | py ocr.py [--vidljiv] [--jezik sr-Latn-RS] ulaz.pdf [izlaz.pdf]
"""

from __future__ import annotations

import io
import math
import os
import re
import shutil
import statistics
import sys
import tempfile
import time
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from applog import log  # noqa: E402
from converter import EXCEL, PPT, PPT_EDITABLE, PPT_IMAGES, WORD, ConversionError  # noqa: E402
from i18n import t  # noqa: E402

MODE_SEARCHABLE, MODE_EDITABLE = "searchable", "editable"
DPI = 300                   # rezolucija za prepoznavanje
BACKGROUND_DPI = 200        # rezolucija slike koja ostaje ispod vidljivog teksta
MIN_TEXT_CHARS = 15         # manje od ovoliko pravih slova = strana nema tekst
STAMP_CHARS = 150           # do ovoliko slova u najviše STAMP_LINES redova: samo žig, broj strane ili „Scanned by…“
STAMP_LINES = 4
MIN_IMAGE_COVER = 0.5       # slika pokriva bar pola strane = sken
FONT_NAME = "kfocr"
_GOOD_WORD = re.compile(r"^[(\"„]?([^\W\d_]{2,}|[^\W\d_]|\d+([.,:/-]\d+)*)[)\".,:;!?“”%]*$")
_DESCENDERS = set("gjpqyQ,;()[]{}|/@$§ąęçşţ")   # slova koja idu ispod osnovne linije


class OcrError(ConversionError):
    pass


# Sigurnost OCR-a po strani, za kontrolu kvaliteta: ime fajla -> {strana: (prosek, [nesigurne reči])}
STATS: dict[str, dict[int, tuple[float, list[str]]]] = {}
LOW_CONF = 0.8
# Struktura strana posle OCR-a (doc_structure): {putanja PDF-a posle OCR-a: {strana: {...}}}, u poenima.
# Word (scan_docx) iz nje pravi tekući dokument sa pravim tabelama i jednačinama.
STRUCT: dict[str, dict[int, dict]] = {}


def stats_for(path) -> dict[int, tuple[float, list[str]]]:
    return STATS.get(Path(path).name, {})


def structure_for(path) -> dict[int, dict]:
    return STRUCT.get(str(Path(path)), {})


def _structure_on() -> bool:
    """Raspored/tabele/formule (doc_structure) — uz PP-OCR i modele strukture; KONVERTER_STRUKTURA=0 isključuje."""
    if os.environ.get("KONVERTER_STRUKTURA", "1") == "0" or not _paddle_ok():
        return False
    try:
        import doc_structure

        return doc_structure.available()
    except Exception:
        return False


@dataclass
class Word:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float


# ---------------------------------------------------------------- Windows OCR

def _winrt():
    try:
        from winrt.windows.foundation import AsyncStatus
        from winrt.windows.globalization import Language
        from winrt.windows.graphics.imaging import BitmapPixelFormat, SoftwareBitmap
        from winrt.windows.media.ocr import OcrEngine
    except Exception as e:  # paket fali ili Windows nema WinRT OCR
        raise OcrError(t("Windows OCR nije dostupan na ovom računaru, pa skenirani PDF ne može "
                         "da se pretvori u tekst.")) from e
    return OcrEngine, Language, SoftwareBitmap, BitmapPixelFormat, AsyncStatus


def _paddle_ok() -> bool:
    """PP-OCR (ocr_engine) ima modele i onnxruntime; KONVERTER_OCR=windows ga isključuje (testovi)."""
    if os.environ.get("KONVERTER_OCR", "").lower() == "windows":
        return False
    try:
        import numpy  # noqa: F401
        import ocr_models
        import onnxruntime  # noqa: F401
        from scipy import ndimage  # noqa: F401   (zapakovana aplikacija: proveri da je sve tu)

        if ocr_models.available():
            return True
        reason = f"nema modela u {ocr_models.model_dir()}"
    except Exception as e:
        reason = f"{type(e).__name__}: {e}"
    global _PADDLE_WARNED
    if not _PADDLE_WARNED:                 # jednom po pokretanju: zašto radi samo Windows OCR
        _PADDLE_WARNED = True
        log.warning("PP-OCR nije dostupan (%s); koristi se Windows OCR", reason)
    return False


_PADDLE_WARNED = False

PADDLE_LANGS = [("sr-Latn", "srpski (latinica)"), ("sr-Cyrl", "српски (ћирилица)"), ("en", "English"),
                ("de", "Deutsch"), ("hr", "hrvatski"), ("bs", "bosanski"), ("sl", "slovenščina"),  # i18n: ne
                ("fr", "français"), ("it", "italiano"), ("es", "español"), ("ru", "русский"),
                ("uk", "українська"), ("bg", "български"), ("mk", "македонски")]


def is_available() -> bool:
    if _paddle_ok():
        return True
    try:
        return bool(languages())
    except Exception:
        return False


def languages() -> list[tuple[str, str]]:
    """OCR jezici: sa PP-OCR modelima svi podržani (latinica i ćirilica uvek), inače
    instalirani jezici Windows OCR-a: [(oznaka, ime na tom jeziku)]."""
    if _paddle_ok():
        return list(PADDLE_LANGS)
    OcrEngine = _winrt()[0]
    return [(lang.language_tag, lang.native_name) for lang in OcrEngine.available_recognizer_languages]


def _paddle_lang_ok(lang: str | None) -> bool:
    if not lang or lang.lower() in ("auto", "sistem"):
        return True
    primary = lang.lower().replace("_", "-").split("-")[0]
    return primary in {code.lower().split("-")[0] for code, _ in PADDLE_LANGS}


def _engine(lang: str | None):
    if _paddle_ok():
        if not _paddle_lang_ok(lang):
            raise OcrError(t("OCR jezik „{lang}“ nije podržan.", lang=lang))
        try:
            import ocr_engine

            engine = ocr_engine.Engine(lang)
            log.info("OCR mehanizam: PP-OCR (%s)", lang or "auto")
            return engine
        except Exception:
            log.exception("PP-OCR nije mogao da se pokrene; koristim Windows OCR")
    return _windows_engine(lang)


def _windows_fallback(engine):
    """Windows OCR kao rezerva kad PP-OCR padne na strani (jednom napravljen po mehanizmu)."""
    if getattr(engine, "windows", None) is None:
        lang = None if engine.lang in ("", "auto") else engine.lang
        try:
            engine.windows = _windows_engine(lang)
        except OcrError:                 # npr. ćirilica nije instalirana u Windowsu
            engine.windows = _windows_engine(None)
    return engine.windows


def _windows_engine(lang: str | None):
    OcrEngine, Language = _winrt()[:2]
    if lang:
        try:
            language = Language(lang)
        except OSError:   # neispravna oznaka jezika
            language = None
        if language is None or not OcrEngine.is_language_supported(language):
            raise OcrError(t("OCR jezik „{lang}“ nije instaliran u Windowsu. Dodaj ga u Settings → "
                             "Time & language → Language (opcija „Optical character recognition“).",
                             lang=lang))
        engine = OcrEngine.try_create_from_language(language)
    else:
        engine = OcrEngine.try_create_from_user_profile_languages()
        if engine is None:
            available = list(OcrEngine.available_recognizer_languages)
            engine = OcrEngine.try_create_from_language(available[0]) if available else None
    if engine is None:
        raise OcrError(t("U Windowsu nije instaliran nijedan OCR jezik. Dodaj jezik u Settings → "
                         "Time & language → Language (opcija „Optical character recognition“)."))
    return engine


def _recognize(engine, gray) -> tuple[list[list[Word]], float]:
    """Prepoznaj sivu PIL sliku. Vraća redove reči (u pikselima) i ugao iskošenja."""
    if hasattr(engine, "recognize"):            # PP-OCR (ocr_engine.Engine)
        try:
            return engine.recognize(gray)
        except Exception:
            log.exception("PP-OCR nije uspeo na strani; koristim Windows OCR")
            return _recognize(_windows_fallback(engine), gray)
    _, _, SoftwareBitmap, BitmapPixelFormat, AsyncStatus = _winrt()
    bmp = SoftwareBitmap.create_copy_from_buffer(gray.tobytes(), BitmapPixelFormat.GRAY8, gray.width, gray.height)
    # Bez .get(): ono ne radi u STA thread-u, a radni thread aplikacije je STA zbog Office COM-a.
    op = engine.recognize_async(bmp)
    while op.status == AsyncStatus.STARTED:
        time.sleep(0.005)
    if op.status != AsyncStatus.COMPLETED:
        raise OcrError(t("Windows OCR nije uspeo da prepozna stranu."))
    result = op.get_results()
    lines = []
    for line in result.lines:
        words = []
        for w in line.words:
            r = w.bounding_rect
            if w.text.strip():
                words.append(Word(w.text, r.x, r.y, r.x + r.width, r.y + r.height))
        if words:
            lines.append(words)
    return lines, float(result.text_angle or 0.0)


# ---------------------------------------------------------------- da li treba OCR

def _visible_chars(page) -> int:
    return sum(len(span["chars"]) for span in page.get_texttrace()
               if span["type"] != 3 and span.get("opacity", 1) > 0)


def _text_stats(page, visible: bool) -> tuple[int, int]:
    """(broj slova, broj redova teksta); redovi po osnovnoj liniji i smeru."""
    chars, lines = 0, set()
    for span in page.get_texttrace():
        if visible and (span["type"] == 3 or span.get("opacity", 1) == 0):
            continue
        n = sum(1 for c in span["chars"] if not chr(c[0]).isspace())
        if n:
            chars += n
            x, y = span["chars"][0][2]
            lines.add((round(y / 4), tuple(round(v, 1) for v in span.get("dir", (1, 0)))))
    return chars, len(lines)


def _image_cover(page) -> float:
    import pymupdf

    rects = [pymupdf.Rect(i["bbox"]) & page.rect for i in page.get_image_info()]
    rects = [r for r in rects if not r.is_empty]
    if not rects:
        return 0.0
    box = rects[0]
    for r in rects[1:]:
        box |= r   # skener ponekad seče stranu u trake: gleda se ukupni okvir
    return box.get_area() / max(1.0, page.rect.get_area())


def page_needs_ocr(page, visible: bool = False) -> bool:
    """Strana bez stvarnog teksta, a sa slikom preko (skoro) cele strane.
    visible=True: i strana koja ima samo nevidljiv tekst (već „pretraživ PDF“)."""
    if _image_cover(page) < MIN_IMAGE_COVER:
        return False
    chars, lines = _text_stats(page, visible)
    # Nekoliko redova teksta (žig „POVERLJIVO“, „Strana 1 od 2“, potpis skenera) ne znači
    # da je sken već prepoznat
    return chars < MIN_TEXT_CHARS or (chars < STAMP_CHARS and lines <= STAMP_LINES)


def pages_needing_ocr(pdf_path, visible: bool = False) -> list[int]:
    """Strane (od 0) kojima treba OCR; za PDF koji ne može da se otvori — prazno."""
    try:
        doc = _open(Path(pdf_path))
    except OcrError:
        return []
    with doc:
        if doc.needs_pass:
            return []
        return [p.number for p in doc if page_needs_ocr(p, visible)]


def needs_ocr(pdf_path, visible: bool = False) -> bool:
    try:
        return bool(pages_needing_ocr(pdf_path, visible))
    except Exception:
        log.exception("Provera da li PDF treba OCR nije uspela")
        return False


def mode_for(target: str, ppt_mode: str = PPT_EDITABLE) -> str:
    """Oblik tekstualnog sloja koji daje najbolji rezultat za cilj konverzije (izmereno):

    * Word: vidljiv tekst. Nevidljiv sloj Word ignoriše i radi svoj OCR (bez srpskog
      jezika, npr. „đ“ → „d“); od vidljivog teksta i vektorskih linija pravi pasuse i tabele.
    * PowerPoint izmenjivo: vidljiv tekst, jer pdf_pptx preskače nevidljiv tekst.
    * Excel: vidljiv tekst. pdfplumber čita i nevidljiv sloj, ali linije tabele sa skena
      postaju vektorske pa nastaju prave tabele, a ispravljen/okrenut sken daje čiste redove.
    * PowerPoint kao slike i „pretraživ PDF“: nevidljiv sloj — slika ostaje netaknuta,
      a tekst ide u beleške slajda, odnosno može da se pretražuje i kopira."""
    if target in (WORD, EXCEL) or (target == PPT and ppt_mode != PPT_IMAGES):
        return MODE_EDITABLE
    return MODE_SEARCHABLE


# ---------------------------------------------------------------- OCR celog PDF-a

def ocr_pdf(src, dst, lang: str | None = None, progress=None, mode: str = MODE_SEARCHABLE,
            pages: list[int] | None = None, dpi: int = DPI) -> Path:
    """Napravi kopiju PDF-a u kojoj skenirane strane imaju tekstualni sloj.

    pages=None: same izaberi strane kojima treba OCR (za MODE_EDITABLE i one koje
    imaju samo nevidljiv tekst). Ostale strane ostaju kakve jesu."""
    import pymupdf

    src, dst = Path(src), Path(dst)
    doc = _open(src)
    try:
        if doc.needs_pass:
            raise OcrError(t("PDF je zaštićen lozinkom."))
        if pages is None:
            pages = [p.number for p in doc if page_needs_ocr(p, visible=mode == MODE_EDITABLE)]
        if pages:
            engine = _engine(lang)
            font = _font()
            chars: set[str] = set()
            STATS[src.name] = {}
            struct = None
            if mode == MODE_EDITABLE and _structure_on():
                struct = STRUCT.setdefault(str(dst), {})
                struct.clear()
            for n, pno in enumerate(pages, start=1):
                try:
                    chars |= _ocr_page(doc, pno, engine, font, mode, dpi, STATS[src.name], struct)
                except Exception:   # jedna neobična strana ne sme da obori ceo dokument
                    log.exception("OCR strane %d nije uspeo", pno + 1)
                    STATS[src.name][pno] = (0.0, [])          # kontrola kvaliteta: strana bez teksta
                if progress:
                    progress(n, len(pages))
            doc.subset_fonts()
            for name, f in {FONT_NAME: font, **{n: f for n, f in _style_fonts(font).values()}}.items():
                _fix_tounicode(doc, pages, f, chars, name)
        dst.parent.mkdir(parents=True, exist_ok=True)
        doc.save(_long(dst), garbage=3, deflate=True)
    finally:
        doc.close()
    return dst


@contextmanager
def for_target(src, target: str, ppt_mode: str = PPT_EDITABLE, lang: str | None = None, progress=None):
    """Daje PDF koji treba konvertovati: original ako OCR ne treba, inače privremenu
    kopiju sa tekstualnim slojem u obliku koji odgovara cilju (briše se na kraju).

    Ako Windows OCR nije dostupan: za Word se nastavlja sa originalom (Word ima svoj,
    slabiji OCR), a za ostale ciljeve se javlja OcrError sa jasnom porukom.
    progress(strana, ukupno) sme da baci izuzetak — tako se OCR prekida (dugme „Otkaži“)."""
    src = Path(src)
    mode = mode_for(target, ppt_mode)
    pages = pages_needing_ocr(src, visible=mode == MODE_EDITABLE)
    if not pages:
        yield src
        return
    work = Path(tempfile.mkdtemp(prefix="kf_ocr_"))
    try:
        log.info("OCR (%s) za %s, strane %s", mode, src.name, [p + 1 for p in pages])
        try:
            # Isto ime kao original, pa i rezultat konverzije dobija pravo ime
            out = ocr_pdf(src, work / src.name, lang=lang, progress=progress, mode=mode, pages=pages)
        except OcrError:
            if target != WORD or is_available():
                raise
            log.exception("Windows OCR nije dostupan; Word radi svoj OCR")
            out = src
        yield out
    finally:
        STRUCT.pop(str(work / src.name), None)
        shutil.rmtree(work, ignore_errors=True)


def _long(path: Path) -> str:
    s = str(Path(path).resolve())
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


def _open(src: Path):
    """Otvara i PDF sa putanjom dužom od 260 znakova (čita ga kao bajtove)."""
    import pymupdf

    try:
        with open(_long(src), "rb") as f:
            return pymupdf.open("pdf", f.read())
    except Exception as e:
        raise OcrError(t("Ne mogu da otvorim PDF: {err}", err=e)) from e


def _fix_tounicode(doc, pages, font, chars, fontname=FONT_NAME):
    """PyMuPDF piše ToUnicode sa „bfrange“ nizovima koje Wordov PDF Reflow ne razume (iz
    teksta pravi brojeve glifova), a razmak mapira u U+00A0. Zato ga zamenjujemo prostim
    „bfchar“ spiskom samo za upotrebljena slova; brojevi glifova ostaju isti i posle subset-a."""
    pairs = {}
    for ch in sorted(chars):
        gid = font.has_glyph(ord(ch))
        if gid and gid not in pairs:
            pairs[gid] = ch
    rows = sorted(pairs.items())
    blocks = []
    for i in range(0, len(rows), 100):   # najviše 100 stavki po bloku (PDF specifikacija)
        part = rows[i:i + 100]
        body = "\n".join(f"<{g:04X}> <{''.join(f'{u:04X}' for u in _utf16(c))}>" for g, c in part)
        blocks.append(f"{len(part)} beginbfchar\n{body}\nendbfchar")
    cmap = ("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n"
            "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
            "/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n"
            "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n"
            + "\n".join(blocks) + "\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n").encode()
    xrefs = {f[0] for pno in pages for f in doc[pno].get_fonts() if f[4] == fontname and f[2] == "Type0"}
    for x in xrefs:
        kind, val = doc.xref_get_key(x, "ToUnicode")
        if kind == "xref":
            doc.update_stream(int(val.split()[0]), cmap)
        else:
            new = doc.get_new_xref()
            doc.update_object(new, "<<>>")
            doc.update_stream(new, cmap)
            doc.xref_set_key(x, "ToUnicode", f"{new} 0 R")


def _utf16(ch: str) -> list[int]:
    data = ch.encode("utf-16-be")
    return [int.from_bytes(data[i:i + 2], "big") for i in range(0, len(data), 2)]


STYLE_FILES = {(False, False): ("arial.ttf", ""), (True, False): ("arialbd.ttf", "b"),
               (False, True): ("ariali.ttf", "i"), (True, True): ("arialbi.ttf", "bi")}


def _style_fonts(regular) -> dict:
    """(podebljano, kurziv) -> (ime fonta u PDF-u, pymupdf.Font); bez fajla stila: običan."""
    import pymupdf

    folder = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    out = {}
    for key, (fname, suffix) in STYLE_FILES.items():
        if suffix and (folder / fname).exists():
            out[key] = (FONT_NAME + suffix, pymupdf.Font(fontfile=str(folder / fname)))
        else:
            out[key] = (FONT_NAME, regular)
    return out


def _font():
    import pymupdf

    fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for name in ("arial.ttf", "segoeui.ttf", "calibri.ttf"):
        if (fonts / name).exists():
            return pymupdf.Font(fontfile=str(fonts / name))
    return pymupdf.Font("helv")   # bez č ć đ, ali bolje nego ništa


def _render(page, dpi: int, max_dim: int = 9999):
    import pymupdf
    from PIL import Image

    longest = max(page.rect.width, page.rect.height) / 72
    dpi = max(72, min(dpi, int(max_dim / max(longest, 0.1))))   # Windows OCR prima najviše 10000 px
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def _ocr_page(doc, pno: int, engine, font, mode: str, dpi: int, stats=None, struct=None) -> set[str]:
    from PIL import Image

    page = doc[pno]
    rgb = _render(page, dpi)
    gray = rgb.convert("L")
    lines, angle = _recognize(engine, gray)
    turn = _orientation(engine, gray, lines)
    if turn:   # strana je skenirana postrance ili naopako
        gray = gray.rotate(turn, expand=True)
        lines, angle = _recognize(engine, gray)
    deskew = angle if 0.3 <= abs(angle) <= 15 else 0.0
    if deskew:   # iskošen sken: ispravi ga i prepoznaj ponovo, tačnije je
        gray = gray.rotate(deskew, resample=Image.BICUBIC, fillcolor=_median(gray))
        lines, _ = _recognize(engine, gray)
    k = page.rect.width / rgb.width   # piksel -> poen
    if stats is not None:
        confs = [(getattr(w, "conf", 1.0), w.text) for ln in lines for w in ln]
        if confs:
            stats[pno] = (sum(c for c, _ in confs) / len(confs), [t_ for c, t_ in confs if c < LOW_CONF][:12])

    if mode == MODE_EDITABLE:
        # Strana se pravi iznova: uspravna, ispravljena, sa vidljivim tekstom
        if turn:
            rgb = rgb.rotate(turn, expand=True)
        if deskew:
            rgb = rgb.rotate(deskew, resample=Image.BICUBIC, fillcolor=_median_rgb(rgb))
        gray = rgb.convert("L")
        # Struktura strane: tabele (prava mreža, ćelije redom), formule (slika + LaTeX), redosled čitanja
        if struct is not None:
            lines = _bullets(gray, lines)                    # „•“ koje OCR model preskače
        blocks = _analyze(rgb, lines) if struct is not None else None
        group_of: dict[int, int] = {}
        formula_boxes, tables = [], []
        if blocks:
            lines, group_of = _reading_order(blocks, lines)
            tables = [b for b in blocks if b.table is not None]
            formula_boxes = [_grow(b.bbox, 6, rgb.size) for b in blocks if b.kind == "formula"]
        # Reči usred fotografije ostaju na slici (nevidljiv sloj), ostale postaju pravi tekst
        plain = [[w for w in ln if _on_plain_background(gray, w)] for ln in lines]
        inside = [[w for w in ln if not any(w is q for q in p)] for ln, p in zip(lines, plain)]
        plain, inside = [ln for ln in plain if ln], [ln for ln in inside if ln]
        colors = [[_ink(rgb, w) for w in ln] for ln in plain]
        img = _erase(rgb, plain)
        if blocks:
            # linije tabela crta mreža ispod; formula ostaje jedna slika (ne raspada se na delove)
            bg, glines, pictures = _graphics(_blank(img, [_grow(b.bbox, 8, rgb.size) for b in tables] + formula_boxes))
            pictures = [pb for pb in pictures if not any(_overlap(pb, fb) for fb in formula_boxes)] + formula_boxes
            glines = glines + _table_lines(tables, bg)
            graphics = (bg, glines, pictures)
        else:
            graphics = _graphics(img)
        doc.delete_page(pno)
        page = doc.new_page(pno, width=rgb.width * k, height=rgb.height * k)
        _place_graphics(page, img, k, *graphics)
        try:
            import ocr_engine

            styles = ocr_engine.styles(gray, plain)          # podebljano / kurziv po reči
        except Exception:
            styles = None
        groups = [group_of.get(id(ln[0])) for ln in plain] if group_of else None
        sizes = _write(page, plain, k, font, colors, styles=styles, groups=groups)
        if inside:
            _write(page, inside, k, font, None)
        if blocks is not None:              # i strana bez blokova: redovi teksta postaju pasusi
            struct[pno] = _page_struct(blocks, plain, styles, colors, sizes, k, page.rect)
    else:
        # Original ostaje; nevidljive reči idu tačno preko reči na slici
        if deskew:
            lines = [[_unrotate(w, deskew, gray.size) for w in ln] for ln in lines]
        _write(page, lines, k, font, None, turn=turn, size=gray.size)
    return {ch for ln in lines for w in ln for ch in w.text} | {" "}


def _good_letters(lines) -> tuple[int, float]:
    """Koliko slova je u rečima koje liče na prave reči ili brojeve, i koji je to udeo reči."""
    words = [w.text for ln in lines for w in ln]
    good = [w for w in words if _GOOD_WORD.match(w)
            and (not w.isalpha() or w.islower() or w.isupper() or (w[0].isupper() and w[1:].islower()))]
    return sum(len(w) for w in good), len(good) / max(1, len(words))


def _orientation(engine, gray, lines) -> int:
    """Za koliko stepeni (suprotno od kazaljke) treba okrenuti sliku da tekst bude uspravan.
    Windows OCR čita samo uspravan tekst; postrance ili naopako daje kratke besmislene reči."""
    if hasattr(engine, "horizontal_score"):              # PP-OCR čita i postrance: broji vodoravne redove
        words = [w for ln in lines for w in ln if len(w.text) >= 3]
        if words:
            wide = sum((w.x1 - w.x0) > 1.2 * (w.y1 - w.y0) for w in words) / len(words)
            conf = sum(getattr(w, "conf", 1.0) for w in words) / len(words)
            if wide >= 0.8 and conf >= 0.85:
                return 0                                   # uspravna strana: proba okretanja nije potrebna
        small = gray.reduce(2) if gray.width > 2000 else gray
        scores = {turn: engine.horizontal_score(small.rotate(turn, expand=True) if turn else small)
                  for turn in (0, 90, 180, 270)}
        best = max(scores, key=scores.get)
        return best if best and scores[best] > 1.3 * scores[0] + 5 else 0
    letters, ratio = _good_letters(lines)
    if letters >= 40 and ratio >= 0.8:
        return 0
    small = gray.reduce(2) if gray.width > 2000 else gray   # za probu je dovoljna manja slika
    scores = {0: _good_letters(_recognize(engine, small)[0])[0]}
    for turn in (90, 180, 270):
        scores[turn] = _good_letters(_recognize(engine, small.rotate(turn, expand=True))[0])[0]
    best = max(scores, key=scores.get)
    return best if best and scores[best] > 1.5 * scores[0] + 5 else 0


def _unrotate(w: Word, angle: float, size) -> Word:
    """Reč sa ispravljene slike vrati na mesto na originalnoj (iskošenoj) slici."""
    cx, cy = size[0] / 2, size[1] / 2
    a = math.radians(angle)
    mx, my = (w.x0 + w.x1) / 2 - cx, (w.y0 + w.y1) / 2 - cy
    nx = cx + mx * math.cos(a) - my * math.sin(a)
    ny = cy + mx * math.sin(a) + my * math.cos(a)
    hw, hh = (w.x1 - w.x0) / 2, (w.y1 - w.y0) / 2
    return Word(w.text, nx - hw, ny - hh, nx + hw, ny + hh)


def _back(x: float, y: float, turn: int, size) -> tuple[float, float]:
    """Tačka sa slike okrenute za turn stepeni vraćena na neokrenutu sliku (size je okrenute)."""
    w, h = size
    if turn == 90:
        return h - y, x
    if turn == 180:
        return w - x, h - y
    if turn == 270:
        return y, w - x
    return x, y


# ---------------------------------------------------------------- upis teksta

def _write(page, lines: list[list[Word]], k: float, font, colors, turn: int = 0, size=None, styles=None,
           groups=None) -> dict[int, float]:
    """Upiši reči na stranu (koordinate su vizuelne; /Rotate strane PyMuPDF rešava sam).
    colors=None: nevidljiv sloj; inače vidljiv tekst u toj boji. turn: tekst na slici je
    okrenut, pa se reči vraćaju na mesto i pišu pod istim uglom."""
    import pymupdf

    visible = colors is not None
    fontname = "helv" if font.name == "Helvetica" else FONT_NAME
    if fontname == FONT_NAME:
        page.insert_font(fontname=FONT_NAME, fontbuffer=font.buffer)
    variants = _style_fonts(font) if (styles and visible and fontname == FONT_NAME) else {}
    inserted = {FONT_NAME}
    shape = page.new_shape()
    layout = []
    for words in lines:
        boxes = [pymupdf.Rect(w.x0 * k, w.y0 * k, w.x1 * k, w.y1 * k) for w in words]
        fs, reliable = _line_size(words, boxes, font)
        layout.append([words, boxes, fs, _baseline(words, boxes, fs), reliable])
    if groups:
        _even_sizes(layout, groups)
    _snap_baselines(layout)
    sizes: dict[int, float] = {}
    for li, (words, boxes, fs, base, _) in enumerate(layout):
        if visible:
            fs = round(fs * 2) / 2   # Word i PowerPoint: ujednačene veličine slova
        for w in words:
            sizes[id(w)] = fs
        for wi, (w, box) in enumerate(zip(words, boxes)):
            # Pravi razmak posle reči: inače Word/pdfplumber spajaju reči kad je razmak uzak
            text = w.text + (" " if wi < len(words) - 1 else "")
            wfont, wname = font, fontname
            if variants:
                st = styles[li][wi] if li < len(styles) and wi < len(styles[li]) else (False, False)
                wname, wfont = variants.get(st, (fontname, font))
                if wname not in inserted:
                    page.insert_font(fontname=wname, fontbuffer=wfont.buffer)
                    inserted.add(wname)
            natural = wfont.text_length(w.text, fontsize=fs)
            scale = max(0.4, min(2.5, box.width / natural)) if natural > 0 else 1.0
            if visible and (scale >= 0.97 or len(w.text) <= 2):
                # Vidljiv tekst se ne razvlači (pdf_pptx sam podešava razmak slova), ali se
                # sabija kad je osetno širi od reči na skenu, da ne pređe u susednu ćeliju.
                # Kratka reč („u“, „7“) se ne dira: okvir mastila je tu nepouzdan, a sabijanje/
                # razvlačenje bi Word i PowerPoint videli kao drugu veličinu slova.
                scale = 1.0
            kw = {}
            if turn:
                x, y = _back(box.x0 / k, base / k, turn, size)
                point = pymupdf.Point(x * k, y * k)
                kw["rotate"] = (360 - turn) % 360
                font_size = fs * scale   # okrenut tekst: širina se pogađa veličinom slova
            else:
                point = pymupdf.Point(box.x0, base)
                font_size = fs
                if abs(scale - 1.0) > 0.01:
                    kw["morph"] = (point, pymupdf.Matrix(scale, 1))
            shape.insert_text(point, text, fontsize=font_size, fontname=wname,
                              render_mode=0 if visible else 3,
                              color=colors[li][wi] if visible else (0, 0, 0), **kw)
    shape.commit()
    return sizes


def _even_sizes(layout, groups) -> None:
    """Redovi istog bloka (pasus, tabela) imaju istu veličinu slova; red od jednog-dva znaka
    („u“, „1“) ili red čija procena mnogo odstupa uzima medijanu bloka."""
    by: dict[int, list[int]] = {}
    for i, g in enumerate(groups):
        if g is not None:
            by.setdefault(g, []).append(i)
    for idx in by.values():
        good = [layout[i][2] for i in idx if layout[i][4]]
        if not good:
            continue
        med = statistics.median(good)
        for i in idx:                       # isti blok = ista veličina (procena po redu je šum ±10 %)
            layout[i][2] = med
            layout[i][3] = _baseline(layout[i][0], layout[i][1], med)


def _line_size(words, boxes, font) -> tuple[float, bool]:
    """Veličina slova za red: iz širine reči (pouzdanije od visine), u granicama visine reda.
    Drugi podatak kaže da li je procena pouzdana (red sa samo jednim znakom nije)."""
    height = max(b.y1 for b in boxes) - min(b.y0 for b in boxes)
    by_width = [b.width / font.text_length(w.text, fontsize=1) for w, b in zip(words, boxes)
                if len(w.text) >= 2 and font.text_length(w.text, fontsize=1) > 0]
    if height <= 0:
        return 1.0, False
    if not by_width:   # jedan znak: veličina iz visine (cifre i velika slova ≈ 0,72 em, mala ≈ 0,52 em)
        tall = any(ch.isdigit() or ch.isupper() or ch in "bdfhklt" for w in words for ch in w.text)
        return height / (0.72 if tall else 0.52), False
    size = statistics.median(by_width) * 1.03   # OCR okvir ne uključuje razmak oko slova
    return max(0.7 * height, min(1.6 * height, size)), True


def _baseline(words, boxes, size) -> float:
    plain = [b.y1 for w, b in zip(words, boxes) if not (set(w.text) & _DESCENDERS)]
    if plain:
        return statistics.median(plain)
    return max(b.y1 for b in boxes) - 0.21 * size


def _snap_baselines(layout):
    """OCR često deli red tabele na više „redova“ (po kolonama). Delovi koji stoje u istoj
    visini dobijaju zajedničku osnovnu liniju, da tekst u Wordu/PowerPointu bude poravnat;
    delovi sa nepouzdanom veličinom slova (jedan znak) uzimaju veličinu suseda."""
    order = sorted(range(len(layout)), key=lambda i: layout[i][3])
    group: list[int] = []
    for i in order + [None]:
        if i is not None and group:
            ref = layout[group[0]]
            if abs(layout[i][3] - ref[3]) <= 0.35 * min(layout[i][2], ref[2]):
                group.append(i)
                continue
        if len(group) > 1:
            base = statistics.median(layout[j][3] for j in group)
            sizes = [layout[j][2] for j in group if layout[j][4]]
            for j in group:
                layout[j][3] = base
                if sizes and not layout[j][4]:
                    layout[j][2] = statistics.median(sizes)
        group = [i] if i is not None else []


# ---------------------------------------------------------------- struktura strane

def _analyze(rgb, lines):
    try:
        import doc_structure

        an = doc_structure.analyzer()
        return an.analyze(rgb, lines) if an is not None else None
    except Exception:
        log.exception("Analiza strukture strane nije uspela; strana ide bez nje")
        return None


def _reading_order(blocks, lines):
    """Redovi reči po redosledu čitanja: blokovi redom, tabela po ćelijama (red po red), reči
    formula izostavljene (formula ostaje slika). Vraća (redovi, {id(reč): broj bloka})."""
    import doc_structure

    out, group, used = [], {}, set()
    figure = set()
    for bi, b in enumerate(blocks):
        ids = {id(w) for w in b.words}
        used |= ids
        if b.kind == "figure":
            figure |= ids
        if b.kind in ("formula", "figure"):
            continue
        if b.table is not None:
            cells = sorted(b.table.cells, key=lambda c: (c.row, c.col))
            for c in cells:
                for ln in doc_structure.lines_of(c.words):
                    out.append(ln)
                    group.update((id(w), bi) for w in ln)
            # reči tabele koje nisu upale ni u jednu ćeliju (ne bi trebalo) ne smeju da nestanu
            in_cells = {id(w) for c in cells for w in c.words}
            for ln in doc_structure.lines_of([w for w in b.words if id(w) not in in_cells]):
                out.append(ln)
        else:
            for ln in doc_structure.lines_of(b.words):
                out.append(ln)
                group.update((id(w), bi) for w in ln)
    # reči na slikama i reči van svih blokova ostaju (po visini); reči formula ne
    formula = {id(w) for b in blocks if b.kind == "formula" for w in b.words}
    rest = [w for ln in lines for w in ln
            if id(w) not in formula and (id(w) not in used or id(w) in figure)]
    out += doc_structure.lines_of(rest)
    return out, group


def _bullets(gray, lines):
    """Znak nabrajanja (popunjen krug ili kvadrat levo od prvog slova reda) postaje reč „•“/„▪“:
    OCR model ga obično ne prijavi, a bez njega se lista u Wordu ne prepoznaje."""
    import numpy as np
    from scipy import ndimage

    a = np.asarray(gray)
    out = []
    for ln in lines:
        if not ln:
            out.append(ln)
            continue
        first = min(ln, key=lambda w: w.x0)
        h = max(w.y1 - w.y0 for w in ln)              # visina reda, ne prve reči („zamena“ nema ni b ni p)
        if h < 8 or first.text[:1] in "•▪◦‣∙·-–—*":
            out.append(ln)
            continue
        x0, x1 = int(max(0, first.x0 - 3 * h)), int(max(0, first.x0 - 0.15 * h))
        top, bottom = min(w.y0 for w in ln), max(w.y1 for w in ln)
        y0, y1 = int(max(0, top - 0.2 * h)), int(min(a.shape[0], bottom + 0.2 * h))
        win = a[y0:y1, x0:x1]
        if win.size == 0 or x1 - x0 < 0.4 * h:
            out.append(ln)
            continue
        ink = win < min(140, int(np.median(win)) - 60)
        labels, n = ndimage.label(ink)
        if n == 0:
            out.append(ln)
            continue
        boxes = ndimage.find_objects(labels)
        sizes = np.bincount(labels.ravel())[1:]
        big = [i for i in range(n) if sizes[i] >= 6]
        if len(big) != 1:                      # tačno jedno ostrvo mastila (inače je to tekst/crtež)
            out.append(ln)
            continue
        sy, sx = boxes[big[0]]
        bw, bh = sx.stop - sx.start, sy.stop - sy.start
        fill = sizes[big[0]] / max(1, bw * bh)
        cy = y0 + (sy.start + sy.stop) / 2
        mid = statistics.median((w.y0 + w.y1) / 2 for w in ln)
        if not (0.15 * h <= bw <= 0.6 * h and 0.15 * h <= bh <= 0.6 * h and 0.7 <= bw / bh <= 1.4
                and fill >= 0.6 and abs(cy - mid) <= 0.35 * h):
            out.append(ln)
            continue
        glyph = "▪" if fill >= 0.9 else "•"
        mark = type(first)(glyph, x0 + sx.start, y0 + sy.start, x0 + sx.stop, y0 + sy.stop)
        out.append([mark] + list(ln))
    return out


def _grow(box, pad, size):
    x0, y0, x1, y1 = box
    return (max(0, int(x0 - pad)), max(0, int(y0 - pad)), min(size[0], int(x1 + pad + 1)),
            min(size[1], int(y1 + pad + 1)))


def _overlap(a, b) -> bool:
    return min(a[2], b[2]) > max(a[0], b[0]) and min(a[3], b[3]) > max(a[1], b[1])


def _blank(img, boxes):
    """Kopija slike sa obojenim pravougaonicima (boja papira): tu se ne traži grafika."""
    from PIL import ImageDraw

    if not boxes:
        return img
    out = img.copy()
    fill = _median_rgb(img)
    d = ImageDraw.Draw(out)
    for b in boxes:
        d.rectangle(b, fill=fill)
    return out


def _table_lines(tables, bg):
    """Mreža tabele kao vektorske linije (pikseli): sa ivicama — debljina i boja sa skena;
    bez ivica — boje papira (nevidljiva), da Word/Excel/PowerPoint ipak vide tabelu."""
    out = []
    paper = tuple(v / 255 for v in bg)
    for b in tables:
        t = b.table
        thick = t.line_width if t.wired else 1.0
        color = tuple(t.line_color) if t.wired else paper
        for x0, y0, x1, y1 in t.segments():
            out.append((x0, y0, x1, y1, thick, color))
    return out


def _page_struct(blocks, plain, styles, colors, sizes, k, rect) -> dict:
    """Blokovi strane u poenima za scan_docx: redovi reči sa stilom, bojom i veličinom slova."""
    import doc_structure

    style, color = {}, {}
    for li, ln in enumerate(plain):
        for wi, w in enumerate(ln):
            if styles and li < len(styles) and wi < len(styles[li]):
                style[id(w)] = styles[li][wi]
            color[id(w)] = colors[li][wi]
    visible = set(sizes)

    def lines_pt(words):
        out = []
        for ln in doc_structure.lines_of([w for w in words if id(w) in visible]):
            out.append({"size": statistics.median(sizes[id(w)] for w in ln),
                        "words": [{"t": w.text, "b": (w.x0 * k, w.y0 * k, w.x1 * k, w.y1 * k),
                                   "bold": bool(style.get(id(w), (False, False))[0]),
                                   "italic": bool(style.get(id(w), (False, False))[1]),
                                   "color": color.get(id(w))} for w in ln]})
        return out

    out = []
    for b in blocks:
        d = {"kind": b.kind, "bbox": tuple(v * k for v in b.bbox), "order": b.order, "label": b.label}
        if b.table is not None:
            t = b.table
            d["table"] = {"rows": [v * k for v in t.rows], "cols": [v * k for v in t.cols], "wired": t.wired,
                          "line_width": t.line_width * k, "line_color": t.line_color,
                          "cells": [(c.row, c.col, c.rowspan, c.colspan, lines_pt(c.words)) for c in t.cells]}
        elif b.kind == "formula":
            d["latex"], d["number"] = b.latex, b.number
        elif b.kind != "figure":
            d["lines"] = lines_pt(b.words)
        out.append(d)
    # reči van blokova (raspored ih nije obuhvatio): pasusi na svom mestu po visini
    placed = {id(w) for b in blocks for w in b.words}
    orphans = [w for ln in plain for w in ln if id(w) not in placed]
    for ln in doc_structure.lines_of(orphans):
        y = min(w.y0 for w in ln)
        before = [b.order for b in blocks if b.bbox[1] <= y]
        box = (min(w.x0 for w in ln) * k, y * k, max(w.x1 for w in ln) * k, max(w.y1 for w in ln) * k)
        out.append({"kind": "text", "bbox": box, "order": (max(before) if before else -1) + 0.5,
                    "label": "", "lines": lines_pt(ln)})
    return {"size": (rect.width, rect.height), "blocks": sorted(out, key=lambda d: d["order"])}


# ---------------------------------------------------------------- slika ispod teksta

CELL = 8   # piksela po ćeliji mreže za traženje grafike (na 300 dpi ≈ 2 pt)


def _median(gray) -> int:
    hist = gray.histogram()
    half, acc = sum(hist) / 2, 0
    for v, c in enumerate(hist):
        acc += c
        if acc >= half:
            return v
    return 255


def _median_rgb(img):
    return tuple(_median(ch) for ch in img.split())


def _pad(w: Word) -> tuple[int, int, int, int]:
    p = max(2, int(0.15 * (w.y1 - w.y0)))
    return int(w.x0) - p, int(w.y0) - p, int(math.ceil(w.x1)) + p, int(math.ceil(w.y1)) + p


def _ring(img, w: Word):
    x0, y0, x1, y1 = _pad(w)
    return [img.crop(b) for b in ((x0 - 3, y0, x0, y1), (x1, y0, x1 + 3, y1),
                                  (x0, y0 - 3, x1, y0), (x0, y1, x1, y1 + 3))]


def _ink(rgb, w: Word) -> tuple[float, float, float]:
    """Boja slova: prosek tamnijih piksela u okviru reči. Skoro crna postaje crna."""
    crop = rgb.crop((int(w.x0), int(w.y0), int(math.ceil(w.x1)), int(math.ceil(w.y1))))
    px = list(crop.getdata())
    if not px:
        return (0, 0, 0)
    lum = [0.299 * r + 0.587 * g + 0.114 * b for r, g, b in px]
    cut = (min(lum) + max(lum)) / 2
    dark = [p for p, v in zip(px, lum) if v <= cut] or px
    r, g, b = (sum(c[i] for c in dark) / len(dark) for i in range(3))
    if max(r, g, b) - min(r, g, b) < 40 and (r + g + b) / 3 < 110:
        return (0, 0, 0)
    return (r / 255, g / 255, b / 255)


def _on_plain_background(gray, w: Word) -> bool:
    """Reč na jednobojnoj podlozi (papir, ćelija tabele), a ne „reč“ usred fotografije."""
    vals = [v for r in _ring(gray, w) for v in r.getdata()]
    if not vals:
        return False
    vals.sort()
    m = vals[len(vals) // 2]
    return sum(1 for v in vals if abs(v - m) > 60) <= 0.3 * len(vals)


def _erase(rgb, lines):
    """Prefarbaj reči bojom okoline."""
    from PIL import ImageDraw

    img = rgb.copy()
    draw = ImageDraw.Draw(img)
    for words in lines:
        for w in words:
            fill = []
            ring = _ring(img, w)
            for ch in range(3):
                vals = sorted(v for r in ring for v in r.getdata(band=ch))
                fill.append(vals[len(vals) // 2] if vals else 255)
            draw.rectangle(_pad(w), fill=tuple(fill))
    return img


def _graphics(img):
    """Šta je ostalo na slici kad se obrišu reči: boja papira, prave linije (postaju
    vektorske, pa Word i PowerPoint od okvira prave tabele/oblike) i ostale „ostrva“
    (logo, potpis, fotografija) koja ostaju kao zasebne slike. Jedna slika preko cele
    strane bi naterala Word da svaku reč stavi u poseban okvir za tekst."""
    from PIL import Image, ImageChops, ImageFilter

    bg = _median_rgb(img)
    diff = ImageChops.difference(img, Image.new("RGB", img.size, bg))
    r, g, b = diff.split()
    mask = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: 255 if v > 45 else 0)
    mask = mask.filter(ImageFilter.MedianFilter(3))   # šum skenera (pojedinačne tačke) nije grafika
    gw, gh = math.ceil(img.width / CELL), math.ceil(img.height / CELL)
    grid = mask.resize((gw, gh), Image.BOX).point(lambda v: 255 if v > 15 else 0)   # >6 % ćelije
    near = grid.filter(ImageFilter.MaxFilter(3))   # bliski delovi istog crteža se spajaju
    busy, joined = grid.load(), near.load()

    seen = bytearray(gw * gh)
    lines, pictures = [], []
    for sy in range(gh):
        for sx in range(gw):
            if not joined[sx, sy] or seen[sy * gw + sx]:
                continue
            stack, cells = [(sx, sy)], []
            seen[sy * gw + sx] = 1
            while stack:
                x, y = stack.pop()
                if busy[x, y]:
                    cells.append((x, y))
                for nx in (x - 1, x, x + 1):
                    for ny in (y - 1, y, y + 1):
                        if 0 <= nx < gw and 0 <= ny < gh and joined[nx, ny] and not seen[ny * gw + nx]:
                            seen[ny * gw + nx] = 1
                            stack.append((nx, ny))
            if len(cells) < 3:
                continue   # prašina sa skenera
            found = _straight_lines(cells, mask, img)
            if found is None:
                pictures.append(_box(cells, img))
                continue
            # Ono što se drži linija, a nije linija (neprepoznat broj u ćeliji, potpis preko
            # crte), ostaje kao slika
            lines.extend(found[0])
            pictures.extend(_box(group, img) for group in _clusters(found[1]) if len(group) >= 3)
    return bg, lines, pictures


def _box(cells, img) -> tuple[int, int, int, int]:
    xs, ys = [c[0] for c in cells], [c[1] for c in cells]
    return (min(xs) * CELL, min(ys) * CELL,
            min(img.width, (max(xs) + 1) * CELL), min(img.height, (max(ys) + 1) * CELL))


def _clusters(cells) -> list[list[tuple[int, int]]]:
    """Ćelije grupisane po blizini (razmak do jedne prazne ćelije)."""
    left, out = set(cells), []
    while left:
        stack = [left.pop()]
        group = list(stack)
        while stack:
            x, y = stack.pop()
            for nx in range(x - 2, x + 3):
                for ny in range(y - 2, y + 3):
                    if (nx, ny) in left:
                        left.discard((nx, ny))
                        stack.append((nx, ny))
                        group.append((nx, ny))
        out.append(group)
    return out


def _straight_lines(cells, mask, img):
    """Ako se skup ćelija sastoji (skoro) samo od vodoravnih i uspravnih linija (okvir,
    tabela, podvlaka), vrati ([(x0, y0, x1, y1, debljina, boja)] u pikselima, ćelije koje
    nisu deo linija); inače None."""
    from PIL import Image, ImageStat

    cellset = set(cells)
    xs, ys = [c[0] for c in cells], [c[1] for c in cells]
    cx0, cx1, cy0, cy1 = min(xs), max(xs), min(ys), max(ys)
    w, h = cx1 - cx0 + 1, cy1 - cy0 + 1
    rows = [y for y in range(cy0, cy1 + 1) if w >= 6 and sum((x, y) in cellset for x in range(cx0, cx1 + 1)) >= 0.7 * w]
    cols = [x for x in range(cx0, cx1 + 1) if h >= 6 and sum((x, y) in cellset for y in range(cy0, cy1 + 1)) >= 0.7 * h]
    rset, cset = set(rows), set(cols)
    explained = sum(1 for x, y in cells if y in rset or x in cset)
    if not rows and not cols or explained < 0.85 * len(cells):
        return None
    if any(b - a >= 3 for a, b in _runs(rows) + _runs(cols)):
        return None   # debelo: to je oblik ili slika, ne linija
    out = []
    for horizontal, bands in ((True, _runs(rows)), (False, _runs(cols))):
        for a, b in bands:
            if horizontal:
                box = (cx0 * CELL, a * CELL, (cx1 + 1) * CELL, (b + 1) * CELL)
            else:
                box = (a * CELL, cy0 * CELL, (b + 1) * CELL, (cy1 + 1) * CELL)
            box = (box[0], box[1], min(box[2], img.width), min(box[3], img.height))
            band = mask.crop(box)
            # Tačan položaj i debljina: redovi (kolone) piksela koji su bar napola puni;
            # dužina: od prvog do poslednjeg piksela linije
            across = band.resize((1, band.height) if horizontal else (band.width, 1), Image.BOX).getdata()
            along = band.resize((band.width, 1) if horizontal else (1, band.height), Image.BOX).getdata()
            full = [i for i, v in enumerate(across) if v > 100]
            ink = [i for i, v in enumerate(along) if v > 0]
            if not full or not ink:
                continue
            stat = ImageStat.Stat(img.crop(box), mask=band)
            color = tuple(v / 255 for v in stat.mean[:3]) if stat.count[0] else (0, 0, 0)
            mid, thick = (full[0] + full[-1] + 1) / 2, full[-1] - full[0] + 1
            if horizontal:
                y = box[1] + mid
                out.append((box[0] + ink[0], y, box[0] + ink[-1] + 1, y, thick, color))
            else:
                x = box[0] + mid
                out.append((x, box[1] + ink[0], x, box[1] + ink[-1] + 1, thick, color))
    return out, [(x, y) for x, y in cells if y not in rset and x not in cset]


def _runs(values):
    out = []
    for v in values:
        if out and v == out[-1][1] + 1:
            out[-1][1] = v
        else:
            out.append([v, v])
    return out


def _place_graphics(page, img, k, bg, lines, pictures):
    import pymupdf

    r, g, b = bg
    if (r + g + b) / 3 < 200 or max(bg) - min(bg) > 30:   # obojen papir; beo i sivkast se ne crta
        page.draw_rect(page.rect, color=None, fill=(r / 255, g / 255, b / 255), width=0)
    if len(pictures) == 1 and _area(pictures[0]) > 0.6 * img.width * img.height:
        pictures = [(0, 0, img.width, img.height)]   # fotografija preko cele strane
    for box in pictures:
        _insert_picture(page, img.crop(box), pymupdf.Rect(*box) * k)
    shape = page.new_shape()
    for x0, y0, x1, y1, thick, color in lines:
        shape.draw_line((x0 * k, y0 * k), (x1 * k, y1 * k))
        shape.finish(color=color, width=max(0.25, thick * k), closePath=False)
    shape.commit()


def _area(box) -> float:
    return (box[2] - box[0]) * (box[3] - box[1])


def _insert_picture(page, crop, rect):
    from PIL import Image

    scale = BACKGROUND_DPI / (crop.width / max(rect.width, 0.1) * 72)
    if scale < 1:
        crop = crop.resize((max(1, int(crop.width * scale)), max(1, int(crop.height * scale))), Image.LANCZOS)
    r, g, b = crop.split()
    small = (8, 8) if min(crop.size) >= 8 else (1, 1)
    if max(abs(a - c) for a, c in zip(r.reduce(small).getdata(), b.reduce(small).getdata())) < 12:
        crop = crop.convert("L")   # sivo: manji fajl
    buf = io.BytesIO()
    crop.save(buf, format="JPEG", quality=85, optimize=True)
    page.insert_image(rect, stream=buf.getvalue())


# ---------------------------------------------------------------- komandna linija

if __name__ == "__main__":
    # py ocr.py --jezici
    # py ocr.py [--vidljiv] [--jezik sr-Latn-RS] ulaz.pdf [izlaz.pdf]
    args = sys.argv[1:]
    if args[:1] == ["--jezici"]:
        for tag, name in languages():
            print(tag, "-", name)
        sys.exit(0)
    mode, lang = MODE_SEARCHABLE, None
    if "--vidljiv" in args:
        args.remove("--vidljiv")
        mode = MODE_EDITABLE
    if "--jezik" in args:
        i = args.index("--jezik")
        lang = args[i + 1]
        del args[i:i + 2]
    if not args:
        print(__doc__)
        sys.exit(1)
    src = Path(args[0])
    out = Path(args[1]) if len(args) > 1 else src.with_name(f"{src.stem} (OCR).pdf")
    try:
        print("OK  ", ocr_pdf(src, out, lang=lang, mode=mode,
                              progress=lambda d, n: print(f"  strana {d} od {n}")))
    except ConversionError as err:
        print("GREŠKA", err)
        sys.exit(2)
