"""Kontrola kvaliteta posle konverzije: koliko rezultat odgovara originalnom PDF-u.

PowerPoint i Word rezultat se kroz Office iscrta u PDF (kao što bi ga korisnik video), pa se
poredi sa originalom:

  * tekst      — koliko reči iz PDF-a postoji i u rezultatu (ništa nije izgubljeno),
  * položaj    — koliko delova teksta je na istom mestu (± 1 pt); samo kad raspored treba
                 da bude isti (PowerPoint, Word „Verni izgled“), ne za tok teksta,
  * izgled     — sličnost svake strane piksel po piksel (umanjeno, u sivoj skali).

Excel: koliko brojeva i reči iz tabela PDF-a ima u ćelijama.

Rezultat: ocena 0–100, ocena po strani i spisak strana sa problemom (razlog za svaku).
Iscrtan PDF ostaje u privremenoj fascikli za prozor „Kontrola kvaliteta“ (mapa razlika).
"""

from __future__ import annotations

import os
import re
import tempfile
from collections import Counter
from pathlib import Path

from i18n import t

PLACE_TOL = 1.0         # pt: deo teksta je „na mestu“
GOOD, OK = 95, 85       # granice za zelenu / narandžastu oznaku
THUMB = 360             # širina umanjene strane za poređenje izgleda (px)

_TMP: Path | None = None


def _tmp_dir() -> Path:
    global _TMP
    if _TMP is None or not _TMP.exists():
        _TMP = Path(tempfile.mkdtemp(prefix="kf_qa_"))
    return _TMP


def applies(src: Path, target: str) -> bool:
    import converter as cv

    return cv.kind_of(src) == cv.PDF and target in (cv.PPT, cv.WORD, cv.EXCEL)


def assess(src, result, target: str, session=None, mode: str | None = None) -> dict | None:
    """Ocena rezultata. session: OfficeSession za iscrtavanje PowerPoint/Word fajla."""
    import converter as cv

    src, result = Path(src), Path(result)
    if target == cv.EXCEL:
        return _assess_xlsx(src, result)
    if target not in (cv.PPT, cv.WORD) or session is None:
        return None
    rendered = _tmp_dir() / f"{result.stem[:60]}_{abs(hash(str(result))) % 10**8}.pdf"
    if target == cv.PPT:
        cv.ppt_to_pdf(session, result, rendered)
    else:
        cv.word_to_pdf(session, result, rendered)
    same_layout = target == cv.PPT or mode == cv.WORD_EXACT or _is_exact_docx(result)
    rep = compare(src, rendered, same_layout=same_layout)
    rep["rendered"] = str(rendered)
    return rep


def _is_exact_docx(path: Path) -> bool:
    """Word „Verni izgled“ (pdf_docx) ima okvire i pozadinu iza teksta."""
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml")
        return b'behindDoc="1"' in xml and xml.count(b"w:framePr") > 0
    except Exception:
        return False


# ---------------------------------------------------------------------- poređenje

def _words(text: str) -> list[str]:
    return [w for w in re.findall(r"\w+", text.lower()) if len(w) > 1 or w.isdigit()]


def _pieces(page):
    """Delovi teksta: (tekst bez razmaka, x, y prvog slova, veličina)."""
    out = []
    for b in page.get_text("rawdict")["blocks"]:
        for ln in b.get("lines", []):
            for s in ln["spans"]:
                ch = [c for c in s["chars"] if not c["c"].isspace()]
                text = "".join(c["c"] for c in ch)
                if len(text) >= 3:
                    out.append((text, ch[0]["origin"][0], ch[0]["origin"][1], s["size"]))
    return out


def compare(src, rendered, same_layout: bool = True) -> dict:
    """Original i iscrtan rezultat (oba PDF). Vraća ocene i strane sa problemom."""
    import pymupdf

    a = pymupdf.open(str(src))
    b = pymupdf.open(str(rendered))
    pages = []
    tot_words = found_words = 0
    tot_pieces = placed = 0
    visual = []
    n = len(a)
    for i in range(n):
        pa = a[i]
        pb = b[i] if i < len(b) else None
        wa = Counter(_words(pa.get_text()))
        issues = []
        if pb is None:
            pages.append({"page": i + 1, "score": 0, "issues": [t("Strana nedostaje u rezultatu.")]})
            tot_words += sum(wa.values())
            continue
        # u toku teksta strane se pomeraju: reči se traže u celom dokumentu
        wb = Counter(_words(pb.get_text())) if same_layout else None
        page_words = sum(wa.values())
        if same_layout:
            hit = sum(min(c, wb[w]) for w, c in wa.items())
        else:
            hit = page_words      # računa se ispod, za ceo dokument
        tot_words += page_words
        found_words += hit
        recall = hit / page_words if page_words else 1.0
        if same_layout and recall < 0.98 and page_words >= 5:
            missing = [w for w, c in wa.items() if wb[w] < c][:6]
            issues.append(t("Nedostaje tekst ({p} %): {words}", p=round(100 * (1 - recall)), words=", ".join(missing)))
        place = vis = None
        if same_layout:
            sc = pa.rect.width / pb.rect.width
            pieces_b = _pieces(pb)
            ok = cnt = 0
            worst = 0.0
            for text, x, y, size in _pieces(pa):
                cand = [p for p in pieces_b if p[0][:10] == text[:10]]
                if not cand:
                    continue
                m = min(cand, key=lambda p: abs(p[1] * sc - x) + abs(p[2] * sc - y))
                d = max(abs(m[1] * sc - x), abs(m[2] * sc - y))
                if d > 3 * max(size, 6):
                    continue          # drugi deo sa istim tekstom; ne računa se
                cnt += 1
                ok += d <= PLACE_TOL
                worst = max(worst, d)
            if cnt:
                place = ok / cnt
                tot_pieces += cnt
                placed += ok
                if place < 0.95:
                    issues.append(t("Tekst pomeren: {p} % delova je dalje od 1 pt (najviše {d} pt).",
                                    p=round(100 * (1 - place)), d=round(worst, 1)))
            vis = _similarity(pa, pb)
            visual.append(vis)
            if vis < 0.97:
                issues.append(t("Izgled se razlikuje ({p} % sličnosti).", p=round(100 * vis)))
        score = 100 * (0.5 * recall + 0.3 * (place if place is not None else 1.0)
                       + 0.2 * (vis if vis is not None else 1.0))
        pages.append({"page": i + 1, "score": round(score), "issues": issues,
                      "recall": recall, "place": place, "visual": vis})
    if not same_layout:
        wa_all = Counter(w for p in a for w in _words(p.get_text()))
        wb_all = Counter(w for p in b for w in _words(p.get_text()))
        hit = sum(min(c, wb_all[w]) for w, c in wa_all.items())
        found_words, tot_words = hit, sum(wa_all.values())
        recall_all = hit / tot_words if tot_words else 1.0
        if recall_all < 0.98:
            missing = [w for w, c in wa_all.items() if wb_all[w] < c][:8]
            pages.insert(0, {"page": 0, "score": round(100 * recall_all),
                             "issues": [t("Nedostaje tekst ({p} %): {words}", p=round(100 * (1 - recall_all)),
                                          words=", ".join(missing))]})
    _ocr_notes(src, pages)
    recall = found_words / tot_words if tot_words else 1.0
    place = placed / tot_pieces if tot_pieces else None
    vis = sum(visual) / len(visual) if visual else None
    score = 100 * (0.5 * recall + 0.3 * (place if place is not None else 1.0) + 0.2 * (vis if vis is not None else 1.0))
    if len(b) != n and same_layout:
        score -= 5
    a.close()
    b.close()
    return {"score": max(0, round(score)), "recall": recall, "place": place, "visual": vis,
            "pages": pages, "page_count": (n, len(pymupdf.open(str(rendered)))) if not same_layout else (n, n),
            "layout": "same" if same_layout else "flow"}


def _ocr_notes(src, pages):
    """Skenirane strane: original nema tekst za poređenje, pa ocena uzima sigurnost OCR-a."""
    try:
        import ocr

        stats = ocr.stats_for(src)
    except Exception:
        return
    for p in pages:
        st = stats.get(p["page"] - 1) if p["page"] else None
        if not st:
            continue
        mean, low = st
        p["ocr"] = mean
        if mean == 0 and not low:
            p["issues"].append(t("OCR: strana nije prepoznata (ostala je samo slika)"))
        if low:
            p["issues"].append(t("OCR: nesigurne reči ({n}): {words}", n=len(low), words=", ".join(low[:8])))
        p["score"] = max(0, round(p["score"] - (1 - mean) * 60))


def _gray(page, width=THUMB):
    from PIL import Image

    z = width / page.rect.width
    import pymupdf

    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), colorspace=pymupdf.csGRAY, alpha=False)
    return Image.frombytes("L", (pix.width, pix.height), pix.samples)


def _similarity(pa, pb) -> float:
    """1 − prosečna razlika svetline (0–1) umanjenih strana; mali pomaci od par piksela
    (zaokruživanje) se ne računaju jer se poredi zamućena slika."""
    from PIL import ImageChops, ImageFilter

    ia = _gray(pa)
    ib = _gray(pb).resize(ia.size)
    ia, ib = ia.filter(ImageFilter.GaussianBlur(1.2)), ib.filter(ImageFilter.GaussianBlur(1.2))
    diff = ImageChops.difference(ia, ib)
    hist = diff.histogram()
    total = sum(i * c for i, c in enumerate(hist))
    return 1.0 - total / (255.0 * ia.size[0] * ia.size[1])


def diff_images(src, rendered, page: int, width: int = 520):
    """(original, rezultat, mapa razlika) kao PIL slike za stranu `page` (od 1)."""
    import pymupdf
    from PIL import Image, ImageChops, ImageFilter

    with pymupdf.open(str(src)) as a, pymupdf.open(str(rendered)) as b:
        if page - 1 >= len(b):
            return None
        pa, pb = a[page - 1], b[page - 1]

        def rgb(p):
            z = width / p.rect.width
            pix = p.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
            return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)

        ia, ib = rgb(pa), rgb(pb)
    ib = ib.resize(ia.size)
    # zamućenje i prag: ivice slova pomerene za delić piksela (zaokruživanje) nisu razlika
    d = ImageChops.difference(ia.convert("L").filter(ImageFilter.GaussianBlur(1.6)),
                              ib.convert("L").filter(ImageFilter.GaussianBlur(1.6)))
    mask = d.point(lambda v: 255 if v > 70 else 0).filter(ImageFilter.MinFilter(3)).filter(ImageFilter.MaxFilter(5))
    faded = Image.blend(ia, Image.new("RGB", ia.size, "white"), 0.7)
    red = Image.new("RGB", ia.size, (220, 40, 40))
    heat = Image.composite(red, faded, mask)
    return ia, ib, heat


# ---------------------------------------------------------------------- Excel

def _assess_xlsx(src: Path, result: Path) -> dict:
    """Koliko brojeva iz PDF-a (tabele su uglavnom brojevi) i reči iz tabela ima u ćelijama."""
    import openpyxl
    import pymupdf

    cells = []
    wb = openpyxl.load_workbook(str(result), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if v is not None:
                        cells.append(str(v))
    finally:
        wb.close()
    cell_text = " ".join(cells).lower()
    cell_nums = Counter()
    for v in cells:
        try:
            from decimal import Decimal

            cell_nums[format(Decimal(str(float(v))).normalize(), "f")] += 1
        except (ValueError, ArithmeticError):
            cell_nums.update(_numbers(v.lower()))
    with pymupdf.open(str(src)) as doc:
        pdf_nums = Counter()
        table_words = Counter()
        for p in doc:
            pdf_nums.update(_numbers(p.get_text().lower()))
            try:
                for tb in p.find_tables().tables:
                    for row in tb.extract():
                        for c in row:
                            table_words.update(w for w in _words(c or "") if not any(ch.isdigit() for ch in w))
            except Exception:
                pass
    num_hit = sum(min(c, cell_nums[n]) for n, c in pdf_nums.items())
    num_recall = num_hit / sum(pdf_nums.values()) if pdf_nums else 1.0
    cw = Counter(w for w in _words(cell_text) if not any(ch.isdigit() for ch in w))
    word_hit = sum(min(c, cw[w]) for w, c in table_words.items())
    word_recall = word_hit / sum(table_words.values()) if table_words else 1.0
    score = round(100 * (0.7 * num_recall + 0.3 * word_recall))
    issues = []
    if num_recall < 0.98:
        missing = [n for n, c in pdf_nums.items() if cell_nums[n] < c][:8]
        issues.append(t("Brojevi iz PDF-a kojih nema u tabeli ({p} %): {nums}",
                        p=round(100 * (1 - num_recall)), nums=", ".join(missing)))
    return {"score": score, "recall": num_recall, "place": None, "visual": None, "layout": "table",
            "pages": [{"page": 0, "score": score, "issues": issues}] if issues else []}


def _numbers(text: str) -> list[str]:
    """Brojevi kao vrednosti (1.234,50 / 1,234.50 / 1234.5 -> „1234.5“), da se broj iz PDF-a
    i broj u Excel ćeliji porede bez obzira na zapis. Nikad se ne spaja preko razmaka."""
    out = []
    for tok in re.findall(r"\d[\d.,']*\d|\d", text):
        v = _canonical(tok)
        if v is not None and (len(v.replace(".", "").replace("-", "")) >= 2 or "." in v):
            out.append(v)
    return out


def _canonical(tok: str) -> str | None:
    from decimal import Decimal, InvalidOperation

    tok = tok.replace("'", "")
    if "," in tok and "." in tok:
        dec = "," if tok.rfind(",") > tok.rfind(".") else "."
    elif "," in tok:
        dec = "" if re.fullmatch(r"\d{1,3}(,\d{3})+", tok) else ","
    elif "." in tok:
        dec = "" if re.fullmatch(r"\d{1,3}(\.\d{3}){2,}", tok) else "."
    else:
        dec = ""
    thousands = {",": ".", ".": ","}.get(dec, ",.")
    for ch in thousands:
        tok = tok.replace(ch, "")
    tok = tok.replace(",", ".")
    try:
        d = Decimal(tok).normalize()
    except InvalidOperation:
        return None
    return format(d, "f")


# ---------------------------------------------------------------------- prikaz

def label(rep: dict | None) -> str:
    if not rep:
        return ""
    return f"{rep['score']} %"


def level(rep: dict | None) -> str:
    """good / ok / bad za boju oznake."""
    if not rep:
        return ""
    s = rep["score"]
    return "good" if s >= GOOD else "ok" if s >= OK else "bad"


def summary(rep: dict) -> str:
    parts = [t("Ocena: {s} %", s=rep["score"])]
    parts.append(t("tekst preneto {p} %", p=round(100 * rep["recall"])))
    if rep.get("place") is not None:
        parts.append(t("na mestu {p} %", p=round(100 * rep["place"])))
    if rep.get("visual") is not None:
        parts.append(t("izgled {p} %", p=round(100 * rep["visual"])))
    return " · ".join(parts)


def flagged(rep: dict) -> list[dict]:
    return [p for p in rep.get("pages", []) if p.get("issues")]


def cleanup():
    import shutil

    if _TMP is not None:
        shutil.rmtree(_TMP, ignore_errors=True)
