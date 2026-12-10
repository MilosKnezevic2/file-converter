"""OCR mehanizam: PaddleOCR PP-OCRv6 (latinica + višejezično) i PP-OCRv5 (ćirilica) preko
onnxruntime-a, bez OpenCV-a (nema ga za Windows ARM64) — obrada slike je numpy/scipy/PIL.

    eng = ocr_engine.Engine()            # modeli iz ocr_models.model_dir()
    lines, angle = eng.recognize(gray)   # isti oblik kao Windows OCR u ocr.py

Postupak za stranu:
  1. detekcija redova (DBNet, PP-OCRv6 det medium) -> mapa verovatnoće -> okviri redova,
  2. orijentacija svakog reda (PP-LCNet, 0°/180°),
  3. prepoznavanje (CTC): latinični i ćirilični model, bira se sigurniji po strani i po redu,
  4. reči: položaj svakog znaka iz CTC koraka -> tačni okviri reči,
  5. nagib strane iz pravca redova.

Svaka reč nosi i sigurnost (0–1), koju kontrola kvaliteta koristi za „nesigurne“ reči.
"""

from __future__ import annotations

import math
import re
import threading
from dataclasses import dataclass, field

import numpy as np

import ocr_models

DET_MAX_SIDE = 2400        # duža strana slike za detekciju (300 dpi A4 ≈ 3500 → 2400)
DET_THRESH = 0.3           # prag mape verovatnoće
BOX_THRESH = 0.55          # najmanja prosečna verovatnoća okvira
UNCLIP = 1.6               # proširenje okvira (DB „unclip“)
REC_H = 48                 # visina reda za prepoznavanje
REC_BATCH = 16
CLS_FLIP = 0.9             # sigurnost da je red naopako
SHORT_ASPECT = 1.3         # isečak uži od ovoga (× visina) je jedan-dva znaka: čita se sa belinom

_lock = threading.Lock()
_shared: dict = {}


@dataclass
class Word:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    conf: float = 1.0


@dataclass
class _Line:
    quad: np.ndarray                    # 4×2 (gore-levo, gore-desno, dole-desno, dole-levo) u pikselima slike
    score: float
    text: str = ""
    conf: float = 0.0
    chars: list = field(default_factory=list)   # (znak, x u isečku, sigurnost)
    width: int = 0                      # širina isečka (piksela, na visini REC_H)
    flipped: bool = False


def _session(path):
    import onnxruntime as ort

    key = str(path)
    with _lock:
        if key not in _shared:
            opts = ort.SessionOptions()
            opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
            _shared[key] = ort.InferenceSession(key, sess_options=opts, providers=["CPUExecutionProvider"])
        return _shared[key]


class Engine:
    """PP-OCR za jednu stranu. lang: None/„auto“, „sr-Latn“, „sr-Cyrl“, „en“, „de“… (određuje
    samo prednost pisma; oba modela se uvek koriste kad je red nesiguran)."""

    def __init__(self, lang: str | None = None):
        if not ocr_models.available():
            raise RuntimeError("OCR modeli nisu pronađeni")   # i18n: ne (ocr.py ima poruku za korisnika)
        self.lang = (lang or "auto").lower()
        self.det = _session(ocr_models.path("det"))
        self.cls = _session(ocr_models.path("cls"))
        self.rec = {"latin": _session(ocr_models.path("rec_latin")),
                    "cyrillic": _session(ocr_models.path("rec_cyrillic"))}
        self.chars = {k: self._charset(s) for k, s in self.rec.items()}

    @staticmethod
    def _charset(sess):
        chars = sess.get_modelmeta().custom_metadata_map["character"].split("\n")
        while chars and chars[-1] == "":                       # prazan red na kraju rečnika nije znak
            chars.pop()
        n = sess.get_outputs()[0].shape[-1]
        table = ["<blank>"] + chars
        if len(table) < n:
            table.append(" ")                                   # use_space_char
        return table[:n] if len(table) >= n else table + ["?"] * (n - len(table))

    # ------------------------------------------------------------------ javno

    def recognize(self, gray) -> tuple[list[list[Word]], float]:
        """PIL slika (siva ili RGB) -> (redovi reči u pikselima, nagib strane u stepenima)."""
        rgb = np.asarray(gray.convert("RGB"))
        lines = self._detect(rgb)
        if not lines:
            return [], 0.0
        crops = [self._crop(rgb, ln.quad) for ln in lines]
        self._orient(lines, crops)
        script = self._page_script(crops)
        self._read(lines, crops, script)
        other = "cyrillic" if script == "latin" else "latin"
        weak = [i for i, ln in enumerate(lines) if ln.conf < 0.85]
        if weak:                                               # nesiguran red: probaj i drugo pismo
            alt = [_Line(lines[i].quad, lines[i].score) for i in weak]
            self._read(alt, [crops[i] for i in weak], other)
            for i, a in zip(weak, alt):
                if a.conf > lines[i].conf + 0.05 and len(a.text) <= max(3, 2 * len(lines[i].text)):
                    lines[i].text, lines[i].conf, lines[i].chars, lines[i].width = a.text, a.conf, a.chars, a.width
        for ln, c in zip(lines, crops):
            _space_by_ink(ln, c)
        if any(_SERBIAN.search(ln.text) for ln in lines if ln.text) or self.lang.startswith("sr"):
            if not any(_RUSSIAN.search(ln.text) for ln in lines if ln.text):
                for ln in lines:
                    _serbian_fix(ln)
        out = []
        g = np.asarray(gray.convert("L"))
        for ln in sorted(lines, key=lambda l: (round(l.quad[:, 1].mean() / 8), l.quad[:, 0].min())):
            words = [_tight(g, w) for w in self._words(ln)]
            if words:
                out.append(words)
        return _merge_rows(out), self._skew(lines)

    def horizontal_score(self, gray) -> float:
        """Koliko pouzdanog vodoravnog teksta ima na slici (za izbor orijentacije strane):
        PP-OCR čita i postrance okrenut red, pa se strana okreće dok redovi ne budu vodoravni."""
        rgb = np.asarray(gray.convert("RGB"))
        lines = self._detect(rgb)
        horiz = []
        for ln in lines:
            d = ln.quad[1] - ln.quad[0]
            if abs(d[0]) > 2 * abs(d[1]) and np.linalg.norm(d) > 1.5 * np.linalg.norm(ln.quad[3] - ln.quad[0]):
                horiz.append(ln)
        horiz = sorted(horiz, key=lambda l: -np.linalg.norm(l.quad[1] - l.quad[0]))[:20]
        if not horiz:
            return 0.0
        crops = [self._crop(rgb, ln.quad) for ln in horiz]
        self._read(horiz, crops, self._page_script(crops))   # bez okretanja redova: naopako = niska sigurnost
        return float(sum(ln.conf * len(ln.text) for ln in horiz if ln.conf > 0.6))

    # ------------------------------------------------------------------ detekcija

    def _detect(self, rgb) -> list[_Line]:
        from PIL import Image
        from scipy import ndimage

        h, w = rgb.shape[:2]
        k = min(1.0, DET_MAX_SIDE / max(h, w))
        nh, nw = max(32, int(round(h * k / 32)) * 32), max(32, int(round(w * k / 32)) * 32)
        img = np.asarray(Image.fromarray(rgb).resize((nw, nh), Image.BILINEAR), dtype=np.float32)
        img = img[:, :, ::-1] / 255.0                           # BGR kao cv2 u PaddleOCR-u
        img = (img - np.array([0.485, 0.456, 0.406], np.float32)) / np.array([0.229, 0.224, 0.225], np.float32)
        prob = self.det.run(None, {"x": img.transpose(2, 0, 1)[None].astype(np.float32)})[0][0, 0]
        mask = prob > DET_THRESH
        labels, n = ndimage.label(mask)
        if n == 0:
            return []
        sx, sy = w / nw, h / nh
        out = []
        for idx, sl in enumerate(ndimage.find_objects(labels), start=1):
            if sl is None:
                continue
            region = labels[sl] == idx
            ys, xs = np.nonzero(region)
            if len(xs) < 6:
                continue
            score = float(prob[sl][region].mean())
            if score < BOX_THRESH:
                continue
            pts = np.stack([xs + sl[1].start, ys + sl[0].start], axis=1).astype(np.float32)
            quad = _min_rect(pts)
            quad = _unclip(quad, UNCLIP)
            quad[:, 0] *= sx
            quad[:, 1] *= sy
            wq = np.linalg.norm(quad[1] - quad[0])
            hq = np.linalg.norm(quad[3] - quad[0])
            if min(wq, hq) < 4:
                continue
            if hq > wq * 1.5:                                   # uspravan red (tekst postrance): ostaje za ocr._orientation
                pass
            quad[:, 0] = np.clip(quad[:, 0], 0, w - 1)
            quad[:, 1] = np.clip(quad[:, 1], 0, h - 1)
            out.append(_Line(quad=quad, score=score))
        return out

    # ------------------------------------------------------------------ isečci, orijentacija, čitanje

    @staticmethod
    def _crop(rgb, quad):
        """Isečak reda (ispravljen, visina REC_H) kao numpy RGB."""
        from PIL import Image

        wq = int(round(max(np.linalg.norm(quad[1] - quad[0]), np.linalg.norm(quad[2] - quad[3]))))
        hq = int(round(max(np.linalg.norm(quad[3] - quad[0]), np.linalg.norm(quad[2] - quad[1]))))
        wq, hq = max(wq, 2), max(hq, 2)
        im = Image.fromarray(rgb)
        # PIL QUAD: gore-levo, dole-levo, dole-desno, gore-desno
        q = quad
        data = (q[0][0], q[0][1], q[3][0], q[3][1], q[2][0], q[2][1], q[1][0], q[1][1])
        crop = im.transform((wq, hq), Image.QUAD, data, resample=Image.BICUBIC)
        return np.asarray(crop)

    def _orient(self, lines, crops):
        from PIL import Image

        batch = []
        for c in crops:
            im = Image.fromarray(c).resize((160, 80), Image.BILINEAR)
            a = np.asarray(im, np.float32)[:, :, ::-1] / 255.0
            batch.append(((a - 0.5) / 0.5).transpose(2, 0, 1))
        for i in range(0, len(batch), 32):
            p = self.cls.run(None, {"x": np.stack(batch[i:i + 32]).astype(np.float32)})[0]
            for j, row in enumerate(p):
                if row[1] > CLS_FLIP:
                    k = i + j
                    crops[k] = crops[k][::-1, ::-1].copy()
                    lines[k].flipped = True

    def _page_script(self, crops) -> str:
        if "cyrl" in self.lang or self.lang in ("ru", "uk", "bg", "mk"):
            return "cyrillic"
        if "latn" in self.lang or self.lang in ("en", "de", "fr", "it", "es", "hr", "bs", "sl", "pl", "cs"):
            return "latin"
        sample = sorted(range(len(crops)), key=lambda i: -crops[i].shape[1])[:12]
        if not sample:
            return "latin"
        scores = {}
        for script in ("latin", "cyrillic"):
            probe = [_Line(np.zeros((4, 2), np.float32), 1.0) for _ in sample]
            self._read(probe, [crops[i] for i in sample], script)
            scores[script] = sum(p.conf * max(1, len(p.text)) for p in probe)
        return "cyrillic" if scores["cyrillic"] > scores["latin"] * 1.05 else "latin"

    def _read(self, lines, crops, script):
        from PIL import Image, ImageOps

        sess, table = self.rec[script], self.chars[script]
        prepared, owner, pads = [], [], []
        for li, c in enumerate(crops):
            h, w = c.shape[:2]
            nw = max(8, min(2400, int(math.ceil(REC_H * w / max(h, 1)))))
            im = Image.fromarray(c).resize((nw, REC_H), Image.BICUBIC)
            variants = [0]
            if nw < SHORT_ASPECT * REC_H:
                # jedan-dva znaka (broj u ćeliji): model je učen na dužim redovima i usamljen znak
                # čita nestabilno („7“ -> „L“/„1“); tri čitanja sa različitom belinom, pa glasanje
                variants = [REC_H // 2, REC_H, 3 * REC_H // 2]
                bg = tuple(int(v) for v in np.median(np.concatenate([c[0], c[-1], c[:, 0], c[:, -1]]), axis=0))
            for pad in variants:
                v = ImageOps.expand(im, (pad, 0, pad, 0), fill=bg) if pad else im
                a = np.asarray(v, np.float32)[:, :, ::-1] / 255.0
                prepared.append(((a - 0.5) / 0.5).transpose(2, 0, 1))
                owner.append(li)
                pads.append(pad)
        results: dict[int, list] = {}
        order = sorted(range(len(prepared)), key=lambda i: prepared[i].shape[2])
        for s in range(0, len(order), REC_BATCH):
            idx = order[s:s + REC_BATCH]
            maxw = max(prepared[i].shape[2] for i in idx)
            batch = np.zeros((len(idx), 3, REC_H, maxw), np.float32)
            for b, i in enumerate(idx):
                batch[b, :, :, :prepared[i].shape[2]] = prepared[i]
            prob = sess.run(None, {"x": batch})[0]
            for b, i in enumerate(idx):
                width = prepared[i].shape[2]
                steps = prob.shape[1]
                used = max(1, int(round(steps * width / maxw)))
                # Uži red u grupi je dopunjen do najšireg; znak na samoj ivici (tačka na kraju
                # rečenice) model ponekad stavi korak iza širine reda, pa se čita i jedan korak više.
                end = min(steps, used + 1)
                text, conf, chars = _ctc(prob[b, :end], table, width / used)
                if pads[i]:                                  # položaji znakova bez dodate beline
                    chars = [(ch, x - pads[i], p) for ch, x, p in chars]
                    width -= 2 * pads[i]
                results.setdefault(owner[i], []).append((text, conf, chars, width))
        for li, res in results.items():
            if len(res) == 1:
                best = res[0]
            else:
                votes: dict[str, float] = {}
                for text, conf, _, _ in res:
                    votes[text] = votes.get(text, 0.0) + conf
                win = max(votes, key=votes.get)
                best = max((r for r in res if r[0] == win), key=lambda r: r[1])
            lines[li].text, lines[li].conf, lines[li].chars, lines[li].width = best

    # ------------------------------------------------------------------ reči i nagib

    @staticmethod
    def _words(ln: _Line) -> list[Word]:
        """Reči reda sa okvirima u pikselima strane (iz položaja znakova u isečku)."""
        if not ln.text.strip() or ln.width <= 0:
            return []
        q = ln.quad
        top, bottom = (q[0], q[1]), (q[3], q[2])

        def at(x_crop, v):              # tačka na isečku (x u pikselima isečka, v 0..1 visine)
            t = min(1.0, max(0.0, x_crop / ln.width))
            if ln.flipped:
                t, v = 1 - t, 1 - v
            p_top = top[0] + (top[1] - top[0]) * t
            p_bot = bottom[0] + (bottom[1] - bottom[0]) * t
            return p_top + (p_bot - p_top) * v

        words, cur = [], []
        for ch, x, c in ln.chars + [(" ", None, 1.0)]:
            if ch.isspace():
                if cur:
                    words.append(cur)
                cur = []
            else:
                cur.append((ch, x, c))
        out = []
        step = ln.width / max(1, len(ln.chars)) if ln.chars else 0
        for w in words:
            text = "".join(ch for ch, _, _ in w)
            x_start = max(0.0, w[0][1] - 0.5 * step)
            x_end = min(float(ln.width), w[-1][1] + 0.6 * step)
            pts = np.array([at(x_start, 0), at(x_end, 0), at(x_end, 1), at(x_start, 1)])
            conf = float(min(c for _, _, c in w))
            out.append(Word(text, float(pts[:, 0].min()), float(pts[:, 1].min()), float(pts[:, 0].max()),
                            float(pts[:, 1].max()), conf))
        return out

    @staticmethod
    def _skew(lines) -> float:
        angles = []
        for ln in lines:
            d = ln.quad[1] - ln.quad[0]
            if np.linalg.norm(d) > 3 * np.linalg.norm(ln.quad[3] - ln.quad[0]):
                angles.append(math.degrees(math.atan2(d[1], d[0])))
        if not angles:                           # dugački redovi: i jedan pouzdano daje nagib
            return 0.0
        a = float(np.median(angles))
        return a if abs(a) <= 15 else 0.0        # kao Windows OCR TextAngle: tekst okrenut udesno (u smeru kazaljke) > 0


# ---------------------------------------------------------------------- pomoćno

def _space_by_ink(ln: _Line, crop) -> None:
    """Razmak koji model nije prijavio („krovaifasade“): bela praznina u isečku između dva slova,
    široka bar 3/4 razmaka koje je model u tom redu video (i bar 0,2 visine reda), postaje razmak."""
    if not ln.chars or ln.width <= 0 or len(ln.chars) < 3:
        return
    g = crop.mean(axis=2) if crop.ndim == 3 else crop
    h, w = g.shape
    lo, hi = float(g.min()), float(g.max())
    if hi - lo < 40:
        return
    ink = (g < (lo + hi) / 2).sum(axis=0) >= 2
    cols = np.flatnonzero(ink)
    if len(cols) < 2:
        return
    gaps = []                                     # bele praznine između prve i poslednje kolone mastila
    start = None
    for x in range(int(cols[0]), int(cols[-1]) + 1):
        if not ink[x]:
            start = x if start is None else start
        elif start is not None:
            gaps.append((start, x))
            start = None
    if not gaps:
        return
    k = w / ln.width                              # jedinice isečka (visina REC_H) -> pikseli isečka
    xs = [(ch, x * k, p) for ch, x, p in ln.chars]
    seen = [b - a for a, b in gaps if any(ch == " " and a <= x <= b for ch, x, _ in xs)]
    # izmereno: propušten razmak ≈ 0,27–0,30 visine reda, praznina između slova ≤ 0,15
    need = max(0.2 * h, 0.75 * float(np.median(seen))) if seen else 0.24 * h
    add = []
    for a, b in gaps:
        if b - a < need:
            continue
        mid = (a + b) / 2
        for i in range(len(xs) - 1):
            if xs[i][1] < mid < xs[i + 1][1]:
                # samo između dva slova: cifre („1“) i interpunkcija imaju široku belinu oko sebe
                if xs[i][0].isalpha() and xs[i + 1][0].isalpha():
                    add.append((i + 1, mid))
                break
    if not add:
        return
    chars = list(ln.chars)
    for i, mid in reversed(add):
        chars.insert(i, (" ", mid / k, 1.0))
    ln.chars = chars
    ln.text = "".join(ch for ch, _, _ in chars).strip()


def _ctc(prob, table, px_per_step):
    """Greedy CTC: (tekst, prosečna sigurnost, [(znak, x u isečku, sigurnost)])."""
    idx = prob.argmax(axis=1)
    mx = prob.max(axis=1)
    chars, confs = [], []
    prev = -1
    for t, (i, p) in enumerate(zip(idx, mx)):
        if i != prev and i != 0:
            ch = table[i] if i < len(table) else ""
            if ch:
                chars.append((ch, (t + 0.5) * px_per_step, float(p)))
                confs.append(float(p))
        prev = i
    text = "".join(c for c, _, _ in chars).strip()
    return text, (float(np.mean(confs)) if confs else 0.0), chars


def _min_rect(pts) -> np.ndarray:
    """Najmanji okretni pravougaonik oko tačaka (PCA), uglovi: GL, GD, DD, DL."""
    c = pts.mean(axis=0)
    cov = np.cov((pts - c).T) if len(pts) > 2 else np.eye(2)
    vals, vecs = np.linalg.eigh(cov)
    u = vecs[:, np.argmax(vals)]
    if u[0] < 0:
        u = -u
    v = np.array([-u[1], u[0]])
    pu, pv = (pts - c) @ u, (pts - c) @ v
    u0, u1, v0, v1 = pu.min(), pu.max() + 1, pv.min(), pv.max() + 1
    if abs(math.degrees(math.atan2(u[1], u[0]))) < 0.5:     # vodoravan red: tačno poravnat okvir
        x0, y0 = pts.min(axis=0)
        x1, y1 = pts.max(axis=0) + 1
        return np.array([[x0, y0], [x1, y0], [x1, y1], [x0, y1]], np.float32)
    corners = [c + u * u0 + v * v0, c + u * u1 + v * v0, c + u * u1 + v * v1, c + u * u0 + v * v1]
    return np.array(corners, np.float32)


def _unclip(quad, ratio) -> np.ndarray:
    """DB „unclip“: okvir se proširi za površina·ratio/obim u svim smerovima."""
    w = np.linalg.norm(quad[1] - quad[0])
    h = np.linalg.norm(quad[3] - quad[0])
    if w <= 0 or h <= 0:
        return quad
    d = (w * h) * ratio / (2 * (w + h))
    u = (quad[1] - quad[0]) / w
    v = (quad[3] - quad[0]) / h
    return np.array([quad[0] - u * d - v * d, quad[1] + u * d - v * d,
                     quad[2] + u * d + v * d, quad[3] - u * d + v * d], np.float32)


_SERBIAN = re.compile("[ђћјџЂЋЈЏ]")
_RUSSIAN = re.compile("[ыэщёЫЭЩЁ]")
_SR_FIX = {"лъ": "љ", "нъ": "њ", "Лъ": "Љ", "Нъ": "Њ", "ЛЪ": "Љ", "НЪ": "Њ"}


def _serbian_fix(ln):
    """Srpska ćirilica: „лъ“/„нъ“ (ne postoje u srpskom) su model-ove zamene za „љ“/„њ“."""
    if "ъ" not in ln.text and "Ъ" not in ln.text:
        return
    chars, out, i = ln.chars, [], 0
    while i < len(chars):
        pair = chars[i][0] + (chars[i + 1][0] if i + 1 < len(chars) else "")
        if pair in _SR_FIX:
            out.append((_SR_FIX[pair], chars[i][1], min(chars[i][2], chars[i + 1][2])))
            i += 2
        else:
            out.append(chars[i])
            i += 1
    ln.chars = out
    ln.text = "".join(c for c, _, _ in out).strip()


def _tight(g, w: Word) -> Word:
    """Okvir reči sužen na mastilo (detektor namerno pravi šire okvire, a položaj i visina
    reči određuju osnovnu liniju i veličinu slova u PDF-u)."""
    x0, y0 = max(0, int(w.x0)), max(0, int(w.y0))
    x1, y1 = min(g.shape[1], int(math.ceil(w.x1))), min(g.shape[0], int(math.ceil(w.y1)))
    crop = g[y0:y1, x0:x1]
    if crop.size < 16:
        return w
    lo, hi = float(crop.min()), float(np.percentile(crop, 90))
    if hi - lo < 30:                                        # nema kontrasta: ostaje kako jeste
        return w
    ink = crop < lo + 0.5 * (hi - lo)
    rows = np.nonzero(ink.sum(axis=1) > 0)[0]
    cols = np.nonzero(ink.sum(axis=0) > 0)[0]
    if len(rows) == 0 or len(cols) == 0:
        return w
    return Word(w.text, float(x0 + cols[0]), float(y0 + rows[0]), float(x0 + cols[-1] + 1),
                float(y0 + rows[-1] + 1), w.conf)


def _merge_rows(lines: list[list[Word]]) -> list[list[Word]]:
    """Delovi istog reda (detektor ume da razdvoji red kod velikog razmaka) idu u jedan red,
    kao kod Windows OCR-a; redosled reči sleva nadesno."""
    rows: list[list[Word]] = []
    for ln in sorted(lines, key=lambda l: min(w.y0 for w in l)):
        y0 = min(w.y0 for w in ln)
        y1 = max(w.y1 for w in ln)
        h = y1 - y0
        for row in rows:
            ry0 = min(w.y0 for w in row)
            ry1 = max(w.y1 for w in row)
            overlap = min(y1, ry1) - max(y0, ry0)
            if overlap > 0.6 * min(h, ry1 - ry0):
                gap = min(abs(min(w.x0 for w in ln) - max(w.x1 for w in row)),
                          abs(min(w.x0 for w in row) - max(w.x1 for w in ln)))
                if gap < 3 * h:
                    row.extend(ln)
                    break
        else:
            rows.append(list(ln))
    for row in rows:
        row.sort(key=lambda w: w.x0)
    return rows


# ---------------------------------------------------------------------- stil slova

def styles(gray, lines) -> list[list[tuple[bool, bool]]]:
    """(podebljano, kurziv) za svaku reč. Podebljano: debljina poteza (2·mastilo/ivica)
    u odnosu na visinu reči, poređena sa medijanom strane. Kurziv: nagib pri kome su
    uspravne crte najoštrije (zbir kvadrata profila kolona)."""
    from PIL import Image

    g = np.asarray(gray.convert("L"), np.float32)
    feats = []
    for ln in lines:
        row = []
        for w in ln:
            x0, y0 = max(0, int(w.x0)), max(0, int(w.y0))
            x1, y1 = min(g.shape[1], int(math.ceil(w.x1))), min(g.shape[0], int(math.ceil(w.y1)))
            crop = g[y0:y1, x0:x1]
            if crop.size < 30 or crop.shape[0] < 8 or crop.shape[1] < 8:
                row.append(None)
                continue
            thr = _otsu(crop)
            ink = crop < thr
            area = ink.sum()
            if area < 20:
                row.append(None)
                continue
            edge = ink & ~(np.roll(ink, 1, 0) & np.roll(ink, -1, 0) & np.roll(ink, 1, 1) & np.roll(ink, -1, 1))
            stroke = 2.0 * area / max(1, edge.sum())
            row.append((stroke, float(crop.shape[0]), _slant(ink), len(w.text), sum(c.isalpha() for c in w.text)))
        feats.append(row)
    # uobičajena debljina poteza za visinu slova na ovoj strani: debljina ≈ a·visina + b
    # (b hvata zamućenje skena, koje svakom potezu doda istu širinu); robusno: 2 kruga, bez odstupanja
    pts = [(f[1], f[0]) for row in feats for f in row if f and f[3] >= 3]
    fit = _robust_line(pts)
    if fit is None:
        return [[(False, False)] * len(row) for row in feats]
    ratio = lambda f: f[0] / max(0.5, fit[0] * f[1] + fit[1])   # noqa: E731
    typical = float(np.median([ratio(f) for row in feats for f in row if f and f[3] >= 3]))
    out = []
    for row in feats:
        res = []
        for f in row:
            if not f:
                res.append((False, False))
                continue
            stroke, h, slant, n, letters = f
            bold = n >= 2 and ratio(f) > 1.35 * typical
            # sitan i kratak tekst: nagib nije pouzdan; broj („597“) nema kurziv po kome bi se merilo
            italic = letters >= 3 and h >= 30 and slant > 0.14
            res.append((bold, italic))
        # red u kome je većina dužih reči u kurzivu: i granične reči tog reda su kurziv
        longer = [i for i, f in enumerate(row) if f and f[3] >= 3]
        if longer and sum(res[i][1] for i in longer) >= 0.6 * len(longer):
            res = [(b_, i_ or (f is not None and f[4] >= 1 and f[2] > 0.08)) for (b_, i_), f in zip(res, row)]
        out.append(res)
    return out


def _robust_line(pts):
    """(a, b) za y ≈ a·x + b: najmanji kvadrati, pa ponovo bez tačaka koje odstupaju > 20 %
    (podebljane reči); premalo tačaka ili iste visine -> samo medijana (a = 0)."""
    if len(pts) < 3:
        return None
    xs = np.array([p[0] for p in pts])
    ys = np.array([p[1] for p in pts])
    keep = np.ones(len(xs), bool)
    a, b = 0.0, float(np.median(ys))
    for _ in range(3):
        if np.ptp(xs[keep]) < 4 or keep.sum() < 3:
            a, b = 0.0, float(np.median(ys[keep]))
        else:
            a, b = np.polyfit(xs[keep], ys[keep], 1)
            a = max(0.0, float(a))
            b = float(b)
        pred = a * xs + b
        keep = ys <= 1.2 * np.maximum(pred, 0.5)
    return a, b


def _otsu(a) -> float:
    hist, edges = np.histogram(a, bins=64, range=(0, 255))
    w = hist.astype(np.float64)
    c = (edges[:-1] + edges[1:]) / 2
    best, thr = -1.0, 128.0
    for i in range(1, 64):
        w0, w1 = w[:i].sum(), w[i:].sum()
        if w0 == 0 or w1 == 0:
            continue
        m0, m1 = (w[:i] * c[:i]).sum() / w0, (w[i:] * c[i:]).sum() / w1
        v = w0 * w1 * (m0 - m1) ** 2
        if v > best:
            best, thr = v, c[i]
    return thr


def _slant(ink) -> float:
    """Nagib desno (kurziv) kao tg ugla: pomeranje kolona po visini koje izoštrava profil."""
    h, w = ink.shape
    ys, xs = np.nonzero(ink)
    if len(xs) < 20:
        return 0.0
    best_s, best_v = 0.0, -1.0
    for s in np.linspace(-0.1, 0.45, 23):
        sx = np.round(xs + (ys - h / 2) * s).astype(int)
        sx -= sx.min()
        prof = np.bincount(sx, minlength=w + int(h * 0.5) + 2).astype(np.float64)
        v = float((prof ** 2).sum())
        if v > best_v:
            best_s, best_v = s, v
    return float(best_s)
