"""Modeli za OCR (PaddleOCR PP-OCRv6/v5, ONNX) — spisak, provera i preuzimanje za build.

Aplikacija modele nosi sa sobom (fascikla „modeli“ pored exe-a); preuzimaju se samo pri
pravljenju instalera (installer\\build.py) ili ručno: py -I -X utf8 konverter\\ocr_models.py
Svaki model se proverava SHA-256 vrednošću iz zvaničnog registra RapidOCR-a (v3.10.0).
"""

from __future__ import annotations

import hashlib
import os
import sys
import urllib.request
from pathlib import Path

BASE = "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.10.0/onnx/"

MODELS = {
    # detekcija redova teksta (višejezična)
    "det": ("PP-OCRv6/det/PP-OCRv6_det_medium.onnx",
            "92078b7355007ccfffcd4c8cd441a3afd4538904d06881b29a155e1e679907c2"),
    # prepoznavanje: latinična pisma (srpska latinica, engleski, nemački…) + kineski/japanski
    "rec_latin": ("PP-OCRv6/rec/PP-OCRv6_rec_medium.onnx",
                  "eef444829dbbe18d7fea59a3f6eb75647518d2b3a9568d27c92e42940204894b"),
    # prepoznavanje: ćirilica (srpska, ruska, bugarska, ukrajinska…)
    "rec_cyrillic": ("PP-OCRv5/rec/cyrillic_PP-OCRv5_rec_mobile.onnx",
                     "90f761b4bfcce0c8c561c0cb5c887b0971d3ec01c32164bdf7374a35b0982711"),
    # orijentacija reda (0° / 180°)
    "cls": ("PP-OCRv5/cls/ch_PP-LCNet_x1_0_textline_ori_cls_server.onnx",
            "7d3c02ef6c7da8ae08b4347cc7695b2081aae68c325d64375724ecf39c99e743"),
}


def model_dir() -> Path:
    """Fascikla sa modelima: pored exe-a u instaliranoj aplikaciji, inače konverter\\modeli
    (ili KONVERTER_MODELI za testove)."""
    env = os.environ.get("KONVERTER_MODELI")
    if env:
        return Path(env)
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent / "modeli"
    return Path(__file__).resolve().parent / "modeli"


def path(key: str) -> Path:
    return model_dir() / Path(MODELS[key][0]).name


def available() -> bool:
    return all(path(k).is_file() for k in MODELS)


def _sha(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def ensure(verbose: bool = True) -> Path:
    """Preuzmi modele koji nedostaju i proveri SHA-256 svih. Vraća fasciklu."""
    d = model_dir()
    d.mkdir(parents=True, exist_ok=True)
    for key, (rel, sha) in MODELS.items():
        p = d / Path(rel).name
        if p.is_file() and _sha(p) == sha:
            continue
        if verbose:
            print(f"preuzimam {rel}", flush=True)
        tmp = p.with_suffix(".part")
        req = urllib.request.Request(BASE + rel, headers={"User-Agent": "KonverterFajlova-build"})
        with urllib.request.urlopen(req, timeout=120) as r, open(tmp, "wb") as out:
            while True:
                block = r.read(1 << 20)
                if not block:
                    break
                out.write(block)
        got = _sha(tmp)
        if got != sha:
            tmp.unlink(missing_ok=True)
            raise RuntimeError(f"SHA-256 se ne slaže za {rel}: {got}")  # i18n: ne
        os.replace(tmp, p)
    (d / "izvori.txt").write_text(
        "Modeli: PaddleOCR (Apache 2.0), ONNX iz RapidOCR v3.10.0 (Apache 2.0)\n"
        + "".join(f"{Path(rel).name}  {sha}  {BASE + rel}\n" for rel, sha in MODELS.values()), encoding="utf-8")
    return d


if __name__ == "__main__":
    d = ensure()
    for k in MODELS:
        print(f"{k:13} {path(k).name:52} {path(k).stat().st_size / 1e6:6.1f} MB")
    print("modeli:", d)
