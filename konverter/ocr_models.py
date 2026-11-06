"""Modeli za OCR i strukturu strane (PaddleOCR / PaddlePaddle, ONNX) — spisak, provera, preuzimanje.

Aplikacija modele nosi sa sobom (fascikla „modeli“ pored exe-a); preuzimaju se samo pri
pravljenju instalera (installer\\build.py) ili ručno: py -I -X utf8 konverter\\ocr_models.py
Svaki model se proverava SHA-256 vrednošću (OCR: zvanični registar RapidOCR-a v3.10.0;
raspored i tabele: LFS heš zvaničnih PaddlePaddle ONNX repozitorijuma na Hugging Face-u).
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

HF = "https://huggingface.co/PaddlePaddle/"

# Struktura strane (doc_structure.py): raspored i tabele — zvanični ONNX modeli PaddlePaddle-a
STRUCTURE = {
    "layout": (HF + "PP-DocLayoutV3_onnx/resolve/main/inference.onnx",
               "45bf71750b00739a41fc209f132eb104a4d6b5bb29483c9078164d8b87cf28ba", "layout_PP-DocLayoutV3.onnx"),
    "table": (HF + "SLANet_plus_onnx/resolve/main/inference.onnx",
              "7790c0c13ce064782c9d22ebeb16b4da8216f83d3ba576da962c106ef58386da", "table_SLANet_plus.onnx"),
    "table_cls": (HF + "PP-LCNet_x1_0_table_cls_onnx/resolve/main/inference.onnx",
                  "f8e4cb1b58a29bebd36852edcb238b53e0acefa75116a8a4db443f13dbc72b0b", "table_cls_PP-LCNet.onnx"),
}

# Formule: PP-FormulaNet-plus S nema zvanični ONNX; pravi ga tools\formule_onnx.py (Paddle -> ONNX)
# iz zvaničnih težina (SHA-256 izvora je u tom alatu). Bez njega formule ostaju slike.
FORMULA = {
    "formula": "formula_PP-FormulaNet_plus-S.onnx",
    "formula_tokenizer": "formula_tokenizer.json",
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
    if key in MODELS:
        return model_dir() / Path(MODELS[key][0]).name
    if key in STRUCTURE:
        return model_dir() / STRUCTURE[key][2]
    return model_dir() / FORMULA[key]


def available() -> bool:
    return all(path(k).is_file() for k in MODELS)


def all_keys() -> list[str]:
    return [*MODELS, *STRUCTURE, *FORMULA]


def _sha(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def _download(url: str, sha: str, p: Path, verbose: bool) -> None:
    if p.is_file() and _sha(p) == sha:
        return
    if verbose:
        print(f"preuzimam {url}", flush=True)
    tmp = p.with_suffix(".part")
    req = urllib.request.Request(url, headers={"User-Agent": "KonverterFajlova-build"})
    with urllib.request.urlopen(req, timeout=120) as r, open(tmp, "wb") as out:
        while True:
            block = r.read(1 << 20)
            if not block:
                break
            out.write(block)
    got = _sha(tmp)
    if got != sha:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"SHA-256 se ne slaže za {url}: {got}")  # i18n: ne
    os.replace(tmp, p)


def ensure(verbose: bool = True) -> Path:
    """Preuzmi modele koji nedostaju i proveri SHA-256. Vraća fasciklu. Model formula se ne
    preuzima (pravi ga tools\\formule_onnx.py); ako ga nema, formule ostaju slike."""
    d = model_dir()
    d.mkdir(parents=True, exist_ok=True)
    for rel, sha in MODELS.values():
        _download(BASE + rel, sha, d / Path(rel).name, verbose)
    for url, sha, name in STRUCTURE.values():
        _download(url, sha, d / name, verbose)
    lines = ["Modeli: PaddleOCR / PaddlePaddle (Apache 2.0)",
             "OCR: ONNX iz RapidOCR v3.10.0; raspored i tabele: zvanični PaddlePaddle ONNX (Hugging Face)"]  # i18n: ne
    lines += [f"{Path(rel).name}  {sha}  {BASE + rel}" for rel, sha in MODELS.values()]
    lines += [f"{name}  {sha}  {url}" for url, sha, name in STRUCTURE.values()]
    f = d / FORMULA["formula"]
    if f.is_file():
        lines.append(f"{f.name}  {_sha(f)}  PaddlePaddle/PP-FormulaNet_plus-S, Paddle -> ONNX (tools\\formule_onnx.py)")
    elif verbose:
        print("model formula nije napravljen (tools\\formule_onnx.py): formule ostaju slike", flush=True)  # i18n: ne
    (d / "izvori.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return d


if __name__ == "__main__":
    d = ensure()
    for k in all_keys():
        p = path(k)
        print(f"{k:18} {p.name:52} {p.stat().st_size / 1e6 if p.exists() else 0:6.1f} MB")
    print("modeli:", d)
