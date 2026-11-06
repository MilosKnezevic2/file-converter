"""Pravi ONNX model za prepoznavanje formula (PP-FormulaNet-plus S) iz zvaničnih Paddle težina.

PaddlePaddle ne objavljuje ONNX za ovaj model, pa se konvertuje jednom, pre build-a instalera:

  1. Prenosivi Python 3.12 x64 (paddle2onnx 2.x nema verziju za 3.13), npr. u %TEMP%\\py312:
       python-3.12.10-embed-amd64.zip sa python.org, u python312._pth otkomentarisati „import site“
       i dodati „Lib/site-packages“, pa get-pip.py
  2. <py312>\\python.exe -m pip install paddlepaddle==3.1.1 paddle2onnx==2.1.0 onnx pyyaml
     (paddle 3.2+ ruši paddle2onnx 2.1.0: „DLL load failed“)
  3. <py312>\\python.exe -X utf8 tools\\formule_onnx.py

Rezultat (konverter\\modeli): formula_PP-FormulaNet_plus-S.onnx i formula_tokenizer.json.
Ispravke grafa posle paddle2onnx (bez njih onnxruntime odbija model):
  * oblici u podgrafovima petlje generisanja se brišu (paddle2onnx upisuje pogrešan rang);
  * izlaz „then“ grane If čvora koji nosi brojač kroz petlju postaje skalar, kao početna
    vrednost (inače onnxruntime javlja „shape {} vs {1}“ u drugom koraku petlje).
Model i težine: Apache 2.0 (PaddlePaddle / PaddleOCR).
"""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path

REPO = "https://huggingface.co/PaddlePaddle/PP-FormulaNet_plus-S/resolve/main/"
FILES = {"inference.json": None, "inference.yml": None, "config.json": None,
         "inference.pdiparams": "e464f94412feaa98f8791eacc84684f887b3569e30e80c52b8112e9cf7d4069b"}
OUT = Path(__file__).resolve().parent.parent / "konverter" / "modeli"


def sha(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def download(work: Path) -> None:
    for name, want in FILES.items():
        p = work / name
        if not p.exists():
            print("preuzimam", name, flush=True)
            req = urllib.request.Request(REPO + name, headers={"User-Agent": "KonverterFajlova-build"})
            with urllib.request.urlopen(req, timeout=300) as r, open(p, "wb") as f:
                while block := r.read(1 << 20):
                    f.write(block)
        if want and sha(p) != want:
            raise SystemExit(f"SHA-256 se ne slaže za {name}")


def convert(work: Path) -> Path:
    raw = work / "formula_raw.onnx"
    exe = Path(sys.executable).parent / "Scripts" / "paddle2onnx.exe"
    cmd = [str(exe) if exe.exists() else "paddle2onnx", "--model_dir", str(work),
           "--model_filename", "inference.json", "--params_filename", "inference.pdiparams",
           "--save_file", str(raw), "--opset_version", "17"]
    subprocess.run(cmd, check=True)
    return raw


def fix(raw: Path, dst: Path) -> None:
    import numpy as np
    import onnx
    from onnx import helper, numpy_helper

    m = onnx.load(str(raw))

    def clear(g, top):
        for coll in ([] if top else [g.output]) + [g.value_info]:
            for v in coll:
                if v.type.HasField("tensor_type") and v.type.tensor_type.HasField("shape"):
                    v.type.tensor_type.ClearField("shape")
        for node in g.node:
            for a in node.attribute:
                if a.type == onnx.AttributeProto.GRAPH:
                    clear(a.g, False)
                for sg in a.graphs:
                    clear(sg, False)

    clear(m.graph, True)
    fixed = 0
    for loop in (n for n in m.graph.node if n.op_type == "Loop"):
        body = next(a.g for a in loop.attribute if a.name == "body")
        carried = {i.name for i in body.input[2:]}
        for ifn in (n for n in body.node if n.op_type == "If"):
            then = next(a.g for a in ifn.attribute if a.name == "then_branch")
            other = next(a.g for a in ifn.attribute if a.name == "else_branch")
            # grana „else“ samo prosleđuje vrednost iz petlje (skalar); „then“ računa novu ([1])
            passthru = [n for n in other.node if n.op_type == "Identity" and n.input[0] in carried]
            if not passthru:
                continue
            k = list(other.output).index(next(o for o in other.output if o.name == passthru[0].output[0]))
            target = then.output[k].name
            prod = next((n for n in then.node if target in n.output), None)
            if prod is None or prod.op_type != "Identity":
                continue
            src = prod.input[0]
            c = helper.make_node("Constant", [], [f"kf.scalar_shape{fixed}"],
                                 value=numpy_helper.from_array(np.zeros((0,), np.int64), f"kf.ss{fixed}"))
            r = helper.make_node("Reshape", [src, f"kf.scalar_shape{fixed}"], [f"kf.scalar{fixed}"],
                                 name=f"kf.Reshape.scalar{fixed}")
            pos = list(then.node).index(prod)
            then.node.insert(pos, r)
            then.node.insert(pos, c)
            prod.input[0] = f"kf.scalar{fixed}"
            fixed += 1
    print("ispravljenih grana:", fixed, flush=True)
    onnx.save(m, str(dst))


def tokenizer(work: Path, dst: Path) -> None:
    import yaml

    y = yaml.safe_load(open(work / "inference.yml", encoding="utf-8"))
    tok = y["PostProcess"]["character_dict"]["fast_tokenizer_file"]
    dst.write_text(json.dumps(tok, ensure_ascii=False), encoding="utf-8")


def check(model: Path, tok: Path) -> None:
    """Probna formula: model mora da vrati smislen LaTeX (onnxruntime)."""
    sys.path.insert(0, str(OUT.parent))
    import os

    os.environ["KONVERTER_MODELI"] = str(OUT)
    import doc_structure
    from PIL import Image, ImageDraw, ImageFont

    img = Image.new("RGB", (420, 90), "white")
    ImageDraw.Draw(img).text((20, 15), "E = mc", font=ImageFont.truetype("cambria.ttc", 48), fill="black")
    ImageDraw.Draw(img).text((170, 5), "2", font=ImageFont.truetype("cambria.ttc", 28), fill="black")
    an = doc_structure.Analyzer.__new__(doc_structure.Analyzer)
    an.formula = doc_structure._session("formula")
    an.tokens = doc_structure._Tokenizer(tok)
    b = doc_structure.Block("formula", (0, 0, img.width, img.height))
    print("probna formula:", an._formula(img, b), flush=True)


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.gettempdir()) / "kf_formule"
    work.mkdir(exist_ok=True)
    download(work)
    raw = convert(work)
    model = OUT / "formula_PP-FormulaNet_plus-S.onnx"
    fix(raw, model)
    tok = OUT / "formula_tokenizer.json"
    tokenizer(work, tok)
    print(f"{model.name}: {model.stat().st_size / 1e6:.1f} MB, SHA-256 {sha(model)}")
    try:
        check(model, tok)
    except Exception as e:  # provera traži onnxruntime u ovom Pythonu
        print("probna formula preskočena:", e)
    return 0


if __name__ == "__main__":
    sys.exit(main())
