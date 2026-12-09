"""Provera prevoda za Konverter fajlova.

    py -I -X utf8 tools\\i18n_check.py [--putanja konverter] [--spisak] [--visak] [--samo-prevodi]

Skenira sve .py/.pyw u konverter\\ (bez tests\\ i integration\\) i prijavljuje:
  1. ključeve iz t("...") / tn(n, "...", …) koji nemaju engleski prevod u i18n_en.py,
     i prevode čiji se {placeholder}-i ne slažu sa ključem;
  2. verovatne tekstove za korisnika koji NISU umotani u t() — string literali sa
     srpskim slovima ili rečenicama unutar text=, title=, messagebox.*, filedialog.*,
     FlatButton(...), raise …Error("..."), .title(...), .set_text(...) i sličnog.
     Uz f-string se predlaže ključ sa {imenima}. Red sa komentarom „# i18n: ne“ se preskače,
     kao i log.*, re.*, docstring-ovi i blok `if __name__ == "__main__":`.
--spisak   na kraju ispiše nedostajuće ključeve kao redove za i18n_en.py
--visak    prijavi i prevode koje kod više ne koristi
Izlazni kod: 0 = sve u redu, 1 = ima nalaza.
"""

from __future__ import annotations

import argparse
import ast
import importlib.util
import re
import string
import sys
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent / "konverter"
EXTRA = [Path(__file__).resolve().parent.parent / "installer"]  # setup.exe i Deinstaliraj.exe koriste isti katalog
SKIP_DIRS = {"tests", "integration", "__pycache__", "build", "dist"}
SKIP_FILES = {"i18n_en.py", "i18n_es.py", "i18n_de.py"}
OTHER = ("es", "de")   # ostali katalozi: moraju imati sve ključeve iz koda, sa istim placeholder-ima

SERBIAN = re.compile(r"[čćšđžČĆŠĐŽ]")
WORD = re.compile(r"[A-Za-zčćšđžČĆŠĐŽ]{2,}")
PRAGMA = re.compile(r"#\s*i18n:\s*ne\b")

T_FUNCS = {"t": 0, "tn": 1}           # ime funkcije -> indeks argumenta koji je ključ
UI_KEYWORDS = {"text", "title", "message", "label", "detail", "tooltip", "prompt", "heading"}
# U ovim pozivima se prijavljuje i jedna reč („Konvertuj“), ne samo rečenica
STRONG_UI_FUNCS = {
    "showerror", "showinfo", "showwarning", "askyesno", "askokcancel", "askyesnocancel", "askretrycancel",
    "askquestion", "askstring", "askinteger", "title", "wm_title", "set_text", "FlatButton", "Segmented",
    "create_text",
}
NEUTRAL = {"word", "powerpoint", "excel", "pdf", "office", "microsoft", "ok", "png", "jpg", "jpeg", "tiff",
           "docx", "pptx", "xlsx", "csv", "ocr", "windows", "segoe", "ui", "bold", "italic", "normal", "underline"}
STYLE_KEYWORDS = {"font", "cursor", "anchor", "bg", "fg", "background", "foreground", "style", "relief", "state",
                  "compound", "justify", "sticky", "side", "fill", "orient", "mode", "selectmode", "show", "tags",
                  "encoding", "errors", "format", "key", "value", "variable", "icon", "default", "parent",
                  "filetypes", "defaultextension", "initialdir", "initialfile"}
# Dodela ovim imenima (x = "…", self.message = "…") je skoro uvek tekst za korisnika
UI_TARGETS = {"text", "msg", "message", "dialog_message", "title", "hint", "label", "status_text", "detail"}
UI_FUNCS = {
    "showerror", "showinfo", "showwarning", "askyesno", "askokcancel", "askyesnocancel", "askretrycancel",
    "askquestion", "askopenfilename", "askopenfilenames", "asksaveasfilename", "askdirectory", "askstring",
    "askinteger", "title", "set_text", "FlatButton", "Segmented", "Label", "Button", "Radiobutton",
    "Checkbutton", "LabelFrame", "create_text", "heading", "add_command", "add_cascade", "add_checkbutton",
    "add_radiobutton", "wm_title", "Toplevel",
}
LOG_OBJECTS = {"log", "logger", "logging", "_log"}
SKIP_CALL_OBJECTS = LOG_OBJECTS | {"re", "winreg", "os", "subprocess", "struct", "json"}


@dataclass
class Finding:
    file: str
    line: int
    text: str
    hint: str = ""


def _name(func: ast.AST) -> str:
    if isinstance(func, ast.Name):
        return func.id
    if isinstance(func, ast.Attribute):
        return func.attr
    return ""


def _owner(func: ast.AST) -> str:
    if isinstance(func, ast.Attribute) and isinstance(func.value, ast.Name):
        return func.value.id
    return ""


def placeholders(text: str) -> set[str]:
    out = set()
    try:
        for _, field, _, _ in string.Formatter().parse(text):
            if field is not None:
                out.add(re.split(r"[.\[!:]", field)[0])
    except ValueError:
        out.add("<neispravne zagrade>")
    return out


def _placeholder_name(expr: ast.AST, used: dict[str, str]) -> str:
    src = ast.unparse(expr)
    for name, s in used.items():
        if s == src:
            return name
    if isinstance(expr, ast.Name):
        base = expr.id
    elif isinstance(expr, ast.Attribute):
        base = expr.attr
    elif isinstance(expr, ast.Call) and _name(expr.func) == "len" and expr.args:
        base = "n"
    else:
        base = "x"
    name, i = base, 2
    while name in used:
        name, i = f"{base}{i}", i + 1
    used[name] = src
    return name


def suggest_key(node: ast.JoinedStr) -> tuple[str, str]:
    """f"Strana {i} od {n}" -> ('Strana {i} od {n}', 'i=i, n=n')."""
    parts, args, used = [], [], {}
    for v in node.values:
        if isinstance(v, ast.Constant):
            parts.append(str(v.value).replace("{", "{{").replace("}", "}}"))
        elif isinstance(v, ast.FormattedValue):
            known = len(used)
            name = _placeholder_name(v.value, used)
            spec = ""
            if v.format_spec is not None:
                spec = ":" + "".join(str(x.value) for x in v.format_spec.values if isinstance(x, ast.Constant))
            parts.append("{" + name + spec + "}")
            if len(used) > known:
                args.append(f"{name}={ast.unparse(v.value)}")
    return "".join(parts), ", ".join(args)


def _literal_text(node: ast.AST) -> str | None:
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    if isinstance(node, ast.JoinedStr):
        return "".join(str(v.value) if isinstance(v, ast.Constant) else "{}" for v in node.values)
    return None


class Scanner(ast.NodeVisitor):
    def __init__(self, rel: str, source: str):
        self.rel = rel
        self.lines = source.splitlines()
        self.keys: list[tuple[str, str, int, str]] = []      # (vrsta t|tn, ključ, red, fajl)
        self.dynamic: list[Finding] = []
        self.untranslated: list[Finding] = []
        self.parents: dict[ast.AST, ast.AST] = {}

    def scan(self, tree: ast.AST):
        for parent in ast.walk(tree):
            for child in ast.iter_child_nodes(parent):
                self.parents[child] = parent
        self.docstrings = set()
        for n in ast.walk(tree):
            if isinstance(n, (ast.Module, ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)) and n.body:
                first = n.body[0]
                if isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant):
                    self.docstrings.add(first.value)
        self.main_blocks = [(n.lineno, n.end_lineno) for n in ast.walk(tree)
                            if isinstance(n, ast.If) and _is_main_guard(n.test)]
        for n in ast.walk(tree):
            if isinstance(n, ast.Call):
                self._call(n)
            elif isinstance(n, ast.JoinedStr) or (isinstance(n, ast.Constant) and isinstance(n.value, str)):
                if not isinstance(self.parents.get(n), (ast.JoinedStr, ast.FormattedValue)):
                    self._string(n)

    def _call(self, call: ast.Call):
        name = _name(call.func)
        if name not in T_FUNCS or _owner(call.func) not in ("", "i18n"):
            return
        idx = T_FUNCS[name]
        if len(call.args) <= idx:
            return
        arg = call.args[idx]
        if isinstance(arg, ast.Constant) and isinstance(arg.value, str):
            self.keys.append((name, arg.value, call.lineno, self.rel))
            if name == "tn":
                for extra in call.args[idx + 1:idx + 3]:
                    if not (isinstance(extra, ast.Constant) and isinstance(extra.value, str)):
                        self.dynamic.append(Finding(self.rel, call.lineno, ast.unparse(call)[:90],
                                                    "oblici za tn() moraju biti literali"))
        elif isinstance(arg, ast.JoinedStr):
            key, args = suggest_key(arg)
            self.dynamic.append(Finding(self.rel, call.lineno, ast.unparse(arg)[:90],
                                        f"f-string u {name}() se ne prevodi; koristi {name}(\"{key}\", {args})"))
        else:
            self.dynamic.append(Finding(self.rel, call.lineno, ast.unparse(arg)[:90],
                                        "ključ nije literal: prevod mora postojati za svaku moguću vrednost"))

    def _context(self, node: ast.AST) -> str | None:
        """'skip' | 'strong' | 'ui' | None (običan kod)."""
        if node in self.docstrings:
            return "skip"
        line = getattr(node, "lineno", 0)
        if any(a <= line <= b for a, b in self.main_blocks):
            return "skip"
        ui = strong = False
        first_call = True
        cur, child = self.parents.get(node), node
        if isinstance(cur, ast.Tuple) and len(cur.elts) == 2 and cur.elts[0] is node:
            return "skip"  # (ključ, tekst) u Segmented/Radiobutton listama
        while cur is not None:
            if isinstance(cur, ast.Call):
                fname, owner = _name(cur.func), _owner(cur.func)
                if fname in T_FUNCS and owner in ("", "i18n"):
                    return "skip"
                if owner in SKIP_CALL_OBJECTS or fname in ("compile", "getLogger", "startswith", "endswith",
                                                          "split", "replace", "strip", "encode", "decode"):
                    return "skip"
                error = fname.endswith(("Error", "Exception"))
                if first_call and child is not cur.func and not (fname in UI_FUNCS or error):
                    return None  # argument neke druge funkcije (rec.get("target") unutar text=…)
                first_call = False
                if fname in UI_FUNCS:
                    ui = True
                if fname in STRONG_UI_FUNCS or error:
                    strong = True
            elif isinstance(cur, ast.keyword):
                if cur.arg in STYLE_KEYWORDS:
                    return "skip"
                if cur.arg in UI_KEYWORDS:
                    ui = strong = True
            elif isinstance(cur, (ast.Assign, ast.AnnAssign)):
                targets = cur.targets if isinstance(cur, ast.Assign) else [cur.target]
                if any(_target_name(tg) in UI_TARGETS for tg in targets):
                    ui = strong = True
            elif isinstance(cur, ast.Dict) and any(child is k for k in cur.keys):
                return "skip"
            elif isinstance(cur, ast.Subscript) and child is cur.slice:
                return "skip"
            elif isinstance(cur, ast.Compare):
                return "skip"
            elif isinstance(cur, ast.Raise):
                ui = True
            elif isinstance(cur, ast.If) and _is_main_guard(cur.test):
                return "skip"
            child, cur = cur, self.parents.get(cur)
        return "strong" if strong else "ui" if ui else None

    def _string(self, node: ast.AST):
        text = _literal_text(node)
        if not text or not WORD.search(text):
            return
        line = getattr(node, "lineno", 0)
        end = getattr(node, "end_lineno", line) or line
        if any(PRAGMA.search(self.lines[i - 1]) for i in range(line, end + 1) if 0 < i <= len(self.lines)):
            return
        ctx = self._context(node)
        if ctx == "skip":
            return
        sentence = bool(re.search(r"[A-Za-zčćšđžČĆŠĐŽ]{2,}[ ,.:;!?…]+[A-Za-zčćšđžČĆŠĐŽ]", text))
        words = {w.lower() for w in WORD.findall(re.sub(r"\w+=\{\}", "", text))}
        if not words - NEUTRAL:
            return  # samo imena formata i programa
        if not (SERBIAN.search(text) or (ctx == "ui" and sentence) or ctx == "strong"):
            return
        if not SERBIAN.search(text) and (re.search(r"[\\/*]|^\.\w", text)
                                         or (ctx != "strong" and re.fullmatch(r"[\w.:?\-]+", text))):
            return  # putanje, ekstenzije, identifikatori
        hint = ""
        if isinstance(node, ast.JoinedStr):
            key, args = suggest_key(node)
            hint = f't("{key}", {args})'
        self.untranslated.append(Finding(self.rel, line, text if len(text) <= 100 else text[:97] + "…", hint))


def _target_name(node: ast.AST) -> str:
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        return node.attr
    return ""


def _is_main_guard(test: ast.AST) -> bool:
    return (isinstance(test, ast.Compare) and isinstance(test.left, ast.Name) and test.left.id == "__name__"
            and any(isinstance(c, ast.Constant) and c.value == "__main__" for c in test.comparators))


def load_catalog(root: Path, code: str = "en") -> dict:
    path = root / f"i18n_{code}.py"
    if not path.exists():
        return {}
    spec = importlib.util.spec_from_file_location(f"_i18n_{code}_check", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return dict(mod.MESSAGES)


def source_files(root: Path) -> list[Path]:
    out = []
    for p in sorted(root.rglob("*")):
        if p.suffix not in (".py", ".pyw") or p.name in SKIP_FILES:
            continue
        if any(part in SKIP_DIRS for part in p.relative_to(root).parts[:-1]):
            continue
        out.append(p)
    return out


def check(root: Path = ROOT, extra: list[Path] | None = None) -> dict:
    """Vraća rečnik sa nalazima (koristi ga i test). Uz podrazumevani koren skenira se i fascikla installer."""
    catalog = load_catalog(root)
    if extra is None:
        extra = [d for d in EXTRA if d.is_dir()] if root == ROOT else []
    files = [(p, str(p.relative_to(root))) for p in source_files(root)]
    files += [(p, str(p.relative_to(d.parent))) for d in extra for p in source_files(d)]
    keys, dynamic, untranslated, errors = [], [], [], []
    for path, rel in files:
        src = path.read_text(encoding="utf-8")
        try:
            tree = ast.parse(src, filename=rel)
        except SyntaxError as e:
            errors.append(Finding(rel, e.lineno or 0, f"sintaksna greška: {e.msg}"))
            continue
        sc = Scanner(rel, src)
        sc.scan(tree)
        keys += sc.keys
        dynamic += sc.dynamic
        untranslated += sc.untranslated

    missing: dict[str, list[tuple[str, int, str]]] = {}
    mismatch: list[Finding] = []
    for kind, key, line, rel in keys:
        if key not in catalog:
            missing.setdefault(key, []).append((rel, line, kind))
            continue
        val = catalog[key]
        want = placeholders(key) | ({"n"} if kind == "tn" else set())
        forms = [val] if isinstance(val, str) else list(val)
        if kind == "tn" and isinstance(val, str):
            mismatch.append(Finding(rel, line, key, "za tn() prevod treba da bude par (jednina, množina)"))
        for f in forms:
            got = placeholders(f)
            if got - want or (kind == "t" and want - got):
                mismatch.append(Finding(rel, line, key, f"placeholder-i se ne slažu: ključ {sorted(want)}, "
                                                        f"prevod {sorted(got)}"))
    used = {k for _, k, _, _ in keys}
    unused = sorted(k for k in catalog if k not in used)
    return {"catalog": catalog, "keys": keys, "missing": missing, "mismatch": mismatch, "dynamic": dynamic,
            "untranslated": untranslated, "unused": unused, "errors": errors}


def _py(s: str) -> str:
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n") + '"'


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Provera prevoda (t() ključevi i neprevedeni tekstovi).")
    ap.add_argument("--putanja", type=Path, default=ROOT, help="fascikla sa kodom (podrazumevano konverter\\)")
    ap.add_argument("--spisak", action="store_true", help="ispiši nedostajuće ključeve kao redove za i18n_en.py")
    ap.add_argument("--visak", action="store_true", help="prijavi i prevode koje kod ne koristi")
    ap.add_argument("--samo-prevodi", action="store_true", help="ne traži neumotane tekstove")
    a = ap.parse_args(argv)
    r = check(a.putanja.resolve())
    bad = 0

    def section(title, items):
        nonlocal bad
        if items:
            bad += len(items)
            print(f"\n== {title} ({len(items)})")
        return items

    for f in section("Sintaksne greške", r["errors"]):
        print(f"  {f.file}:{f.line}  {f.text}")
    for key, where in section("Ključevi bez engleskog prevoda", sorted(r["missing"].items(),
                                                                       key=lambda kv: kv[1][0][:2])):
        loc = ", ".join(f"{rel}:{line}" for rel, line, _ in where[:3]) + (" …" if len(where) > 3 else "")
        print(f"  {loc}\n      {key!r}")
    for f in section("Prevodi koji ne odgovaraju ključu", r["mismatch"]):
        print(f"  {f.file}:{f.line}  {f.text!r}\n      {f.hint}")
    used = {k: kind for _, k, kind, _ in r["keys"]}
    for code in OTHER:
        if not (a.putanja.resolve() / f"i18n_{code}.py").exists():
            continue                       # projekat bez tog jezika
        cat = load_catalog(a.putanja.resolve(), code)
        missing = sorted(k for k in used if k not in cat and k in r["catalog"])
        for k in section(f"Ključevi bez prevoda u i18n_{code}.py", missing):
            print(f"  {k!r}")
        wrong = []
        for k, kind in used.items():
            if k not in cat:
                continue
            forms = cat[k] if isinstance(cat[k], tuple) else (cat[k],)
            if kind == "tn" and not isinstance(cat[k], tuple):
                wrong.append((k, "tn ključ traži par (jednina, množina)"))
            want = placeholders(k) | ({"n"} if kind == "tn" else set())
            for f in forms:
                got = placeholders(f)
                if got - want or (kind != "tn" and got != placeholders(k)):
                    wrong.append((k, f"placeholder-i: {sorted(got)}"))
        for k, why in section(f"Prevodi u i18n_{code}.py koji ne odgovaraju ključu", wrong):
            print(f"  {k!r}")
            print(f"      {why}")
    if r["dynamic"]:  # samo upozorenje: ne kvari izlazni kod
        print(f"\n== Ključevi koji nisu literal ({len(r['dynamic'])}) — proveri ručno")
        for f in r["dynamic"]:
            print(f"  {f.file}:{f.line}  {f.text}\n      {f.hint}")
    if not a.samo_prevodi:
        for f in section("Verovatni tekstovi za korisnika bez t()", r["untranslated"]):
            print(f"  {f.file}:{f.line}  {f.text!r}" + (f"\n      predlog: {f.hint}" if f.hint else ""))
    if a.visak and r["unused"]:
        print(f"\n== Prevodi koje kod ne koristi ({len(r['unused'])}) — samo informacija")
        for k in r["unused"]:
            print(f"  {k!r}")
    if a.spisak and r["missing"]:
        print("\n# --- za i18n_en.py (MESSAGES) ---")
        for key, where in r["missing"].items():
            val = "(\"\", \"\")" if where[0][2] == "tn" else '""'
            print(f"    {_py(key)}: {val},  # {where[0][0]}:{where[0][1]}")

    print(f"\nKljučeva u kodu: {len({k for _, k, _, _ in r['keys']})}, prevoda u katalogu: {len(r['catalog'])}, "
          f"nalaza: {bad}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
