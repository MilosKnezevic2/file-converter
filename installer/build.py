"""Pravi dist\\<APP_ID>-setup-<verzija>.exe: aplikaciju (PyInstaller onedir), Deinstaliraj.exe i setup.exe
sa ugrađenim paket.zip. Radi u %TEMP%\\kf_build (kratka putanja zbog MAX_PATH).

    py -I -X utf8 installer\\build.py               pun build
    py -I -X utf8 installer\\build.py --clean       i bez PyInstaller keša
    py -I -X utf8 installer\\build.py --meni ne     paket ne poziva --registruj-meni (podrazumevano: auto)
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "konverter"
INST = ROOT / "installer"
DIST = ROOT / "dist"
WORK = Path(tempfile.gettempdir()) / "kf_build"
ICON = SRC / "ikona.ico"

sys.path.insert(0, str(SRC))
import version  # noqa: E402

SKIP_DIRS = {"tests", "integration", "__pycache__", "build", "dist", "_out"}
DATA_EXT = {".ico", ".png", ".gif", ".json"}
# pptx, pypdfium2, openpyxl i tkinterdnd2 (samo win-arm64) imaju hook-ove u pyinstaller-hooks-contrib;
# --collect-all za pymupdf bi vukao i mupdf-devel (.lib + zaglavlja, ~6 MB)
COLLECT = ["--hidden-import", "pymupdf", "--collect-submodules", "pymupdf", "--collect-binaries", "pymupdf",
           "--hidden-import", "tkinterdnd2", "--hidden-import", "PIL.ImageTk", "--hidden-import", "win32crypt",
           "--collect-submodules", "fontTools.subset", "--collect-submodules", "fontTools.ttLib.tables"]
OPTIONAL_COLLECT = ["winrt", "pillow_heif"]   # uvoze se lenjo (OCR, HEIC); samo ako su instalirani
OPTIONAL_IMPORTS = ["_pillow_heif", "pystray._win32"]   # isto; pystray (ikonica za --pozadina) nije obavezan
# Pythonwin/MFC, delovi lxml-a i stdlib-a koje niko ne koristi; pdfplumber/pdfminer/cryptography više
# ne koristi nijedna konverzija (PDF → Excel je PyMuPDF). ssl ostaje (updater, https).
EXCLUDE = ["win32ui", "pywin", "win32uiole", "dde", "win32trace",
           "lxml.objectify", "lxml.html", "lxml.isoschematron", "lxml.cssselect",
           "tkinter.test", "unittest", "pydoc", "doctest", "lib2to3", "xmlrpc", "pdb",
           "pdfplumber", "pdfminer", "cryptography", "charset_normalizer"]
# Tcl vremenske zone i poruke, Tk slike i demo-i, Tcl kodne strane koje aplikacija ne koristi
PRUNE = ["_tcl_data/tzdata", "_tcl_data/msgs", "_tk_data/images", "_tk_data/demos", "pymupdf/mupdf-devel"]
KEEP_ENC = {"utf-8.enc", "ascii.enc", "unicode.enc", "iso8859-1.enc", "iso8859-2.enc", "iso8859-5.enc",
            "cp1250.enc", "cp1251.enc", "cp1252.enc", "cp437.enc", "cp850.enc", "cp852.enc", "cp855.enc",
            "cp866.enc"}
UNINSTALL_EXE = "Deinstaliraj.exe"


def scan_modules(src: Path = SRC) -> list[str]:
    """Svi moduli i paketi iz konverter\\ osim ulazne tačke: mnogi se uvoze lenjo, pa ih PyInstaller ne vidi."""
    mods = [p.stem for p in src.glob("*.py")]
    mods += [d.name for d in src.iterdir() if d.is_dir() and d.name not in SKIP_DIRS and (d / "__init__.py").exists()]
    return sorted(set(mods))


def scan_data(src: Path = SRC) -> list[tuple[Path, str]]:
    """Ikone, slike i JSON-i iz konverter\\ (ne iz testova), sa istom relativnom putanjom."""
    out = []
    for p in src.rglob("*"):
        rel = p.relative_to(src)
        if p.is_file() and p.suffix.lower() in DATA_EXT and not SKIP_DIRS & set(rel.parts[:-1]):
            out.append((p, rel.parent.as_posix() or "."))
    return sorted(out)


def menu_supported(src: Path = SRC) -> bool:
    """Da li ulazna tačka obrađuje --registruj-meni (direktno ili preko cli.py)."""
    app = (src / "app.pyw").read_text(encoding="utf-8")
    return "registruj-meni" in app or "import cli" in app or "from cli " in app


def _installed(find, name: str) -> bool:
    try:
        return bool(find(name))
    except (ImportError, ValueError):
        return False


def collect_args(find=importlib.util.find_spec) -> list[str]:
    args = list(COLLECT)
    for pkg in OPTIONAL_COLLECT:
        if _installed(find, pkg):
            args += ["--collect-all", pkg]
    for mod in OPTIONAL_IMPORTS:
        if _installed(find, mod.split(".")[0]):
            args += ["--hidden-import", mod]
    return args


def exclude_args() -> list[str]:
    return [a for m in EXCLUDE for a in ("--exclude-module", m)]


def prune(app_dir: Path) -> int:
    """Briše delove Tcl/Tk-a i PyMuPDF-a koje aplikacija ne koristi. Vraća uštedu u bajtovima."""
    internal = app_dir / "_internal"
    before = dir_size(internal)
    for rel in PRUNE:
        shutil.rmtree(internal / rel, ignore_errors=True)
    for f in (internal / "_tcl_data" / "encoding").glob("*.enc"):
        if f.name not in KEEP_ENC:
            f.unlink()
    return before - dir_size(internal)


def dir_size(path: Path) -> int:
    return sum(p.stat().st_size for p in path.rglob("*") if p.is_file())


def version_file(path: Path, filename: str, description: str):
    nums = [int(x) for x in re.findall(r"\d+", version.__version__)][:4]
    tup = ", ".join(map(str, nums + [0] * (4 - len(nums))))
    path.write_text(f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers=({tup}), prodvers=({tup}), mask=0x3f, flags=0x0, OS=0x40004,
                    fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[StringFileInfo([StringTable('040904B0', [
          StringStruct('CompanyName', {getattr(version, 'PUBLISHER', version.APP_NAME)!r}),
          StringStruct('FileDescription', {description!r}),
          StringStruct('FileVersion', {version.__version__!r}),
          StringStruct('ProductName', {version.APP_NAME!r}),
          StringStruct('ProductVersion', {version.__version__!r}),
          StringStruct('OriginalFilename', {filename!r})])]),
        VarFileInfo([VarStruct('Translation', [1033, 1200])])])
""", encoding="utf-8")
    return path


def pyinstaller(*args: str, clean=False):
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--log-level", "WARN",
           "--distpath", str(WORK / "dist"), "--workpath", str(WORK / "build"), "--specpath", str(WORK)]
    if clean:
        cmd.append("--clean")
    print("  " + " ".join(a if " " not in a else f'"{a}"' for a in args[-1:]), flush=True)
    subprocess.run(cmd + list(args), check=True, cwd=WORK)


def build_app(clean: bool) -> Path:
    args = ["--name", version.APP_NAME, "--onedir", "--windowed", "--icon", str(ICON), "--paths", str(SRC),
            "--version-file", str(version_file(WORK / "ver_app.txt", f"{version.APP_NAME}.exe", version.APP_NAME))]
    for p, dest in scan_data():
        args += ["--add-data", f"{p};{dest}"]
    for m in scan_modules():
        args += ["--hidden-import", m]
    args += collect_args() + exclude_args()
    pyinstaller(*args, str(SRC / "app.pyw"), clean=clean)
    app_dir = WORK / "dist" / version.APP_NAME
    print(f"  očišćeno {prune(app_dir) / 1e6:.1f} MB", flush=True)  # i18n: ne (konzola build-a)
    return app_dir


def build_uninstaller(clean: bool) -> Path:
    pyinstaller("--name", "Deinstaliraj", "--onefile", "--windowed", "--icon", str(ICON),
                "--paths", str(SRC), "--paths", str(INST), "--add-data", f"{ICON};.",
                "--version-file", str(version_file(WORK / "ver_un.txt", UNINSTALL_EXE,
                                                   f"{version.APP_NAME} — deinstalacija")),
                *exclude_args(), str(INST / "deinstalacija_main.py"), clean=clean)
    return WORK / "dist" / UNINSTALL_EXE


def make_payload(app_dir: Path, uninstaller: Path, menu: bool) -> Path:
    payload = WORK / "paket.zip"
    meta = {"app_name": version.APP_NAME, "app_id": version.APP_ID, "version": version.__version__,
            "exe": f"{version.APP_NAME}.exe", "menu": menu, "built": time.strftime("%Y-%m-%dT%H:%M:%S")}
    with zipfile.ZipFile(payload, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        zf.writestr("paket.json", json.dumps(meta, ensure_ascii=False, indent=1))
        for p in sorted(app_dir.rglob("*")):
            if p.is_file():
                zf.write(p, "app/" + p.relative_to(app_dir).as_posix())
        zf.write(uninstaller, "app/" + UNINSTALL_EXE)
    return payload


def setup_name() -> str:
    return f"{version.APP_ID}-setup-{version.__version__}"


def build_setup(payload: Path, clean: bool) -> Path:
    name = setup_name()
    pyinstaller("--name", name, "--onefile", "--windowed", "--icon", str(ICON),
                "--paths", str(SRC), "--paths", str(INST), "--add-data", f"{payload};.", "--add-data", f"{ICON};.",
                "--version-file", str(version_file(WORK / "ver_setup.txt", f"{name}.exe",
                                                   f"{version.APP_NAME} — instalacija")),
                *exclude_args(), str(INST / "setup_main.py"), clean=clean)
    return WORK / "dist" / f"{name}.exe"


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Build instalera Konvertera fajlova")
    p.add_argument("--clean", action="store_true")
    p.add_argument("--meni", choices=["auto", "da", "ne"], default="auto")
    a = p.parse_args(argv)
    started = time.time()
    WORK.mkdir(parents=True, exist_ok=True)
    shutil.rmtree(WORK / "dist", ignore_errors=True)
    menu = menu_supported() if a.meni == "auto" else a.meni == "da"
    print(f"Verzija {version.__version__}; moduli: {', '.join(scan_modules())}; meni: {menu}", flush=True)
    print("1/3 aplikacija", flush=True)
    app_dir = build_app(a.clean)
    if not (app_dir / f"{version.APP_NAME}.exe").exists():
        raise SystemExit("Nema exe-a aplikacije posle build-a.")
    print("2/3 deinstalacija", flush=True)
    uninstaller = build_uninstaller(a.clean)
    payload = make_payload(app_dir, uninstaller, menu)
    files = sum(1 for p in app_dir.rglob("*") if p.is_file())
    print(f"  aplikacija: {dir_size(app_dir) / 1e6:.1f} MB, {files} fajlova; paket.zip {payload.stat().st_size / 1e6:.1f} MB",
          flush=True)
    print("3/3 setup", flush=True)
    setup = build_setup(payload, a.clean)
    DIST.mkdir(exist_ok=True)
    out = DIST / setup.name
    shutil.copy2(setup, out)
    print(f"Gotovo za {time.time() - started:.0f} s: {out} ({out.stat().st_size / 1e6:.1f} MB)", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
