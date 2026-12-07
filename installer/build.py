"""Pravi dist\\<APP_ID>-setup-<verzija>.exe: aplikaciju (PyInstaller onedir), Deinstaliraj.exe i setup.exe
sa ugrađenim paket.zip. Radi u %TEMP%\\kf_build (kratka putanja zbog MAX_PATH).

    py -I -X utf8 installer\\build.py               pun build
    py -I -X utf8 installer\\build.py --clean       i bez PyInstaller keša
    py -I -X utf8 installer\\build.py --meni ne     paket ne poziva --registruj-meni (podrazumevano: auto)
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sysconfig
import importlib.util
import json
import re
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "konverter"
INST = ROOT / "installer"
DIST = ROOT / "dist"
# Arhitektura Python-a koji pravi build: win-arm64 (Snapdragon) ili win-amd64 (Intel/AMD, x64).
# x64 Python radi i na ARM64 Windows-u (emulacija), pa se obe verzije prave na istom računaru.
ARCH = "arm64" if sysconfig.get_platform().endswith("arm64") else "x64"
WORK = Path(tempfile.gettempdir()) / ("kf_build" if ARCH == "arm64" else f"kf_build_{ARCH}")
ICON = SRC / "ikona.ico"

sys.path.insert(0, str(SRC))
import version  # noqa: E402

SKIP_DIRS = {"tests", "integration", "__pycache__", "build", "dist", "_out", "modeli"}
DATA_EXT = {".ico", ".png", ".gif", ".json"}
# pptx, pypdfium2, openpyxl i tkinterdnd2 (samo win-arm64) imaju hook-ove u pyinstaller-hooks-contrib;
# --collect-all za pymupdf bi vukao i mupdf-devel (.lib + zaglavlja, ~6 MB)
COLLECT = ["--hidden-import", "pymupdf", "--collect-submodules", "pymupdf", "--collect-binaries", "pymupdf",
           "--hidden-import", "tkinterdnd2", "--hidden-import", "PIL.ImageTk", "--hidden-import", "win32crypt",
           "--collect-submodules", "fontTools.subset", "--collect-submodules", "fontTools.ttLib.tables"]
OPTIONAL_COLLECT = ["winrt", "pillow_heif"]   # uvoze se lenjo (OCR, HEIC); samo ako su instalirani
OPTIONAL_IMPORTS = ["_pillow_heif", "pystray._win32", "scipy.ndimage"]  # scipy: PP-OCR (ocr_engine)   # isto; pystray (ikonica za --pozadina) nije obavezan
# Pythonwin/MFC, delovi lxml-a i stdlib-a koje niko ne koristi; pdfplumber/pdfminer/cryptography više
# ne koristi nijedna konverzija (PDF → Excel je PyMuPDF). ssl ostaje (updater, https).
EXCLUDE = ["win32ui", "pywin", "win32uiole", "dde", "win32trace",
           "lxml.objectify", "lxml.html", "lxml.isoschematron", "lxml.cssselect",
           "tkinter.test", "doctest", "lib2to3", "xmlrpc", "pdb",
           "pdfplumber", "pdfminer", "cryptography", "charset_normalizer",
           # pymupdf_layout (ako je instaliran) bez svojih resursa ruši find_tables
           "pymupdf_layout", "pymupdf4llm"]
# unittest i pydoc ostaju: scipy (PP-OCR) ih uvozi preko numpy.testing i scipy._lib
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
    if _installed(find, "onnxruntime"):             # PP-OCR; --collect-all bi vukao i alate za trening
        args += ["--hidden-import", "onnxruntime", "--collect-binaries", "onnxruntime"]
    for pkg in ("latex2mathml", "docx"):              # Word iz skena: tabela simbola i šablon dokumenta
        if _installed(find, pkg):
            args += ["--collect-data", pkg]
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


# ---------------------------------------------------------------------- C++ runtime u x64 paketu

CRT_DLLS = ("msvcp140.dll", "msvcp140_1.dll", "msvcp140_2.dll", "vcruntime140.dll", "vcruntime140_1.dll",
            "concrt140.dll")
MACHINE = {"x64": 0x8664, "arm64": 0xAA64}


def x64_crt_dir() -> Path | None:
    """Pravi x64 Visual C++ runtime iz Visual Studio (Build Tools) VC\\Redist — najnovija verzija."""
    found = []
    for root in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles")):
        if root:
            found += Path(root).glob("Microsoft Visual Studio/*/*/VC/Redist/MSVC/*/x64/Microsoft.VC14*.CRT")
    found = [d for d in found if (d / "msvcp140.dll").exists() and (d / "vcruntime140.dll").exists()]

    def ver(d: Path):
        return tuple(int(x) for x in re.findall(r"\d+", d.parent.parent.name)[:4])

    return max(found, key=ver) if found else None


def pe_info(path: Path) -> tuple[int, bool] | None:
    """(mašina iz PE zaglavlja, ARM64X/ARM64EC hibrid) ili None ako fajl nije PE."""
    try:
        with open(path, "rb") as f:
            head = f.read(4096)
            if head[:2] != b"MZ":
                return None
            off = int.from_bytes(head[0x3C:0x40], "little")
            f.seek(off)
            hdr = f.read(24)
            if hdr[:4] != b"PE\0\0":
                return None
            machine = int.from_bytes(hdr[4:6], "little")
            nsec = int.from_bytes(hdr[6:8], "little")
            opt = int.from_bytes(hdr[20:22], "little")
            f.seek(off + 24 + opt)
            secs = f.read(40 * nsec)
    except OSError:
        return None
    names = {secs[i * 40:i * 40 + 8].rstrip(b"\0") for i in range(nsec)}
    return machine, b".a64xrm" in names


def fix_x64_runtime(app_dir: Path):
    """x64 paket pravljen na Windows-u za ARM: PyInstaller uzme C++ runtime iz System32, a tamo su
    ARM64X (hibridne) verzije koje pod emulacijom rade, ali na pravom x64 procesoru ne mogu da se
    učitaju („DLL initialization routine failed“ za PyMuPDF, pywin32, numpy). Zato se zamenjuju
    pravim x64 fajlovima iz VC\\Redist, pa se proverava da u paketu nema nijednog ARM fajla."""
    if ARCH != "x64":
        return
    internal = app_dir / "_internal"
    crt = x64_crt_dir()
    if crt is None:
        raise SystemExit("Nema x64 Visual C++ runtime-a (Visual Studio Build Tools, VC\\Redist\\MSVC\\…\\x64): "
                         "bez njega x64 paket ne radi na pravom x64 računaru.")  # i18n: ne
    existing = {p.name.lower(): p for p in internal.iterdir() if p.is_file()}
    for name in CRT_DLLS:
        src = crt / name
        if not src.exists():
            continue
        old = existing.get(name)
        if old is not None:
            old.unlink()
        shutil.copy2(src, internal / name)
    print(f"  x64 C++ runtime: {crt.parent.parent.name}", flush=True)  # i18n: ne
    check_arch(app_dir)


def check_arch(folder: Path, arch: str | None = None, allow: tuple[str, ...] = ("KonverterMeni.dll",)):
    """Svaki .exe/.dll/.pyd u paketu mora biti za arhitekturu build-a (x64: bez ARM64X hibrida)."""
    arch = arch or ARCH
    want = MACHINE[arch]
    bad = []
    for p in folder.rglob("*"):
        if p.suffix.lower() not in (".exe", ".dll", ".pyd") or p.name in allow:
            continue
        info = pe_info(p)
        if info is None:
            continue
        machine, hybrid = info
        if arch == "x64" and (machine != want or hybrid):
            bad.append(f"{p.relative_to(folder)} ({hex(machine)}{', ARM64X' if hybrid else ''})")
    if bad:
        raise SystemExit("U x64 paketu su fajlovi za ARM, ne rade na pravom x64 računaru:\n  "  # i18n: ne
                         + "\n  ".join(bad[:20]))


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


def add_ocr_models(app_dir: Path):
    """PP-OCR modeli (≈155 MB, SHA-256 provereni) u <app>\\modeli — bez njih OCR koristi Windows OCR."""
    try:
        import ocr_models

        src = ocr_models.ensure(verbose=True)
    except Exception as e:
        print(f"  OCR modeli: nisu preuzeti ({e}); aplikacija će koristiti Windows OCR", flush=True)  # i18n: ne
        return
    dst = app_dir / "modeli"
    shutil.rmtree(dst, ignore_errors=True)
    dst.mkdir()
    for key in ocr_models.all_keys():
        if ocr_models.path(key).is_file():
            shutil.copy2(ocr_models.path(key), dst / ocr_models.path(key).name)
    shutil.copy2(src / "izvori.txt", dst / "izvori.txt")
    print(f"  OCR modeli: {dir_size(dst) / 1e6:.0f} MB", flush=True)  # i18n: ne


def add_modern_menu(app_dir: Path):
    """Moderni meni (Windows 11): x64 DLL, AppxManifest.xml i slike u fasciklu aplikacije."""
    out = INST / "shellext" / "out" / "x64"
    if not (out / "KonverterMeni.dll").exists() or (out / "KonverterMeni.dll").stat().st_mtime <             (INST / "shellext" / "KonverterMeni.cpp").stat().st_mtime:
        r = subprocess.run([sys.executable, "-I", "-X", "utf8", str(INST / "shellext" / "build_shellext.py")])
        if r.returncode or not (out / "KonverterMeni.dll").exists():
            print("  moderni meni: DLL nije napravljen (nema MSVC?), preskačem", flush=True)  # i18n: ne
            return
    shutil.copy2(out / "KonverterMeni.dll", app_dir / "KonverterMeni.dll")
    shutil.copy2(out / "AppxManifest.xml", app_dir / "AppxManifest.xml")
    shutil.copytree(out / "meni", app_dir / "meni", dirs_exist_ok=True)
    if (out / "Meni.msix").exists():
        shutil.copy2(out / "Meni.msix", app_dir / "Meni.msix")
    print("  moderni meni: dodat" + (" (potpisan paket)" if (out / "Meni.msix").exists() else ""), flush=True)


def setup_name() -> str:
    return f"{version.SETUP_BASE}-Setup-{version.__version__}-{ARCH}"


# ---------------------------------------------------------------------- potpisivanje

def _signtool() -> Path | None:
    kits = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Windows Kits" / "10" / "bin"
    found = sorted(kits.glob("10.*/*/signtool.exe")) if kits.exists() else []
    host = "arm64" if sysconfig.get_platform().endswith("arm64") or os.environ.get("PROCESSOR_ARCHITECTURE") == "ARM64" else "x64"
    pref = [f for f in found if f.parent.name == host] or found
    return pref[-1] if pref else None


def sign(paths) -> bool:
    """Authenticode potpis (SHA-256 + vremenski pečat) kad je sertifikat podešen:
       KF_SIGN_PFX (+ KF_SIGN_PASS) = .pfx fajl, ili KF_SIGN_THUMB = otisak sertifikata u Windows skladištu.
    Bez sertifikata vraća False (instaler radi, ali ga SmartScreen označava kao nepoznat)."""
    pfx, thumb = os.environ.get("KF_SIGN_PFX"), os.environ.get("KF_SIGN_THUMB")
    if not (pfx or thumb):
        print("  potpis: preskočen (nije podešen KF_SIGN_PFX ni KF_SIGN_THUMB)", flush=True)  # i18n: ne
        return False
    tool = _signtool()
    if tool is None:
        print("  potpis: nema signtool.exe (Windows SDK)", flush=True)
        return False
    cmd = [str(tool), "sign", "/fd", "sha256", "/tr", os.environ.get("KF_SIGN_TSA", "http://timestamp.digicert.com"),
           "/td", "sha256", "/d", version.APP_NAME]
    cmd += ["/f", pfx] + (["/p", os.environ["KF_SIGN_PASS"]] if os.environ.get("KF_SIGN_PASS") else []) if pfx         else ["/sha1", thumb]
    ok = subprocess.run(cmd + [str(p) for p in paths]).returncode == 0
    print(f"  potpis: {'OK' if ok else 'NIJE USPEO'} ({len(paths)} fajl.)", flush=True)
    return ok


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
    print(f"Arhitektura: {ARCH}", flush=True)
    print(f"Verzija {version.__version__}; moduli: {', '.join(scan_modules())}; meni: {menu}", flush=True)
    print("1/3 aplikacija", flush=True)
    app_dir = build_app(a.clean)
    if not (app_dir / f"{version.APP_NAME}.exe").exists():
        raise SystemExit("Nema exe-a aplikacije posle build-a.")
    fix_x64_runtime(app_dir)
    sign([app_dir / f"{version.APP_NAME}.exe"])
    add_modern_menu(app_dir)
    add_ocr_models(app_dir)
    shutil.copy2(INST / "THIRD-PARTY-NOTICES.txt", app_dir / "THIRD-PARTY-NOTICES.txt")
    shutil.copy2(ROOT / "LICENSE", app_dir / "LICENSE.txt")
    print("2/3 deinstalacija", flush=True)
    uninstaller = build_uninstaller(a.clean)
    sign([uninstaller])
    payload = make_payload(app_dir, uninstaller, menu)
    files = sum(1 for p in app_dir.rglob("*") if p.is_file())
    print(f"  aplikacija: {dir_size(app_dir) / 1e6:.1f} MB, {files} fajlova; paket.zip {payload.stat().st_size / 1e6:.1f} MB",
          flush=True)
    print("3/3 setup", flush=True)
    setup = build_setup(payload, a.clean)
    sign([setup])
    DIST.mkdir(exist_ok=True)
    out = DIST / setup.name
    shutil.copy2(setup, out)
    print(f"Gotovo za {time.time() - started:.0f} s: {out} ({out.stat().st_size / 1e6:.1f} MB)", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
