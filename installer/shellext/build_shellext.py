"""Prevodi DLL modernog menija (KonverterMeni.dll) za arm64 i x64, pravi slike za paket i
AppxManifest.xml, i (kad je podešen sertifikat) potpisan .msix paket.

    py -I -X utf8 installer\\shellext\\build_shellext.py [--test]

Izlaz: installer\\shellext\\out\\<arch>\\{KonverterMeni.dll, AppxManifest.xml, meni\\logo*.png[, Meni.msix]}
--test: probni program (test_meni.exe) poziva DLL bez registracije i proverava naslove, stanja i
pokretanje aplikacije (umesto nje se pokreće zamena koja upiše komandnu liniju).
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
OUT = HERE / "out"
VS = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Microsoft Visual Studio"
# Meni se učitava u zaseban proces (dllhost, COM surrogate), ne u Explorer, pa x64 DLL radi i na
# ARM64 Windows-u (emulacija). Zato se pravi samo x64 DLL i paket je x64 za obe verzije aplikacije.
ARCHS = {"x64": "x64"}                           # naša oznaka -> vcvarsall cilj
APPX_ARCH = {"x64": "x64"}

sys.path.insert(0, str(ROOT / "konverter"))
import version  # noqa: E402

PUBLISHER = os.environ.get("KF_SIGN_SUBJECT", "CN=Konverter fajlova")


def vcvarsall() -> Path:
    found = sorted(VS.glob("*/*/VC/Auxiliary/Build/vcvarsall.bat"))
    if not found:
        raise SystemExit("Nema Visual Studio Build Tools (vcvarsall.bat).")
    return found[-1]


def host() -> str:
    return "arm64" if os.environ.get("PROCESSOR_ARCHITECTURE", "").upper() == "ARM64" else "x64"


def run_cl(arch: str, args: list[str], cwd: Path):
    target = ARCHS[arch]
    spec = target if host() == target else f"{host()}_{target}"
    bat = cwd / "_cl.bat"
    installer = VS / "Installer"                     # vcvarsall traži vswhere.exe
    bat.write_text(f'@set "PATH={installer};%PATH%"\r\n@call "{vcvarsall()}" {spec} >nul\r\n'
                   + " ".join(args) + "\r\n", encoding="mbcs")
    r = subprocess.run(["cmd", "/c", str(bat)], cwd=str(cwd), capture_output=True, text=True, encoding="mbcs",
                       errors="replace")
    bat.unlink(missing_ok=True)
    if r.returncode:
        print(r.stdout[-3000:], r.stderr[-2000:])
        raise SystemExit(f"Prevođenje nije uspelo ({arch}).")  # i18n: ne


def build_dll(arch: str) -> Path:
    out = OUT / arch
    out.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix=f"kf_meni_{arch}_"))
    try:
        run_cl(arch, ["cl", "/nologo", "/O2", "/EHsc", "/LD", "/MT", "/DUNICODE", "/D_UNICODE", "/utf-8",
                      f'"{HERE / "KonverterMeni.cpp"}"', "/link", f'/DEF:"{HERE / "KonverterMeni.def"}"',
                      "/OUT:KonverterMeni.dll"], work)
        shutil.copy2(work / "KonverterMeni.dll", out / "KonverterMeni.dll")
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return out / "KonverterMeni.dll"


def build_test_tools(arch: str) -> tuple[Path, Path]:
    out = OUT / arch / "test"
    out.mkdir(parents=True, exist_ok=True)
    run_cl(arch, ["cl", "/nologo", "/O2", "/EHsc", "/MT", "/DUNICODE", "/D_UNICODE", "/utf-8",
                  f'"{HERE / "test_meni.cpp"}"', "/Fe:test_meni.exe"], out)
    run_cl(arch, ["cl", "/nologo", "/O2", "/MT", "/DUNICODE", "/D_UNICODE", "/utf-8",
                  f'"{HERE / "stub_app.cpp"}"', '/Fe:"Konverter fajlova.exe"', "/link", "/SUBSYSTEM:WINDOWS",
                  "user32.lib"], out)
    for f in out.glob("*.obj"):
        f.unlink()
    return out / "test_meni.exe", out / "Konverter fajlova.exe"


def make_assets(arch: str):
    from PIL import Image

    meni = OUT / arch / "meni"
    meni.mkdir(parents=True, exist_ok=True)
    ico = Image.open(ROOT / "konverter" / "ikona.ico")
    ico.size = max(ico.ico.sizes())
    img = ico.convert("RGBA")
    img.resize((150, 150), Image.LANCZOS).save(meni / "logo.png")
    img.resize((44, 44), Image.LANCZOS).save(meni / "logo44.png")


def make_manifest(arch: str) -> Path:
    v = version.__version__.split(".")
    v = (v + ["0"] * 4)[:4]
    text = (HERE / "AppxManifest.xml").read_text(encoding="utf-8")  # i18n: ne
    text = text.replace("{ARCH}", APPX_ARCH[arch]).replace("{VERSION}", ".".join(v)).replace("{PUBLISHER}", PUBLISHER)
    out = OUT / arch / "AppxManifest.xml"
    out.write_text(text, encoding="utf-8")
    return out


def make_msix(arch: str) -> Path | None:
    """Potpisan .msix (samo manifest i slike; DLL ostaje u fascikli aplikacije). Bez sertifikata None."""
    if not (os.environ.get("KF_SIGN_PFX") or os.environ.get("KF_SIGN_THUMB")):
        return None
    kits = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Windows Kits" / "10" / "bin"
    makeappx = sorted(kits.glob(f"10.*/{host()}/makeappx.exe"))[-1]
    stage = Path(tempfile.mkdtemp(prefix="kf_msix_"))
    try:
        shutil.copy2(OUT / arch / "AppxManifest.xml", stage / "AppxManifest.xml")
        shutil.copytree(OUT / arch / "meni", stage / "meni")
        msix = OUT / arch / "Meni.msix"
        subprocess.run([str(makeappx), "pack", "/o", "/d", str(stage), "/nv", "/p", str(msix)], check=True)
        sys.path.insert(0, str(HERE.parent))
        import build

        build.sign([msix])
        return msix
    finally:
        shutil.rmtree(stage, ignore_errors=True)


def self_test(arch: str) -> bool:
    """DLL bez registracije: naslovi, stanja po vrsti fajla i pokretanje sa pravim argumentima."""
    tester, stub = build_test_tools(arch)
    stage = Path(tempfile.mkdtemp(prefix="kf_meni_test_"))
    try:
        shutil.copy2(OUT / arch / "KonverterMeni.dll", stage / "KonverterMeni.dll")
        shutil.copy2(stub, stage / "Konverter fajlova.exe")
        files = stage / "fajlovi"
        files.mkdir()
        for n in ("a.pdf", "b.docx", "slika.png", "beleska.txt"):
            (files / n).write_bytes(b"x")
        ok = True
        cases = [(["a.pdf"], "u Word", "--u docx --odmah"), (["b.docx", "slika.png"], "u PDF", "--u pdf --odmah"),
                 (["beleska.txt"], None, None)]
        for names, want_first, want_args in cases:
            log = stage / "stub.txt"
            log.unlink(missing_ok=True)
            env = dict(os.environ, KF_STUB_OUT=str(log))
            r = subprocess.run([str(tester), str(stage), str(stage / "out.txt")] + [str(files / n) for n in names],
                               capture_output=True, text=True, encoding="utf-16-le" if False else "mbcs", env=env,
                               errors="replace")
            text = r.stdout
            root_line = next((ln for ln in text.splitlines() if ln.startswith("ROOT")), "")
            visible = [ln for ln in text.splitlines() if ln.startswith("SUB") and ln.endswith("state=0")]
            if want_first is None:
                good = "state=2" in root_line or "state=1" in root_line   # ECS_HIDDEN = 1? (vidi EXPCMDSTATE)
                good = "state=0" not in root_line
            else:
                import time

                for _ in range(40):
                    if log.exists():
                        break
                    time.sleep(0.1)
                cmd = log.read_bytes().decode("utf-16-le") if log.exists() else ""
                good = ("state=0" in root_line and visible and want_first in visible[0]
                        and want_args in cmd and all(n in cmd for n in names))
            print(f"  {names}: {'OK' if good else 'GREŠKA'}\n    " + text.strip().replace("\n", "\n    "))  # i18n: ne
            ok = ok and good
        return ok
    finally:
        shutil.rmtree(stage, ignore_errors=True)


def main(argv=None) -> int:
    p = argparse.ArgumentParser()
    p.add_argument("--test", action="store_true")
    p.add_argument("--arch", choices=list(ARCHS) + ["all"], default="all")
    a = p.parse_args(argv)
    ok = True
    for arch in ARCHS if a.arch == "all" else [a.arch]:
        dll = build_dll(arch)
        make_assets(arch)
        make_manifest(arch)
        msix = make_msix(arch)
        print(f"{arch}: {dll} ({dll.stat().st_size // 1024} KB), msix: {msix or 'nije pravljen (nema sertifikata)'}")
        if a.test:
            ok = self_test(arch) and ok
    print("OK" if ok else "GREŠKA")  # i18n: ne
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
