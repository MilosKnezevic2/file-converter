"""Test instalera (#06). Pokretanje: py -I -X utf8 konverter\\tests\\test_instaler.py

Sve ide kao „KonverterFajlovaTest“ u %TEMP%\\kf_instaler: prečice u test fascikle, ključ za
deinstalaciju pod HKCU\\Software\\KonverterFajlovaTest, pa prava instalacija ostaje netaknuta.
Deo B (pravi setup.exe iz dist\\) radi samo ako je build već urađen (installer\\build.py).
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import time
import winreg
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "installer"))
sys.path.insert(0, str(ROOT / "konverter"))
import build  # noqa: E402
import instalacija as ins  # noqa: E402
import setup_main  # noqa: E402
import version  # noqa: E402

TMP = Path(os.environ["TEMP"]) / "kf_instaler"
TEST_ID = "KonverterFajlovaTest"
TEST_NAME = "Konverter fajlova TEST"
REG_BASE = r"Software\KonverterFajlovaTest"
REG_ROOT = REG_BASE + r"\Uninstall"
EXE = f"{version.APP_NAME}.exe"
PING = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "PING.EXE"
PY = [sys.executable, "-I", "-X", "utf8"]


def options(**kw) -> ins.Options:
    o = ins.Options(app_id=TEST_ID, app_name=TEST_NAME, target=TMP / "app", menu=False,
                    start_menu_dir=TMP / "start", desktop_dir=TMP / "desk", reg_root=REG_ROOT,
                    settings_dir=TMP / "podesavanja")
    for k, v in kw.items():
        setattr(o, k, v)
    return o


def cli_flags(target: Path) -> list[str]:
    return ["--app-id", TEST_ID, "--naziv", TEST_NAME, "--putanja", str(target), "--start-meni-dir",
            str(TMP / "start"), "--desktop-dir", str(TMP / "desk"), "--reg-koren", REG_ROOT,
            "--podesavanja-dir", str(TMP / "podesavanja"), "--bez-menija"]


def fake_payload(name: str, ver: str, extra: dict[str, bytes]) -> Path:
    """Lažni paket: exe je kopija PING.EXE (da bi mogao da radi dok testiramo nadogradnju)."""
    path = TMP / name
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("paket.json", f'{{"app_name": "{TEST_NAME}", "app_id": "{TEST_ID}", "version": "{ver}", '
                                  f'"exe": "{EXE}", "menu": false}}')
        zf.write(PING, "app/" + EXE)
        zf.writestr("app/" + ins.UNINSTALL_EXE, b"MZ lazni deinstaler")
        for rel, data in extra.items():
            zf.writestr("app/" + rel, data)
    return path


def reg_values(key: str) -> dict | None:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            out, i = {}, 0
            while True:
                try:
                    n, v, typ = winreg.EnumValue(k, i)
                except OSError:
                    return out
                out[n] = (v, typ)
                i += 1
    except FileNotFoundError:
        return None


def reg_delete_tree(key: str):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            subs = []
            while True:
                try:
                    subs.append(winreg.EnumKey(k, len(subs)))
                except OSError:
                    break
        for s in subs:
            reg_delete_tree(f"{key}\\{s}")
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key)
    except FileNotFoundError:
        pass


def wait_until(cond, timeout: float, step: float = 0.5) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        if cond():
            return True
        time.sleep(step)
    return cond()


def check_installed(o: ins.Options, ver: str, desktop: bool):
    target = Path(o.target)
    info = ins.Info.load(target)
    assert info and info.version == ver and info.app_id == TEST_ID, info
    assert (target / EXE).exists() and (target / ins.UNINSTALL_EXE).exists()
    sm = TMP / "start" / f"{TEST_NAME}.lnk"
    assert sm.exists() and Path(ins.shortcut_target(sm)) == target / EXE, ins.shortcut_target(sm)
    dl = TMP / "desk" / f"{TEST_NAME}.lnk"
    assert dl.exists() == desktop, (dl, desktop)
    vals = reg_values(f"{REG_ROOT}\\{TEST_ID}")
    assert vals, "nema ključa za deinstalaciju"
    assert vals["DisplayName"][0] == TEST_NAME and vals["DisplayVersion"][0] == ver
    assert vals["Publisher"][0] and vals["InstallLocation"][0] == str(target)
    assert vals["DisplayIcon"][0].startswith(str(target / EXE))
    assert vals["UninstallString"][0] == f'"{target / ins.UNINSTALL_EXE}"'
    assert vals["EstimatedSize"][1] == winreg.REG_DWORD and vals["EstimatedSize"][0] >= 0
    assert vals["NoModify"][0] == 1
    return info


def check_removed(target: Path):
    assert not target.exists(), list(target.rglob("*"))
    assert not (TMP / "start" / f"{TEST_NAME}.lnk").exists()
    assert not (TMP / "desk" / f"{TEST_NAME}.lnk").exists()
    assert reg_values(f"{REG_ROOT}\\{TEST_ID}") is None


# ---------------------------------------------------------------- deo 0: build pomoćne funkcije

def test_build_helpers():
    mods = build.scan_modules()
    assert {"converter", "pdf_pptx", "ui_common", "i18n", "version"} <= set(mods), mods
    assert "app" not in mods and "test_instaler" not in mods
    data = build.scan_data()
    assert any(p.name == "ikona.ico" and dest == "." for p, dest in data), data
    assert not any("tests" in p.parts for p, _ in data)
    args = build.collect_args(find=lambda name: name == "winrt")
    for pair in (("--collect-all", "tkinterdnd2"), ("--collect-data", "pptx"), ("--collect-data", "pdfminer"),
                 ("--collect-all", "pymupdf"), ("--collect-all", "pypdfium2"), ("--collect-all", "pypdfium2_raw"),
                 ("--collect-all", "winrt")):
        i = args.index(pair[1])
        assert args[i - 1] == pair[0], pair
    assert "pillow_heif" not in args
    assert isinstance(build.menu_supported(), bool)
    vf = build.version_file(TMP / "ver.txt", "x.exe", "opis")
    assert version.__version__ in vf.read_text(encoding="utf-8")
    print("  build pomoćne funkcije: OK")


# ---------------------------------------------------------------- deo A: jezgro na lažnom paketu

def test_core():
    p1 = fake_payload("v1.zip", "1.0.0", {"_internal/stari.txt": b"1", "_internal/lib/a.bin": b"a" * 5000})
    p2 = fake_payload("v2.zip", "2.0.0", {"_internal/novi.txt": b"2", "_internal/lib/a.bin": b"b" * 5000})
    o = options()

    # tuđa fascikla koja nije prazna se ne dira
    foreign = TMP / "tudja"
    foreign.mkdir()
    (foreign / "moj.docx").write_bytes(b"x")
    try:
        ins.install(p1, options(target=foreign))
        raise AssertionError("instalirao u tuđu fasciklu")
    except ins.InstallError:
        pass
    assert [f.name for f in foreign.iterdir()] == ["moj.docx"]

    steps = []
    ins.install(p1, o, progress=lambda f, s: steps.append(f))
    assert steps and steps[-1] == 1.0 and steps == sorted(steps)
    check_installed(o, "1.0.0", desktop=True)
    assert (TMP / "app" / "_internal" / "stari.txt").exists()

    # nadogradnja dok aplikacija radi: zatvara se samo proces iz te fascikle
    user_file = TMP / "app" / "beleska korisnika.txt"
    user_file.write_text("ostaje", encoding="utf-8")
    proc = subprocess.Popen([str(TMP / "app" / EXE), "-n", "60", "127.0.0.1"], creationflags=0x08000000)
    assert wait_until(lambda: proc.pid in ins.processes_in(TMP / "app"), 5)
    asked = []
    ins.install(p2, options(desktop=None), before_close=lambda n: asked.append(n) or True)
    assert asked == [1] and proc.wait(15) is not None
    check_installed(o, "2.0.0", desktop=True)  # desktop=None: zadržava raniji izbor
    assert not (TMP / "app" / "_internal" / "stari.txt").exists()
    assert (TMP / "app" / "_internal" / "novi.txt").read_text() == "2"
    assert (TMP / "app" / "_internal" / "lib" / "a.bin").read_bytes() == b"b" * 5000
    assert user_file.exists() and not (TMP / "app.novo").exists()

    # odustajanje od zatvaranja = instalacija otkazana, ništa se ne menja
    proc = subprocess.Popen([str(TMP / "app" / EXE), "-n", "60", "127.0.0.1"], creationflags=0x08000000)
    assert wait_until(lambda: proc.pid in ins.processes_in(TMP / "app"), 5)
    try:
        ins.install(p1, o, before_close=lambda n: False)
        raise AssertionError("nije otkazano")
    except ins.InstallError:
        pass
    assert ins.Info.load(TMP / "app").version == "2.0.0" and proc.poll() is None
    assert ins.close_running(TMP / "app", wait=1) == 1 and proc.wait(10) is not None

    # bez prečice na radnoj površini
    ins.install(p2, options(desktop=False))
    check_installed(o, "2.0.0", desktop=False)

    # deinstalacija: briše svoje, ostavlja korisnikov fajl i (bez opcije) podešavanja
    (TMP / "podesavanja").mkdir()
    (TMP / "podesavanja" / "podesavanja.json").write_text("{}", encoding="utf-8")
    ins.uninstall(TMP / "app")
    assert [f.name for f in (TMP / "app").iterdir()] == [user_file.name]
    assert (TMP / "podesavanja").exists()
    assert reg_values(f"{REG_ROOT}\\{TEST_ID}") is None
    assert not (TMP / "start" / f"{TEST_NAME}.lnk").exists()
    user_file.unlink()
    (TMP / "app").rmdir()

    # instalacija u drugu fasciklu sklanja staru
    ins.install(p1, o)
    o2 = options(target=TMP / "app2")
    ins.install(p2, o2)
    assert not (TMP / "app").exists() and ins.Info.load(TMP / "app2").version == "2.0.0"
    assert ins.default_target(options(target=None)) == TMP / "app2"
    ins.uninstall(TMP / "app2", delete_settings=True)
    check_removed(TMP / "app2")
    assert not (TMP / "podesavanja").exists()
    print("  jezgro (instalacija, nadogradnja, deinstalacija): OK")


def test_cli_dev():
    """setup_main.py i deinstalacija_main.py iz izvornog koda, kao spoljni procesi."""
    p1 = fake_payload("v1c.zip", "1.0.0", {"_internal/x.txt": b"x"})
    log = TMP / "dnevnik.txt"
    target = TMP / "cli"
    r = subprocess.run(PY + [str(ROOT / "installer" / "setup_main.py"), "--tiho", "--paket", str(p1),
                             "--bez-desktop-precice", "--dnevnik", str(log)] + cli_flags(target), timeout=120)
    assert r.returncode == 0, log.read_text(encoding="utf-8") if log.exists() else r
    check_installed(options(target=target), "1.0.0", desktop=False)
    assert " setup OK 1.0.0" in log.read_text(encoding="utf-8")

    r = subprocess.run(PY + [str(ROOT / "installer" / "deinstalacija_main.py"), "--tiho", "--putanja",
                             str(target), "--dnevnik", str(log)], timeout=120)
    assert r.returncode == 0
    check_removed(target)
    assert " deinstalacija OK" in log.read_text(encoding="utf-8")

    r = subprocess.run(PY + [str(ROOT / "installer" / "setup_main.py"), "--tiho", "--paket", str(TMP / "nema.zip"),
                             "--dnevnik", str(log)] + cli_flags(target), timeout=60)
    assert r.returncode == 2 and not target.exists()
    print("  setup/deinstalacija iz komandne linije: OK")


def test_gui():
    """Prozor instalera se pravi i prolazi kroz strane (skriven)."""
    p1 = fake_payload("v1g.zip", "1.0.0", {})
    a = setup_main.parse_args(["--paket", str(p1)] + cli_flags(TMP / "gui"))
    sw = setup_main.SetupWindow(a)
    root = sw.wiz.root
    root.withdraw()
    try:
        texts = lambda: [w.cget("text") for w in _walk(sw.wiz.page) if hasattr(w, "cget") and "text" in w.keys()]
        assert TEST_NAME in texts() and "Instaliraj" in texts() and sw.desktop.get() is True
        assert str(TMP / "gui") in " ".join(texts())
        sw.desktop.set(False)
        sw.start()
        assert wait_until(lambda: (root.update(), not sw.wiz.busy and "Gotovo!" in texts())[1], 60, 0.05), texts()
        assert "Pokreni" in texts()
        check_installed(options(target=TMP / "gui"), "1.0.0", desktop=False)
    finally:
        root.destroy()
    ins.uninstall(TMP / "gui")
    check_removed(TMP / "gui")
    print("  prozor instalera: OK")


def _walk(w):
    yield w
    for c in w.winfo_children():
        yield from _walk(c)


# ---------------------------------------------------------------- deo B: pravi setup.exe

def make_pdf(path: Path):
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    y = 72
    for row in (("Artikal", "Cena"), ("Jabuke", "1.234,50"), ("Kruške", "99,90")):
        page.insert_text((72, y), row[0], fontsize=12)
        page.insert_text((300, y), row[1], fontsize=12)
        y += 20
    doc.save(str(path))


def test_real_setup():
    setup = build.DIST / f"{build.setup_name()}.exe"
    if not setup.exists():
        print(f"  pravi setup.exe: PRESKOČENO (nema {setup}; pokreni installer\\build.py)")
        return
    target = TMP / "real"
    log = TMP / "dnevnik_real.txt"
    started = time.time()
    r = subprocess.run([str(setup), "--tiho", "--dnevnik", str(log)] + cli_flags(target), timeout=600)
    assert r.returncode == 0, log.read_text(encoding="utf-8") if log.exists() else r.returncode
    info = check_installed(options(target=target), version.__version__, desktop=True)
    assert (target / "_internal").is_dir() and len(info.files) > 100
    print(f"  pravi setup.exe --tiho: OK ({time.time() - started:.0f} s, {len(info.files)} fajlova)")

    # zapakovana aplikacija stvarno radi (PDF → Excel i izmenjivi PowerPoint, bez Office-a);
    # APPDATA u %TEMP% da se ne diraju prava podešavanja
    env = dict(os.environ, APPDATA=str(TMP / "appdata"))
    pdf = TMP / "probni.pdf"
    make_pdf(pdf)
    for tgt, ext in (("xlsx", ".xlsx"), ("pptx", ".pptx")):
        slog = TMP / f"samotest_{tgt}.txt"
        subprocess.run([str(target / EXE), "--samotest", str(slog), tgt, str(pdf)], env=env, timeout=300)
        text = slog.read_text(encoding="utf-8") if slog.exists() else "(nema dnevnika)"
        assert "-> done" in text, text
        out = pdf.with_suffix(ext)
        assert out.exists() and out.stat().st_size > 1000, out
        out.unlink()
    print("  instalirana aplikacija konvertuje (samotest xlsx, pptx): OK")

    # deinstalacija pravim Deinstaliraj.exe: kopira se u %TEMP% i nastavlja odatle
    (TMP / "podesavanja").mkdir(exist_ok=True)
    (TMP / "podesavanja" / "istorija.json").write_text("[]", encoding="utf-8")
    temp = Path(os.environ["TEMP"])
    before = set(temp.glob("Deinstaliraj-*.exe"))
    r = subprocess.run([str(target / ins.UNINSTALL_EXE), "--tiho", "--obrisi-podesavanja", "--dnevnik", str(log)],
                       timeout=60)
    assert r.returncode == 0
    assert wait_until(lambda: log.exists() and " deinstalacija " in log.read_text(encoding="utf-8"), 120), "nema ishoda"
    assert " deinstalacija OK" in log.read_text(encoding="utf-8"), log.read_text(encoding="utf-8")
    assert wait_until(lambda: not target.exists(), 30)
    check_removed(target)
    assert not (TMP / "podesavanja").exists()
    assert wait_until(lambda: not (set(temp.glob("Deinstaliraj-*.exe")) - before), 30), "kopija deinstalera ostala"
    print("  pravi Deinstaliraj.exe --tiho: OK (sve očišćeno, i privremena kopija)")


def main():
    real_key = f"{ins.UNINSTALL_ROOT}\\{version.APP_ID}"
    real_before = reg_values(real_key)
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        test_build_helpers()
        test_core()
        test_cli_dev()
        test_gui()
        test_real_setup()
    finally:
        reg_delete_tree(REG_BASE)
        for p in (TMP / "app", TMP / "app2", TMP / "cli", TMP / "gui", TMP / "real"):
            ins.close_running(p, wait=0) if p.exists() else None
        shutil.rmtree(TMP, ignore_errors=True)
    assert reg_values(real_key) == real_before, "prava instalacija je dirnuta"
    assert reg_values(f"{ins.UNINSTALL_ROOT}\\{TEST_ID}") is None
    assert reg_values(REG_BASE) is None and not TMP.exists()
    print("OK")


if __name__ == "__main__":
    main()
