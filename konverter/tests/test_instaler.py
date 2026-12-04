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


def fake_payload(name: str, ver: str, extra: dict[str, bytes], exe: str = EXE, app_name: str = TEST_NAME) -> Path:
    """Lažni paket: exe je kopija PING.EXE (da bi mogao da radi dok testiramo nadogradnju)."""
    path = TMP / name
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("paket.json", f'{{"app_name": "{app_name}", "app_id": "{TEST_ID}", "version": "{ver}", '
                                  f'"exe": "{exe}", "menu": false}}')
        zf.write(PING, "app/" + exe)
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
    args = build.collect_args(find=lambda name: name in ("winrt", "pystray"))
    for pair in (("--hidden-import", "tkinterdnd2"), ("--collect-binaries", "pymupdf"),
                 ("--hidden-import", "win32crypt"), ("--collect-submodules", "fontTools.subset"),
                 ("--collect-all", "winrt"), ("--hidden-import", "pystray._win32")):
        assert pair in set(zip(args, args[1:])), pair
    assert "pillow_heif" not in args and "_pillow_heif" not in args and "pdfminer" not in args
    ex = build.exclude_args()
    assert ex[ex.index("pdfplumber") - 1] == "--exclude-module" and "ssl" not in ex
    fake = TMP / "prune" / "_internal"
    for rel in ("_tcl_data/tzdata/Europe/Belgrade", "_tcl_data/encoding/cp1250.enc", "_tcl_data/encoding/big5.enc",
                "pymupdf/mupdf-devel/include/x.h", "pymupdf/mupdf.dll"):
        (fake / rel).parent.mkdir(parents=True, exist_ok=True)
        (fake / rel).write_bytes(b"x" * 10)
    assert build.prune(fake.parent) == 30
    left = sorted(p.relative_to(fake).as_posix() for p in fake.rglob("*") if p.is_file())
    assert left == ["_tcl_data/encoding/cp1250.enc", "pymupdf/mupdf.dll"], left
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


def test_rename():
    """Nadogradnja „Konverter fajlova“ -> „File Converter“: ista fascikla, novi exe, prečice pod
    novim imenom (stare nestaju), pokretanje sa Windowsom pokazuje na novi exe."""
    old = fake_payload("staro.zip", "1.3.0", {"_internal/a.txt": b"1"}, exe="Konverter fajlova.exe",
                       app_name="Konverter fajlova TEST")
    new = fake_payload("novo.zip", "1.4.0", {"_internal/a.txt": b"2"}, exe="File Converter.exe",
                       app_name="File Converter TEST")
    ins.install(old, options(app_name="Konverter fajlova TEST"))
    assert (TMP / "desk" / "Konverter fajlova TEST.lnk").exists()
    ins.install(new, options(app_name="File Converter TEST", desktop=None))
    app = TMP / "app"
    assert (app / "File Converter.exe").exists() and not (app / "Konverter fajlova.exe").exists()
    for d in ("start", "desk"):
        assert (TMP / d / "File Converter TEST.lnk").exists(), d
        assert not (TMP / d / "Konverter fajlova TEST.lnk").exists(), d
    assert reg_values(f"{REG_ROOT}\\{TEST_ID}")["DisplayName"][0] == "File Converter TEST"
    # Run ključ: test ključ umesto pravog
    run = REG_BASE + "\\Run"
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, run) as k:
        winreg.SetValueEx(k, "KonverterFajlova", 0, winreg.REG_SZ, f'"{app / "Konverter fajlova.exe"}" --pozadina')
        winreg.SetValueEx(k, "Drugo", 0, winreg.REG_SZ, '"C:\\Drugo\\x.exe"')
    assert ins.retarget_autostart(app / "Konverter fajlova.exe", app / "File Converter.exe", run_key=run)
    vals = reg_values(run)
    assert vals["KonverterFajlova"][0] == f'"{app / "File Converter.exe"}" --pozadina', vals
    assert vals["Drugo"][0] == '"C:\\Drugo\\x.exe"'
    ins.uninstall(app, delete_settings=True)
    check_removed(app)
    print("  nadogradnja sa starim imenom (prečice, exe, pokretanje sa Windowsom): OK")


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


def ocr_selftest(target: Path, pdf: Path, env: dict):
    """Sken (strana kao slika) → izmenjivi PowerPoint u zapakovanoj aplikaciji: PP-OCR mora da radi
    (modeli, onnxruntime, scipy), a ne da tiho padne ili pređe na Windows OCR."""
    import pymupdf
    from pptx import Presentation

    if not (target / "modeli").is_dir():
        print("  OCR u instaliranoj aplikaciji: PRESKOČENO (build bez PP-OCR modela)")
        return
    scan = TMP / "probni_sken.pdf"
    with pymupdf.open(str(pdf)) as src:
        pix = src[0].get_pixmap(dpi=300, colorspace=pymupdf.csGRAY)
    doc = pymupdf.open()
    page = doc.new_page(width=pix.width * 72 / 300, height=pix.height * 72 / 300)
    page.insert_image(page.rect, stream=pix.tobytes("png"))
    doc.save(str(scan))
    slog = TMP / "samotest_ocr.txt"
    subprocess.run([str(target / EXE), "--samotest", str(slog), "pptx:editable", str(scan)], env=env, timeout=600)
    text = slog.read_text(encoding="utf-8") if slog.exists() else "(nema dnevnika)"
    assert "-> done" in text, text
    out = scan.with_suffix(".pptx")
    words = " ".join(sh.text_frame.text for sh in Presentation(str(out)).slides[0].shapes if sh.has_text_frame)
    assert all(w in words for w in ("Artikal", "Jabuke", "Cena", "1.234,50", "99,90")), words  # helv nema „š“
    applog = Path(env["APPDATA"]) / "Konverter" / "logs" / "konverter.log"
    logged = applog.read_text(encoding="utf-8", errors="replace") if applog.exists() else ""
    assert "OCR mehanizam: PP-OCR" in logged, logged[-3000:]          # ne tiho Windows OCR
    assert "PP-OCR nije" not in logged and "OCR strane" not in logged, logged[-3000:]
    assert "Analiza strukture strane nije uspela" not in logged, logged[-3000:]
    out.unlink()
    print("  OCR u instaliranoj aplikaciji (PP-OCR, sken → izmenjivi PowerPoint): OK")
    if OFFICE and (target / "modeli" / "layout_PP-DocLayoutV3.onnx").exists():
        # sken -> Word iz strukture strane (python-docx, latex2mathml, MML2OMML) u zapakovanoj aplikaciji
        selftest(target, env, "sken_docx", "docx", [scan])
        logged = applog.read_text(encoding="utf-8", errors="replace")
        assert "Word iz strukture skena:" in logged and "Word iz strukture skena nije uspeo" not in logged,             logged[-3000:]
        scan.with_suffix(".docx").unlink()
        print("  sken → Word iz strukture strane u instaliranoj aplikaciji: OK")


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
    login_selftest(target)
    env = dict(os.environ, APPDATA=str(TMP / "appdata"), KONVERTER_BEZ_PRIJAVE="1")   # prijava je proverena gore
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
    ocr_selftest(target, pdf, env)

    if OFFICE:
        office_selftest(target, pdf, env)
    else:
        print("  Office kroz instaliranu aplikaciju: PRESKOČENO (pokreni sa --office ili KF_WORD=1)")
    startup_time(target, env)
    assert not ins.processes_in(target), "ostao je proces instalirane aplikacije"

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


def selftest(target: Path, env: dict, name: str, tgt: str, files: list[Path], timeout=600) -> str:
    slog = TMP / f"samotest_{name}.txt"
    subprocess.run([str(target / EXE), "--samotest", str(slog), tgt, *map(str, files)], env=env, timeout=timeout)
    text = slog.read_text(encoding="utf-8") if slog.exists() else "(nema dnevnika)"
    lines = [ln for ln in text.splitlines() if " -> " in ln]
    assert len(lines) == len(files) and all("-> done" in ln for ln in lines), text
    return text


def office_selftest(target: Path, pdf: Path, env: dict):
    """PDF → Word (Word), pa Word/PowerPoint/Excel → PDF, sve iz instaliranog exe-a."""
    started = time.time()
    selftest(target, env, "docx", "docx", [pdf])
    docx = pdf.with_suffix(".docx")
    assert docx.exists() and docx.stat().st_size > 1000
    off = TMP / "office"
    off.mkdir()
    shutil.move(docx, off / "pismo.docx")
    for tgt, name in (("pptx", "prezentacija.pptx"), ("xlsx", "tabela.xlsx")):
        selftest(target, env, f"izvor_{tgt}", tgt, [pdf])
        shutil.move(pdf.with_suffix("." + tgt), off / name)
    sources = sorted(off.iterdir())
    selftest(target, env, "office_pdf", "pdf", sources)
    import pymupdf

    for src in sources:
        out = src.with_suffix(".pdf")
        assert out.exists(), out
        with pymupdf.open(str(out)) as doc:
            text = "".join(p.get_text() for p in doc)
        assert "Jabuke" in text, (out.name, text[:200])
    print(f"  instalirana aplikacija i Office (PDF → Word, Word/PowerPoint/Excel → PDF): OK "
          f"({time.time() - started:.0f} s)")


def _visible_window(pid: int) -> bool:
    return bool(_window_titles(pid))


def _window_titles(pid: int) -> list[str]:
    import ctypes
    from ctypes import wintypes

    user32, found = ctypes.windll.user32, []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def cb(hwnd, _):
        p = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(p))
        n = user32.GetWindowTextLengthW(hwnd)
        if p.value == pid and user32.IsWindowVisible(hwnd) and n:
            buf = ctypes.create_unicode_buffer(n + 1)
            user32.GetWindowTextW(hwnd, buf, n + 1)
            found.append(buf.value)
        return True

    user32.EnumWindows(cb, 0)
    return found


def login_selftest(target: Path):
    """Zapakovana aplikacija bez prijave prvo traži e-mail (prozor „Sign in — File Converter“),
    a ne otvara glavni prozor. Server je nedostupna lokalna adresa: ništa ne ide na internet."""
    if _other_instance_running():
        print("  prijava u instaliranoj aplikaciji: PRESKOČENO (već radi jedan Konverter)")
        return
    env = dict(os.environ, APPDATA=str(TMP / "appdata_prijava"), KONVERTER_PRIJAVA_URL="http://127.0.0.1:9/exec")
    env.pop("KONVERTER_BEZ_PRIJAVE", None)
    proc = subprocess.Popen([str(target / EXE)], env=env)
    try:
        assert wait_until(lambda: _window_titles(proc.pid) or proc.poll() is not None, 60, 0.05)
        titles = _window_titles(proc.pid)
        assert titles and all("Sign in" in x for x in titles), titles
    finally:
        proc.kill()
        proc.wait(10)
    print("  instalirana aplikacija bez prijave traži e-mail: OK")


def _other_instance_running() -> bool:
    import ctypes

    h = ctypes.windll.kernel32.OpenMutexW(0x00100000, False, f"Local\\{version.APP_ID}-jedna-instanca")
    if h:
        ctypes.windll.kernel32.CloseHandle(h)
    return bool(h)


def startup_time(target: Path, env: dict, runs: int = 4):
    """Vreme od pokretanja exe-a do vidljivog prozora (prvo merenje je hladno)."""
    if _other_instance_running():
        print("  vreme pokretanja: PRESKOČENO (već radi jedan Konverter, novi bi mu samo prosledio poziv)")
        return
    times = []
    for _ in range(runs):
        t0 = time.perf_counter()
        proc = subprocess.Popen([str(target / EXE)], env=env)
        ok = wait_until(lambda: _visible_window(proc.pid) or proc.poll() is not None, 60, 0.02)
        took = time.perf_counter() - t0
        assert ok and proc.poll() is None, "prozor se nije pojavio"
        times.append(took)
        ins.close_running(target, wait=15)
        proc.wait(20)
        assert wait_until(lambda: not ins.processes_in(target), 15), "ostao pomoćni proces"
    warm = sorted(times[1:])
    print(f"  vreme pokretanja do prozora: prvo {times[0]:.2f} s, zatim {warm[len(warm) // 2]:.2f} s "
          f"(raspon {warm[0]:.2f}–{warm[-1]:.2f} s)")


OFFICE = "--office" in sys.argv or os.environ.get("KF_WORD") == "1"


def main():
    real_key = f"{ins.UNINSTALL_ROOT}\\{version.APP_ID}"
    real_before = reg_values(real_key)
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        test_build_helpers()
        test_core()
        test_rename()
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
