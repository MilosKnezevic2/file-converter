"""Test za #05: meni u Exploreru (pod test-ključem), jedna instanca i komandna linija.

    py -I -X utf8 konverter\\tests\\test_meni.py
"""

from __future__ import annotations

import json
import os
import shutil
import socket
import subprocess
import sys
import time
import winreg
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import cli  # noqa: E402
import shell_integration as si  # noqa: E402
import single_instance  # noqa: E402

TEST_BASE = r"Software\KonverterFajlovaTest"
TEST_ROOT = TEST_BASE + r"\meni"
TEST_CLASSES = TEST_ROOT + r"\Classes"
WORK = Path(os.environ["TEMP"]) / "kf_meni"


# ---------------------------------------------------------------------- komandna linija

def test_cli():
    o = cli.parse(["--u", "docx", "--odmah", r"C:\a b\ugovor.pdf"])
    assert o.target == "docx" and o.now and o.files == [Path(r"C:\a b\ugovor.pdf")] and o.gui
    assert o.target_for(r"C:\x.pdf", "xlsx") == "docx"
    assert o.target_for(r"C:\x.docx", "xlsx") is None          # Word ne ide u Word
    assert o.target_for(r"C:\x.txt", "xlsx") is None

    o = cli.parse(["--u", "PDF", "x.docx", "--odmah", "y.xlsx"], cwd=r"C:\fascikla")
    assert o.target == "pdf" and o.now
    assert o.files == [Path(r"C:\fascikla\x.docx"), Path(r"C:\fascikla\y.xlsx")]
    assert o.target_for("x.docx", "docx") == "pdf" and o.target_for("x.pdf", "docx") is None

    o = cli.parse(["a.pdf", "b.pptx"], cwd=r"C:\f")
    assert o.target is None and not o.now
    assert o.target_for("a.pdf", "pptx") == "pptx" and o.target_for("b.pptx", "docx") == "pdf"

    for value, expected in (("png", "png"), ("JPEG", "jpg"), (".xlsx", "xlsx"), ("word", "docx")):
        assert cli.parse(["--u", value]).target == expected

    o = cli.parse(["--samotest", r"C:\log.txt", "pptx", r"C:\a.pdf", r"C:\b.pdf"])
    assert o.selftest == cli.SelfTest(Path(r"C:\log.txt"), "pptx", [r"C:\a.pdf", r"C:\b.pdf"])

    assert cli.parse(["--registruj-meni"]).register_menu and not cli.parse(["--registruj-meni"]).gui
    assert cli.parse(["--odjavi-meni"]).unregister_menu
    assert cli.parse([]) == cli.Options()

    for bad in (["--u", "gif", "a.pdf"], ["--nepoznato"], ["--u"], ["--samotest", "l.txt", "pdf"],
                ["--registruj-meni", "--odjavi-meni"], ["--help"]):
        try:
            cli.parse(bad)
        except cli.CliError as e:
            assert str(e)
        else:
            raise AssertionError(f"očekivana greška za {bad}")

    batch = [single_instance.Forwarded(["--u", "xlsx", "--odmah", "t.pdf"], r"C:\d", 1),
             single_instance.Forwarded(["--nepoznato"], "", 2),
             single_instance.Forwarded(["--registruj-meni"], "", 3)]
    out = cli.parse_forwarded(batch)
    assert len(out) == 1 and out[0].files == [Path(r"C:\d\t.pdf")] and out[0].target == "xlsx"

    # --registruj-meni / --odjavi-meni bez diranja pravog registra
    calls = []
    orig = si.register, si.unregister
    try:
        si.register = lambda **kw: calls.append(("reg", sorted(kw.get("extra_pdf_sources", ()))))
        si.unregister = lambda: calls.append("unreg")
        assert cli.run_menu_command(cli.parse(["--registruj-meni"])) == 0
        assert cli.run_menu_command(cli.parse(["--odjavi-meni"])) == 0
        assert calls[1] == "unreg" and calls[0][0] == "reg"
        assert ".jpg" in calls[0][1] and ".heic" in calls[0][1]   # i slike dobijaju „Konvertuj → u PDF“

        def fail(**kw):
            raise PermissionError("zabranjeno")
        si.register = fail
        assert cli.run_menu_command(cli.parse(["--registruj-meni"])) == 1
    finally:
        si.register, si.unregister = orig


# ---------------------------------------------------------------------- registar

def _values(path: str) -> dict:
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
        out, i = {}, 0
        while True:
            try:
                name, val, _ = winreg.EnumValue(k, i)
            except OSError:
                return out
            out[name] = val
            i += 1


def _subkeys(path: str) -> list[str]:
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
        out, i = [], 0
        while True:
            try:
                out.append(winreg.EnumKey(k, i))
            except OSError:
                return out
            i += 1


def _exists(path: str) -> bool:
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CURRENT_USER, path))
        return True
    except OSError:
        return False


def test_registry():
    real_before = si.is_registered()
    exe = r"C:\Program Files\Konverter fajlova\Konverter fajlova.exe"
    written = si.register(exe, root_key=TEST_CLASSES)
    try:
        assert si.is_registered(TEST_CLASSES)
        assert len(written) == len(si._menus())
        sfa = TEST_CLASSES + r"\SystemFileAssociations"
        assert {".pdf", ".docx", ".doc", ".pptx", ".xlsx", ".csv"} <= set(_subkeys(sfa))

        pdf = sfa + r"\.pdf\shell\KonverterFajlova"
        v = _values(pdf)
        assert v["MUIVerb"] == "Konvertuj" and v["SubCommands"] == "" and v["Icon"] == exe + ",0"
        assert v["MultiSelectModel"] == "Player"
        assert _subkeys(pdf + r"\shell") == ["01_docx", "02_pptx", "03_xlsx", "04_png"]
        labels = [_values(rf"{pdf}\shell\{n}")["MUIVerb"] for n in _subkeys(pdf + r"\shell")]
        assert labels == ["u Word", "u PowerPoint", "u Excel", "u slike (PNG)"]
        cmd = _values(pdf + r"\shell\01_docx\command")[""]
        assert cmd == f'"{exe}" --u docx --odmah "%1"', cmd
        assert _values(pdf + r"\shell\04_png\command")[""].endswith('--u png --odmah "%1"')

        for ext in (".docx", ".pptx", ".xlsx"):
            base = rf"{sfa}\{ext}\shell\KonverterFajlova"
            assert _subkeys(base + r"\shell") == ["01_pdf"]
            assert _values(base + r"\shell\01_pdf")["MUIVerb"] == "u PDF"
            assert _values(base + r"\shell\01_pdf\command")[""] == f'"{exe}" --u pdf --odmah "%1"'

        # Ono što bi Explorer pokrenuo mora da se pročita kao ispravan poziv
        argv = ["--u", "docx", "--odmah", r"C:\Users\x\Desktop\a b.pdf"]
        assert cli.parse(argv).target_for(argv[-1], "xlsx") == "docx"

        # Dodatne ekstenzije (slike) dobijaju „u PDF“
        si.register(exe, root_key=TEST_CLASSES, extra_pdf_sources=[".PNG", ".jpg"])
        assert _values(sfa + r"\.png\shell\KonverterFajlova\shell\01_pdf\command")[""].endswith('--u pdf --odmah "%1"')

        # Ponovna registracija briše stare stavke i ekstenzije i ne duplira ih
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, pdf + r"\shell\99_staro") as _:
            pass
        si.register(exe, root_key=TEST_CLASSES, prefix_args=[r"C:\app\app.pyw"], icon=r"C:\app\ikona.ico")
        assert "99_staro" not in _subkeys(pdf + r"\shell")
        assert not _exists(sfa + r"\.png\shell\KonverterFajlova") and not _exists(sfa + r"\.jpg\shell\KonverterFajlova")
        assert _values(pdf)["Icon"] == r"C:\app\ikona.ico"
        assert _values(pdf + r"\shell\02_pptx\command")[""] == (
            f'"{exe}" "C:\\app\\app.pyw" --u pptx --odmah "%1"')

        # Tuđ verb na istoj ekstenziji ostaje posle odjave
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, sfa + r"\.pdf\shell\TudjiProgram") as _:
            pass
        assert si.unregister(root_key=TEST_CLASSES) == len(si._menus())
        assert not si.is_registered(TEST_CLASSES)
        assert not _exists(pdf) and _exists(sfa + r"\.pdf\shell\TudjiProgram")
        assert si.unregister(root_key=TEST_CLASSES) == 0
    finally:
        si._delete_tree(winreg.HKEY_CURRENT_USER, TEST_ROOT)
        try:  # roditelj samo ako je prazan (može ga koristiti i drugi test)
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TEST_BASE)
        except OSError:
            pass
    assert not _exists(TEST_ROOT)
    assert si.is_registered() == real_before  # pravi Classes nije diran

    exe2, prefix, icon = si.default_launcher()
    assert Path(exe2).exists() and prefix and prefix[0].endswith("app.pyw") and icon.endswith("ikona.ico")


# ---------------------------------------------------------------------- jedna instanca

NAME = f"KonverterFajlovaTest-meni-{os.getpid()}"


def child(name: str, state_dir: str, out: str, arg: str, listen_delay: str):
    """Jedan „Explorer“ proces: prvi skuplja argumente ostalih i upisuje ih u out."""
    inst = single_instance.SingleInstance(name, Path(state_dir))
    if not inst.acquire_or_forward(["--u", "docx", "--odmah", arg]):
        print("PROSLEDIO", flush=True)
        return
    print("PRVI", flush=True)
    time.sleep(float(listen_delay))  # kao da se prozor još otvara
    batches = []
    inst.start_listener(lambda b: batches.append([list(f.argv) for f in b]))
    deadline = time.monotonic() + 8
    while time.monotonic() < deadline and sum(map(len, batches)) < int(os.environ.get("KF_EXPECT", "0")):
        time.sleep(0.05)
    time.sleep(0.6)
    Path(out).write_text(json.dumps({"own": arg, "batches": batches}), encoding="utf-8")
    inst.close()


def _spawn(n: int, out: Path, state: Path, listen_delay: float) -> list[str]:
    env = dict(os.environ, KF_EXPECT=str(n - 1))
    procs = [subprocess.Popen([sys.executable, "-I", "-X", "utf8", __file__, "--dete", NAME, str(state), str(out),
                               rf"C:\probe\fajl {i}.pdf", str(listen_delay)],
                              stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=env,
                              creationflags=subprocess.CREATE_NO_WINDOW)
             for i in range(n)]
    results = []
    for p in procs:
        so, se = p.communicate(timeout=60)
        assert p.returncode == 0, se
        results.append(so.strip())
    return results


def test_single_instance():
    state = WORK / "stanje"
    state.mkdir(parents=True, exist_ok=True)
    port_file = state / "instanca.json"

    # Zastareo port-fajl od ugašenog procesa ne sme da zbuni nove procese
    dead = subprocess.Popen([sys.executable, "-I", "-c", "pass"])
    dead.wait()
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        stale_port = s.getsockname()[1]
    port_file.write_text(json.dumps({"port": stale_port, "token": "x", "pid": dead.pid}), encoding="utf-8")

    # 1) Šest procesa odjednom (kao višestruki izbor u Exploreru), prvi kasni sa slušanjem
    out = WORK / "rezultat.json"
    t0 = time.monotonic()
    res = _spawn(6, out, state, listen_delay=1.5)
    assert res.count("PRVI") == 1 and res.count("PROSLEDIO") == 5, res
    data = json.loads(out.read_text(encoding="utf-8"))
    got = [a for b in data["batches"] for a in b]
    files = sorted(a[-1] for a in got)
    expected = sorted(rf"C:\probe\fajl {i}.pdf" for i in range(6) if rf"C:\probe\fajl {i}.pdf" != data["own"])
    assert files == expected, (files, expected)
    assert all(a[:3] == ["--u", "docx", "--odmah"] for a in got)
    assert len(data["batches"]) <= 2, data["batches"]  # skupljeno u jednu (najviše dve) grupe
    assert not port_file.exists()  # prva instanca je počistila za sobom
    print(f"  6 procesa: 1 prvi, 5 prosledilo, grupe={len(data['batches'])}, {time.monotonic() - t0:.1f} s")

    # 2) U istom procesu: druga instanca prosleđuje, pogrešan token se odbija, posle zatvaranja nova je prva
    a = single_instance.SingleInstance(NAME + "-b", state)
    assert a.acquire_or_forward([])
    received = []
    a.start_listener(received.extend, quiet_ms=150)
    b = single_instance.SingleInstance(NAME + "-b", state)
    assert not b.acquire_or_forward(["x.pdf"], timeout=5)

    info = json.loads(port_file.read_text(encoding="utf-8"))
    with socket.create_connection(("127.0.0.1", info["port"]), timeout=3) as s:
        s.sendall(json.dumps({"argv": ["zlo.pdf"], "token": "pogresan"}).encode() + b"\n")
        s.shutdown(socket.SHUT_WR)
        assert s.recv(16) == b""
    time.sleep(0.5)
    assert [f.argv for f in received] == [["x.pdf"]], received
    assert received[0].cwd == os.getcwd() and received[0].pid == os.getpid()

    a.close()
    assert not port_file.exists()
    c = single_instance.SingleInstance(NAME + "-b", state)
    assert c.acquire_or_forward([])
    c.close()


def main():
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True)
    try:
        test_cli()
        print("cli: OK")
        test_registry()
        print("registar: OK")
        test_single_instance()
        print("jedna instanca: OK")
    finally:
        shutil.rmtree(WORK, ignore_errors=True)
    assert not WORK.exists()
    print("OK")


if __name__ == "__main__":
    if sys.argv[1:2] == ["--dete"]:
        child(*sys.argv[2:7])
    else:
        main()
