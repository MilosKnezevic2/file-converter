"""Test za #18: automatsko ažuriranje (updater.py, update_ui.py).

    py -I -X utf8 konverter\\tests\\test_azuriranje.py
    (KF_KEEP=1 ostavlja snimke prozora u %TEMP%\\kf_azuriranje)

Lokalni http.server na 127.0.0.1 služi manifest i lažni „setup“; instalacija se testira lažnim
pokretačem (ništa se stvarno ne instalira). Podešavanja idu u %TEMP%\\kf_azuriranje, ne u pravi fajl.
"""

from __future__ import annotations

import ctypes
import hashlib
import http.server
import json
import os
import shutil
import socket
import sys
import threading
import time
import tkinter as tk
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

import ui_common  # noqa: E402
import update_ui  # noqa: E402
import updater  # noqa: E402
from version import __version__  # noqa: E402

BASE = Path(os.environ.get("TEMP", Path.home())) / "kf_azuriranje"
KEEP = os.environ.get("KF_KEEP") == "1"
ERRORS: list[str] = []

SETUP = b"MZ lazni setup " + os.urandom(300_000)
SETUP_SHA = hashlib.sha256(SETUP).hexdigest()
ROUTES: dict[str, tuple[int, bytes, dict]] = {}
HITS: dict[str, int] = {}


class Handler(http.server.BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def do_GET(self):
        HITS[self.path] = HITS.get(self.path, 0) + 1
        if self.path == "/sporo.exe":  # 8 MB, polako: za otkazivanje
            self.send_response(200)
            self.send_header("Content-Length", str(8 * 1024 * 1024))
            self.end_headers()
            try:
                for _ in range(512):
                    self.wfile.write(b"x" * 16384)
                    time.sleep(0.02)
            except OSError:
                pass
            return
        code, body, headers = ROUTES.get(self.path, (404, b"nema", {}))
        self.send_response(code)
        for k, v in headers.items():
            self.send_header(k, v)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        try:
            self.wfile.write(body)
        except OSError:
            pass


def manifest(version, path="/setup.exe", sha=SETUP_SHA, **extra):
    return json.dumps({"version": version, "url": f"{SRV}{path}", "sha256": sha, "notes": "Brže.\nManje grešaka.",
                       "min_version": None, **extra}).encode()


def route(path, body, code=200, **headers):
    ROUTES[path] = (code, body, headers)


def free_port() -> int:
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
    s.close()
    return port


def raises(fn, exc=updater.UpdateError) -> str:
    try:
        fn()
    except exc as e:
        return str(e)
    raise AssertionError(f"očekivao sam {exc.__name__}")


# ---------------------------------------------------------------- jezgro

def test_versions():
    cv = updater.compare_versions
    assert cv("1.2.0", "1.10.0") < 0
    assert cv("1.2", "1.2.0") == 0 and cv("v2.0.0", "2.0.0") == 0
    assert cv("1.2.0-beta.2", "1.2.0") < 0 and cv("1.2.0-beta.2", "1.2.0-beta.10") < 0
    assert cv("1.2.0-beta", "1.2.0-rc.1") < 0 and cv("1.2.0-rc.1", "1.2.0-rc.1.1") < 0
    assert cv("1.2.0+build5", "1.2.0") == 0 and cv("10.0.0", "9.99.99") > 0
    assert updater.is_newer("1.0.1", "1.0.0") and not updater.is_newer("1.0.0", "1.0.0")
    raises(lambda: updater.parse_version("1.x"), ValueError)


def test_urls():
    for ok in ("https://primer.rs/m.json", "http://127.0.0.1:8000/m.json", "http://localhost/m.json",
               "http://[::1]:9/m.json"):
        assert updater.check_url(ok) == ok
    for bad in ("http://primer.rs/m.json", "ftp://primer.rs/x", "file:///C:/x.json", "", "https://", "primer.rs"):
        raises(lambda: updater.check_url(bad))


def test_check():
    route("/m.json", manifest("9.1.0"))
    info = updater.check("1.0.0", url=f"{SRV}/m.json")
    assert info and info.version == "9.1.0" and info.sha256 == SETUP_SHA and "Brže" in info.notes
    assert not info.mandatory

    route("/isti.json", manifest(__version__))
    assert updater.check(__version__, url=f"{SRV}/isti.json") is None          # nema novije
    route("/stari.json", manifest("0.9.0"))
    assert updater.check("1.0.0", url=f"{SRV}/stari.json") is None

    route("/obavezno.json", manifest("2.0.0", min_version="1.5.0"))
    assert updater.check("1.0.0", url=f"{SRV}/obavezno.json").mandatory
    assert not updater.check("1.6.0", url=f"{SRV}/obavezno.json").mandatory

    route("/lista.json", manifest("2.0.0", notes=["Prvo", "Drugo"]))
    assert updater.check("1.0.0", url=f"{SRV}/lista.json").notes == "• Prvo\n• Drugo"

    route("/bom.json", b"\xef\xbb\xbf" + manifest("2.0.0"))
    assert updater.check("1.0.0", url=f"{SRV}/bom.json")

    # neispravni manifesti: bez rušenja None, a sa raise_errors poruka
    bad = {"/los-json.json": b"{nije json", "/bez-sha.json": json.dumps({"version": "2.0.0", "url": f"{SRV}/x"}).encode(),
           "/kratak-sha.json": manifest("2.0.0", sha="abc"), "/los-ver.json": manifest("dva"),
           "/http.json": json.dumps({"version": "2.0.0", "url": "http://primer.rs/s.exe", "sha256": SETUP_SHA}).encode(),
           "/niz.json": b"[1, 2]"}
    for path, body in bad.items():
        route(path, body)
        assert updater.check("1.0.0", url=f"{SRV}{path}") is None, path
        raises(lambda: updater.check("1.0.0", url=f"{SRV}{path}", raise_errors=True))

    assert "404" in raises(lambda: updater.check("1.0.0", url=f"{SRV}/nema.json", raise_errors=True))
    assert updater.check("1.0.0", url="") is None
    assert "https" in raises(lambda: updater.check("1.0.0", url="http://primer.rs/m.json", raise_errors=True))

    # preusmerenje na http adresu van localhost-a se odbija pre povezivanja
    route("/preusmeri.json", b"", code=302, Location="http://primer.invalid/m.json")
    assert "https" in raises(lambda: updater.check("1.0.0", url=f"{SRV}/preusmeri.json", raise_errors=True))
    route("/dobro-preusmeri.json", b"", code=302, Location="/m.json")
    assert updater.check("1.0.0", url=f"{SRV}/dobro-preusmeri.json").version == "9.1.0"


def test_unreachable():
    t0 = time.monotonic()
    url = f"http://127.0.0.1:{free_port()}/m.json"
    assert updater.check("1.0.0", url=url) is None
    msg = raises(lambda: updater.check("1.0.0", url=url, raise_errors=True))
    assert "nije dostupan" in msg, msg
    assert time.monotonic() - t0 < 10

    # server prima vezu ali nikad ne odgovara: timeout
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    s.listen(5)
    try:
        url = f"http://127.0.0.1:{s.getsockname()[1]}/m.json"
        t0 = time.monotonic()
        msg = raises(lambda: updater.check("1.0.0", url=url, timeout=1, raise_errors=True))
        assert "isteklo" in msg, msg
        assert time.monotonic() - t0 < 5
        assert updater.check("1.0.0", url=url, timeout=1) is None
    finally:
        s.close()


def test_download():
    dl = BASE / "dl"
    info = updater.UpdateInfo("9.1.0", f"{SRV}/setup.exe", SETUP_SHA, current="1.0.0")
    calls = []
    path = updater.download(info, progress=lambda d, t: calls.append((d, t)), dest_dir=dl)
    assert path.read_bytes() == SETUP and path.name == "setup.exe" and path.parent == dl
    assert calls[0] == (0, len(SETUP)) and calls[-1] == (len(SETUP), len(SETUP))
    assert not list(dl.glob("*.part"))

    hits = HITS.get("/setup.exe", 0)                      # već preuzet ispravan fajl se ne preuzima ponovo
    assert updater.download(info, dest_dir=dl) == path and HITS.get("/setup.exe", 0) == hits

    # pogrešan heš: fajl obrisan, greška
    route("/los.exe", SETUP[:-1] + b"!")
    bad = updater.UpdateInfo("9.1.0", f"{SRV}/los.exe", SETUP_SHA, current="1.0.0")
    assert "SHA-256" in raises(lambda: updater.download(bad, dest_dir=dl))
    assert not (dl / "los.exe").exists() and not (dl / "los.exe.part").exists()

    # pokvaren fajl iz prethodnog pokušaja se zamenjuje ispravnim
    path.write_bytes(b"pokvaren")
    assert updater.download(info, dest_dir=dl).read_bytes() == SETUP

    # ime bez .exe dobija svoje ime
    route("/preuzmi?id=7", SETUP)
    odd = updater.UpdateInfo("9.1.0", f"{SRV}/preuzmi?id=7", SETUP_SHA, current="1.0.0")
    assert updater.download(odd, dest_dir=dl).name == "KonverterFajlova-setup-9.1.0.exe"

    # otkazivanje
    ev = threading.Event()
    slow = updater.UpdateInfo("9.1.0", f"{SRV}/sporo.exe", SETUP_SHA, current="1.0.0")
    t0 = time.monotonic()
    raises(lambda: updater.download(slow, progress=lambda d, t: d > 100_000 and ev.set(), cancel=ev, dest_dir=dl),
           updater.UpdateCancelled)
    assert time.monotonic() - t0 < 6
    assert not (dl / "sporo.exe").exists() and not (dl / "sporo.exe.part").exists()

    # server nedostupan tokom preuzimanja
    gone = updater.UpdateInfo("9.1.0", f"http://127.0.0.1:{free_port()}/s.exe", SETUP_SHA, current="1.0.0")
    assert "nije dostupan" in raises(lambda: updater.download(gone, dest_dir=dl))
    assert not list(dl.glob("*.part"))

    # cleanup_downloads briše sve osim zadržanog
    updater.cleanup_downloads(keep=path)
    assert [p.name for p in dl.iterdir() if p.suffix == ".exe"] == [path.name]


def test_install():
    dl = BASE / "dl"
    exe = dl / "setup.exe"
    exe.parent.mkdir(parents=True, exist_ok=True)
    exe.write_bytes(SETUP)
    got, quit_calls = [], []

    def runner(cmd, **kw):
        got.append((cmd, kw))
        return "proc"

    assert updater.install(exe, SETUP_SHA, quit_app=lambda: quit_calls.append(1), runner=runner) == "proc"
    cmd, kw = got[0]
    assert cmd == [str(exe), "--tiho", "--pokreni", "--dnevnik", str(updater.install_log())], cmd
    assert kw["creationflags"] & updater.DETACHED_PROCESS and kw["close_fds"] and quit_calls == [1]

    # izmenjen fajl posle preuzimanja: ne pokreće se i briše se
    got.clear()
    exe.write_bytes(SETUP + b"x")
    assert "SHA-256" in raises(lambda: updater.install(exe, SETUP_SHA, quit_app=lambda: quit_calls.append(2),
                                                       runner=runner))
    assert not got and quit_calls == [1] and not exe.exists()
    raises(lambda: updater.install(dl / "nema.exe", runner=runner))

    def broken(cmd, **kw):
        raise OSError("nema dozvole")
    exe.write_bytes(SETUP)
    assert "nema dozvole" in raises(lambda: updater.install(exe, runner=broken))

    # dnevnik setup-a (format iz #06)
    updater.install_log().write_text("2026-11-05 12:00:00 setup GREŠKA x\n2026-11-05 12:01:00 setup OK 9.1.0 C:\\App\n",
                                     encoding="utf-8")
    assert updater.last_install_result() == ("OK", "9.1.0 C:\\App")


def test_settings_and_auto():
    ui_common.save_settings({"tudji_kljuc": 1})
    s = updater.get_settings()
    assert updater.configured_url(s) == updater.DEFAULT_URL            # bez podešavanja: GitHub izdanje
    assert not updater.should_auto_check({updater.KEY_URL: ""})        # prazna adresa = isključeno
    now = 1_800_000_000.0
    s = {updater.KEY_URL: f"{SRV}/m.json"}
    assert updater.auto_enabled(s) and updater.should_auto_check(s, now)
    assert not updater.should_auto_check({**s, updater.KEY_AUTO: False}, now)
    assert not updater.should_auto_check({**s, updater.KEY_LAST: now - 3600}, now)
    assert updater.should_auto_check({**s, updater.KEY_LAST: now - 25 * 3600}, now)
    assert updater.should_auto_check({**s, updater.KEY_LAST: now + 3600}, now)    # sat vraćen unazad
    assert updater.should_auto_check({**s, updater.KEY_LAST: "smeće"}, now)

    route("/m.json", manifest("9.1.0"))
    ui_common.save_settings({"tudji_kljuc": 1, updater.KEY_URL: f"{SRV}/m.json"})
    hits = HITS.get("/m.json", 0)
    info = updater.auto_check(now)
    assert info and info.version == "9.1.0"
    saved = ui_common.load_settings()
    assert saved[updater.KEY_LAST] == now and saved["tudji_kljuc"] == 1
    assert updater.auto_check(now + 60) is None and HITS["/m.json"] == hits + 1   # isti dan: bez zahteva

    updater.skip_version("9.1.0")
    assert updater.auto_check(now + 2 * 86400) is None                 # preskočena verzija
    route("/m.json", manifest("9.2.0"))
    assert updater.auto_check(now + 4 * 86400).version == "9.2.0"     # novija od preskočene se nudi
    route("/m.json", manifest("9.1.0", min_version="99.0.0"))
    assert updater.auto_check(now + 6 * 86400).version == "9.1.0"     # obavezna se ne preskače

    ui_common.save_settings({updater.KEY_URL: f"http://127.0.0.1:{free_port()}/m.json"})
    assert updater.auto_check(now) is None                            # bez interneta: tiho
    assert ui_common.load_settings()[updater.KEY_LAST] == now
    route("/m.json", manifest("9.1.0"))


# ---------------------------------------------------------------- interfejs

def _pump(root, cond, timeout=10.0):
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        root.update()
        if cond():
            return True
        time.sleep(0.02)
    return False


def _snapshot(win: tk.Misc, name: str):
    try:
        from PIL import ImageGrab
        _pump(win, lambda: False, timeout=0.4)   # Windows animacija pojavljivanja prozora
        win.update()
        x, y = win.winfo_rootx(), win.winfo_rooty()
        ImageGrab.grab(bbox=(x, y, x + win.winfo_width(), y + win.winfo_height())).save(BASE / name)
    except Exception as e:  # snimak je samo pomoć, ne deo testa
        print("snimak nije napravljen:", e)


def test_ui():
    root = tk.Tk()
    root.withdraw()
    root.report_callback_exception = lambda exc, val, tb: ERRORS.append(f"{exc.__name__}: {val}")
    ui_common.setup_display(root)
    ui_common.save_settings({"tudji_kljuc": 1})
    info = updater.UpdateInfo("9.1.0", f"{SRV}/setup.exe", SETUP_SHA, "Brže.\nManje grešaka.", current="1.0.0")

    # preuzimanje i instalacija (lažni instaler)
    installed, quits = [], []

    def fake_install(path, sha256=None, quit_app=None):
        installed.append((Path(path), sha256))
        quit_app()

    dlg = update_ui.UpdateDialog(root, info, quit_app=lambda: quits.append(1), installer=fake_install)
    assert _pump(root, lambda: dlg.winfo_viewable())
    assert dlg.btn_skip is not None and "9.1.0" in dlg.title() + "".join(
        w.cget("text") for w in dlg.winfo_children()[0].winfo_children() if isinstance(w, tk.Label))
    _snapshot(dlg, "dijalog.png")
    dlg.start()
    assert dlg.downloading and not dlg.btn_install.enabled and dlg.btn_later.cget("text") == "Otkaži"
    assert _pump(root, lambda: quits), "instalacija nije pozvana"
    assert installed[0][0].read_bytes() == SETUP and installed[0][1] == SETUP_SHA
    assert dlg.result == "install" and not dlg.winfo_exists()

    # pogrešan heš u dijalogu: greška, dugme „Pokušaj ponovo“, nema instalacije
    route("/los.exe", b"pogresno")
    bad = updater.UpdateInfo("9.1.0", f"{SRV}/los.exe", SETUP_SHA, current="1.0.0")
    installed.clear()
    dlg = update_ui.UpdateDialog(root, bad, installer=fake_install)
    dlg.start()
    assert _pump(root, lambda: not dlg.downloading)
    assert "SHA-256" in dlg.error.cget("text") and dlg.btn_install.enabled and not installed
    assert dlg.btn_install.cget("text") == "Pokušaj ponovo"
    _snapshot(dlg, "dijalog-greska.png")
    dlg.later()
    assert dlg.result == "later" and not dlg.winfo_exists()

    # otkazivanje dugmetom „Otkaži“
    slow = updater.UpdateInfo("9.1.0", f"{SRV}/sporo.exe", SETUP_SHA, current="1.0.0")
    dlg = update_ui.UpdateDialog(root, slow, installer=fake_install)
    dlg.start()
    assert _pump(root, lambda: dlg.bar.value and dlg.bar.value > 0.01)
    _snapshot(dlg, "dijalog-napredak.png")
    dlg.later()
    assert _pump(root, lambda: not dlg.downloading)
    assert "otkazano" in dlg.error.cget("text") and dlg.winfo_exists() and not installed
    dlg.destroy()

    # konverzija u toku: ne preuzima
    dlg = update_ui.UpdateDialog(root, info, can_install=lambda: "Sačekaj da se konverzija završi.")
    dlg.start()
    assert not dlg.downloading and "konverzija" in dlg.error.cget("text")
    dlg.skip()
    assert dlg.result == "skip" and ui_common.load_settings()[updater.KEY_SKIP] == "9.1.0"
    assert ui_common.load_settings()["tudji_kljuc"] == 1

    # obavezno ažuriranje: nema „Preskoči“
    dlg = update_ui.UpdateDialog(root, updater.UpdateInfo("9.1.0", info.url, SETUP_SHA, min_version="5.0.0",
                                                          current="1.0.0"))
    assert dlg.btn_skip is None and info.notes == "Brže.\nManje grešaka."
    dlg.destroy()

    # sekcija u podešavanjima
    holder = tk.Toplevel(root, bg=ui_common.C["card"])
    sec = update_ui.section_factory()(holder, {updater.KEY_URL: "", updater.KEY_AUTO: False,
                                               updater.KEY_LAST: 1_800_000_000})
    sec.pack(fill="both", expand=True, padx=20, pady=16)
    assert sec.validate() is None and not sec.var_auto.get()
    sec.var_url.set("http://primer.rs/m.json")
    assert "https" in sec.validate()
    sec.check_now()
    assert "https" in sec.status.cget("text")
    sec.var_url.set(" https://primer.rs/m.json ")
    sec.var_auto.set(True)
    out = {}
    sec.collect(out)
    assert out == {updater.KEY_URL: "https://primer.rs/m.json", updater.KEY_AUTO: True}

    route("/isti.json", manifest(__version__))
    sec.var_url.set(f"{SRV}/isti.json")
    sec.check_now()
    assert sec.checking and not sec.btn_check.enabled
    assert _pump(root, lambda: not sec.checking)
    assert "najnoviju" in sec.status.cget("text") and sec.btn_check.enabled

    sec.var_url.set(f"http://127.0.0.1:{free_port()}/m.json")
    sec.check_now()
    assert _pump(root, lambda: not sec.checking)
    assert "nije dostupan" in sec.status.cget("text"), sec.status.cget("text")
    _snapshot(holder, "sekcija.png")

    # „Proveri sada“ sa novijom verzijom otvara dijalog (zatvara ga „Kasnije“ iz after petlje)
    seen = []

    def walk(w):
        for c in w.winfo_children():
            yield c
            yield from walk(c)

    def close_dialogs():
        for w in list(walk(root)):
            if isinstance(w, update_ui.UpdateDialog) and w.winfo_exists():
                seen.append(w.info.version)
                w.later()
        if not seen:
            root.after(100, close_dialogs)

    route("/m.json", manifest("9.1.0"))
    sec.var_url.set(f"{SRV}/m.json")
    root.after(100, close_dialogs)
    sec.check_now()
    assert _pump(root, lambda: not sec.checking and seen)
    assert seen == ["9.1.0"] and "9.1.0" in sec.status.cget("text")
    holder.destroy()

    # automatska provera pri pokretanju
    shown = []
    orig = update_ui.show_update
    update_ui.show_update = lambda parent, inf, q=None, c=None: shown.append(inf.version)
    try:
        ui_common.save_settings({updater.KEY_URL: f"{SRV}/m.json"})
        update_ui.start_auto_check(root, delay_ms=0)
        assert _pump(root, lambda: shown) and shown == ["9.1.0"]
        update_ui.start_auto_check(root, delay_ms=0)                 # isti dan: ništa
        _pump(root, lambda: False, timeout=0.5)
        assert shown == ["9.1.0"]
        ui_common.save_settings({})                                   # bez adrese: ništa
        update_ui.start_auto_check(root, delay_ms=0)
        _pump(root, lambda: False, timeout=0.3)
        assert shown == ["9.1.0"]
    finally:
        update_ui.show_update = orig

    root.destroy()
    assert not ERRORS, ERRORS


def main():
    global SRV
    shutil.rmtree(BASE, ignore_errors=True)
    BASE.mkdir(parents=True)
    ui_common.SETTINGS_FILE = BASE / "podesavanja.json"
    updater.download_dir = lambda: BASE / "dl"
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    srv.daemon_threads = True
    SRV = f"http://127.0.0.1:{srv.server_address[1]}"
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    route("/setup.exe", SETUP)
    try:
        for fn in (test_versions, test_urls, test_check, test_unreachable, test_download, test_install,
                   test_settings_and_auto, test_ui):
            fn()
            print(f"  {fn.__name__}: OK")
    finally:
        srv.shutdown()
        srv.server_close()
        if KEEP:
            print("Snimci:", BASE)
        else:
            shutil.rmtree(BASE, ignore_errors=True)
    print("OK")


SRV = ""

if __name__ == "__main__":
    main()
