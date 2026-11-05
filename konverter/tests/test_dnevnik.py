"""Test za #19: dnevnik grešaka (applog.py) i dijalog greške (error_dialog.py).

    py -I -X utf8 konverter\\tests\\test_dnevnik.py

Probni fajlovi su u %TEMP%\\kf_dnevnik i brišu se na kraju. Test privremeno koristi
clipboard i posle vraća tekst koji je bio u njemu. Dijalozi se otvaraju van ekrana.
"""

from __future__ import annotations

import ctypes
import logging
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
SRC = HERE.parent
sys.path.insert(0, str(SRC))

import win32clipboard  # noqa: E402

import applog  # noqa: E402
import error_dialog  # noqa: E402
import ui_common  # noqa: E402
from applog import log  # noqa: E402

WORK = Path(os.environ["TEMP"]) / "kf_dnevnik"
LINE = re.compile(r"^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\.\d{3} (DEBUG|INFO|WARNING|ERROR|CRITICAL) +"
                  r"\[\d+ [^\]]+\] \w+: ")



def _offscreen_place(self, parent):
    """Van ekrana i bez aktiviranja (SW_SHOWNOACTIVATE), da test ne krade fokus."""
    self.geometry("+-4000+-4000")
    self.update_idletasks()
    ctypes.windll.user32.ShowWindow(ctypes.windll.user32.GetParent(self.winfo_id()), 4)


error_dialog.ErrorDialog._place = _offscreen_place


def clip_get() -> str | None:
    win32clipboard.OpenClipboard()
    try:
        if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
            return win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
        return None
    finally:
        win32clipboard.CloseClipboard()


def clip_set(text: str | None):
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        if text is not None:
            win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()


def pump(root, cond, timeout=5.0):
    end = time.time() + timeout
    while time.time() < end:
        root.update()
        if cond():
            return True
        time.sleep(0.02)
    return False


def read_log(path: Path) -> str:
    for h in log.handlers:
        h.flush()
    return path.read_text(encoding="utf-8")


# ---------------------------------------------------------------------- dnevnik

def test_setup_and_format():
    path = applog.setup_logging(dir=WORK / "logs", level="DEBUG")
    assert path == WORK / "logs" / "konverter.log", path
    assert applog.log_dir() == WORK / "logs"
    log.debug("debug poruka čćšđž")
    log.info("Konvertujem %s", "ugovor.pdf")
    text = read_log(path)
    lines = text.splitlines()
    assert len(lines) == 2 and all(LINE.match(l) for l in lines), lines
    assert "MainThread" in lines[0] and "test_dnevnik: debug poruka čćšđž" in lines[0], lines[0]
    assert applog.recent_lines(1) == [lines[1]]

    applog.setup_logging(dir=WORK / "logs", level="INFO")   # drugi poziv ne duplira handler
    log.debug("ne sme da se vidi")
    log.info("jednom")
    text = read_log(path)
    assert "ne sme da se vidi" not in text and text.count("jednom") == 1
    assert sum(isinstance(h, logging.FileHandler) for h in log.handlers) == 1

    assert applog.level_from_settings({"dnevnik_nivo": "debug"}) == logging.DEBUG
    assert applog.level_from_settings({"dnevnik_nivo": "glupost"}) == logging.INFO
    assert applog.level_from_settings({}) == logging.INFO
    os.environ[applog.LEVEL_ENV] = "WARNING"
    try:
        assert applog.level_from_settings({"dnevnik_nivo": "DEBUG"}) == logging.WARNING
    finally:
        del os.environ[applog.LEVEL_ENV]


def test_rotation():
    d = WORK / "rot"
    path = applog.setup_logging(dir=d, level="INFO")              # prava veličina: 1 MB × 5
    row = "x" * 200
    for i in range(6000):                                          # ~1,4 MB
        log.info("%05d %s", i, row)
    for h in log.handlers:
        h.flush()
    assert (d / "konverter.log.1").exists()
    assert (d / "konverter.log.1").stat().st_size <= applog.MAX_BYTES
    assert path.stat().st_size < applog.MAX_BYTES
    tail = applog.recent_lines(50)
    assert len(tail) == 50 and "05999" in tail[-1], tail[-1]

    small = WORK / "rot2"                                          # broj kopija je ograničen
    applog.setup_logging(dir=small, level="INFO", max_bytes=2000, backups=5)
    for i in range(400):
        log.info("%04d %s", i, row)
    for h in log.handlers:
        h.flush()
    names = sorted(p.name for p in small.iterdir())
    assert names == ["konverter.log"] + [f"konverter.log.{k}" for k in range(1, 6)], names
    # Posle rotacije je tekući fajl skoro prazan: recent_lines dopunjava iz .1
    log.info("posle rotacije")
    tail = applog.recent_lines(10)
    assert len(tail) == 10 and tail[-1].endswith("posle rotacije"), tail

    # Drugi proces drži fajl otvoren -> rotacija ne uspe, ali dnevnik i dalje radi
    blocker = open(small / "konverter.log", "a", encoding="utf-8")
    try:
        for i in range(50):
            log.info("zaključano %d %s", i, row)
        for h in log.handlers:
            h.flush()
        text = (small / "konverter.log").read_text(encoding="utf-8")
        assert "zaključano 49" in text, "upis je stao dok je fajl bio zauzet"
        assert (small / "konverter.log").stat().st_size > 2000
    finally:
        blocker.close()
    old, applog.RETRY_ROLLOVER = applog.RETRY_ROLLOVER, 0
    try:
        for h in log.handlers:
            if isinstance(h, logging.FileHandler):
                h._retry_at = 0
        log.info("posle otključavanja %s", row)
        for h in log.handlers:
            h.flush()
        assert (small / "konverter.log").stat().st_size < 2000, "rotacija se nije nastavila"
    finally:
        applog.RETRY_ROLLOVER = old


# ---------------------------------------------------------------------- greške

def test_hooks_and_dialog():
    path = applog.setup_logging(dir=WORK / "hooks", level="INFO")
    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    shown = []

    def recorder(parent, message, exc=None):
        shown.append((message, exc))
        return error_dialog.show_error(parent, message, exc=exc)

    saved = clip_get()
    try:
        applog.install_excepthooks(root, show=recorder)
        assert sys.excepthook is applog._sys_hook and threading.excepthook is applog._thread_hook
        assert root.report_callback_exception == applog._tk_hook

        # 1) greška u pozadinskom thread-u: upis odmah, dijalog tek u glavnom thread-u
        def worker_boom():
            raise RuntimeError("pukao_thread_čćš")

        th = threading.Thread(target=worker_boom, name="Radnik-1")
        th.start()
        th.join()
        text = read_log(path)
        assert "Neuhvaćena greška u thread-u Radnik-1" in text, text
        assert "RuntimeError: pukao_thread_čćš" in text and "worker_boom" in text, text
        assert "[%d Radnik-1]" % os.getpid() in text or "Radnik-1" in text
        assert pump(root, lambda: shown), "dijalog za grešku iz thread-a nije prikazan"
        msg, exc = shown[0]
        assert isinstance(exc, RuntimeError) and msg == error_dialog.friendly_message(exc)
        dlg = applog._hooks["open"]
        assert isinstance(dlg, error_dialog.ErrorDialog) and dlg.winfo_exists()
        details = dlg.text.get("1.0", "end")
        assert "RuntimeError: pukao_thread_čćš" in details and "worker_boom" in details
        assert "Windows" in details and "Python" in details and "Office" in details
        assert "Neuhvaćena greška u thread-u Radnik-1" in details, "nema linija dnevnika u detaljima"
        assert not dlg.box.winfo_ismapped() and not dlg.expanded
        dlg.set_expanded(True)
        root.update()
        assert dlg.box.winfo_ismapped()
        dlg.set_expanded(False)

        # Kopiraj detalje -> sistemski clipboard
        dlg.copy()
        clip = clip_get()
        assert clip == dlg.details and "pukao_thread_čćš" in clip, (clip or "")[:200]
        assert root.clipboard_get() == clip
        assert dlg.btn_copy.cget("text") != error_dialog.t("Kopiraj detalje")

        # 2) dok je dijalog otvoren nova greška ide samo u dnevnik
        root.after(1, lambda: [][1])
        pump(root, lambda: "IndexError" in read_log(path))
        assert len(shown) == 1
        dlg.destroy()

        # 3) greška u Tk callback-u (after i komanda dugmeta)
        def tk_boom():
            return 1 / 0

        root.after(1, tk_boom)
        assert pump(root, lambda: len(shown) == 2), "dijalog za Tk grešku nije prikazan"
        text = read_log(path)
        assert "Greška u Tk callback-u" in text and "ZeroDivisionError" in text and "tk_boom" in text
        assert "tk_boom" in applog._hooks["open"].details
        applog._hooks["open"].destroy()
        # Ista greška odmah ponovo: samo dnevnik, bez novog dijaloga
        tk.Button(root, command=tk_boom).invoke()
        root.update()
        assert len(shown) == 2 and read_log(path).count("Greška u Tk callback-u") == 3  # i IndexError iz koraka 2

        # 4) show=True: pravi dijalog bez posrednika
        applog.install_excepthooks(root, show=True)
        root.after(1, lambda: open(WORK / "nema" / "fajl.txt"))
        assert pump(root, lambda: isinstance(applog._hooks["open"], error_dialog.ErrorDialog)
                    and applog._hooks["open"].winfo_exists())
        dlg = applog._hooks["open"]
        assert dlg.message.cget("text") == error_dialog.friendly_message(FileNotFoundError())
        dlg.btn_close.command()
        assert not dlg.winfo_exists()

        # 5) show=False: samo dnevnik
        applog.install_excepthooks(root, show=False)
        before = applog._hooks["count"]
        root.after(1, lambda: int("nije broj"))
        pump(root, lambda: applog._hooks["count"] > before)
        assert "ValueError" in read_log(path)
        assert not any(isinstance(w, tk.Toplevel) for w in root.winfo_children())

        # 6) probna greška (--probna-greska) ide istim putem
        applog.install_excepthooks(root, show=recorder)
        for kind in ("tk", "thread"):
            n = len(shown)
            error_dialog.raise_test_error(root, kind)
            assert pump(root, lambda: len(shown) == n + 1), kind
            assert isinstance(shown[-1][1], error_dialog.ProbnaGreska)
            applog._hooks["open"].destroy()
            applog._hooks["last"] = ("", 0.0)
        try:
            error_dialog.raise_test_error(root, "glavni")
            raise AssertionError("glavni: nema greške")
        except error_dialog.ProbnaGreska:
            pass
        text = read_log(path)
        assert "Probna greška (tk)" in text and "Probna greška (thread)" in text
        applog.install_excepthooks(root, show=False)

        # 7) red sa greškom u listi: meni i kopiranje
        item = SimpleNamespace(path=Path(r"C:\Dokumenti\izveštaj.pdf"), target="docx", status="error",
                               message="Word nije mogao da otvori fajl.", trace="Traceback…\nOSError: x")
        ok = SimpleNamespace(path=Path("b.pdf"), target="docx", status="done", message="")
        tree = ttk.Treeview(root, columns=("a",), show="headings")
        tree.pack()
        tree.insert("", "end", iid="r1", values=("a",))
        tree.insert("", "end", iid="r2", values=("b",))
        items = {"r1": item, "r2": ok}
        fallback_calls, popups = [], []
        menu_for_focus = error_dialog.bind_row_menu(tree, items.get, root,
                                                    fallback=lambda e: fallback_calls.append(e))
        orig_popup = tk.Menu.tk_popup
        tk.Menu.tk_popup = lambda self, x, y, entry="": popups.append(
            [self.entrycget(i, "label") for i in range(self.index("end") + 1)])
        try:
            root.deiconify()
            root.geometry("+-4000+-4000")
            pump(root, lambda: tree.bbox("r2"), 2)
            for iid in ("r2", "r1"):
                x, y, w, h = tree.bbox(iid)
                tree.event_generate("<Button-3>", x=x + 5, y=y + h // 2)
                root.update()
            tree.focus("r1")
            assert tree.bind("<Shift-F10>") and tree.bind("<App>")
            assert menu_for_focus() == "break"     # isto što radi Shift+F10 (bez krađe fokusa)
        finally:
            tk.Menu.tk_popup = orig_popup
        assert len(fallback_calls) == 1, fallback_calls
        labels = [error_dialog.t("Kopiraj detalje greške"), error_dialog.t("Prikaži detalje greške…")]
        assert popups == [labels, labels], popups
        assert tree.selection() == ("r1",)

        menu = tk.Menu(root, tearoff=0)
        assert not error_dialog.add_error_items(menu, ok, root)
        assert error_dialog.add_error_items(menu, item, root)
        menu.invoke(0)
        clip = clip_get()
        assert "izveštaj.pdf" in clip and "Word nije mogao da otvori fajl." in clip and "OSError: x" in clip, clip
        assert "Office" in clip and "docx" in clip
        menu.invoke(1)
        root.update()
        tops = [w for w in root.winfo_children() if isinstance(w, error_dialog.ErrorDialog)]
        assert tops and "OSError: x" in tops[-1].details
        for w in tops:
            w.destroy()
    finally:
        applog.uninstall_excepthooks()
        clip_set(saved)
        root.destroy()
    assert sys.excepthook is not applog._sys_hook


CHILD = r'''
import sys, threading
from pathlib import Path
sys.path.insert(0, sys.argv[1])
import applog, error_dialog
applog.setup_logging(dir=sys.argv[2], level="INFO")
import ctypes
def place(self, parent):
    self.geometry("+-4000+-4000")
    self.update_idletasks()
    ctypes.windll.user32.ShowWindow(ctypes.windll.user32.GetParent(self.winfo_id()), 4)
error_dialog.ErrorDialog._place = place
_init = error_dialog.ErrorDialog.__init__
def init(self, *a, **k):
    _init(self, *a, **k)
    Path(sys.argv[2], "dijalog.txt").write_text(self.message.cget("text"), encoding="utf-8")
    self.after(300, self.destroy)
error_dialog.ErrorDialog.__init__ = init
applog.install_excepthooks()          # još nema Tk-a
raise PermissionError(13, "Pristup odbijen", "C:\\x\\zakljucan.docx")
'''


def test_main_thread_crash():
    """Neuhvaćena greška u glavnom thread-u pre Tk-a: dnevnik + dijalog u privremenom root-u."""
    d = WORK / "glavni"
    d.mkdir(parents=True, exist_ok=True)
    r = subprocess.run([sys.executable, "-I", "-X", "utf8", "-c", CHILD, str(SRC), str(d)],
                       capture_output=True, text=True, encoding="utf-8", timeout=60)
    assert r.returncode == 1, (r.returncode, r.stderr)
    text = (d / "konverter.log").read_text(encoding="utf-8")
    assert "CRITICAL" in text and "Neuhvaćena greška, aplikacija se zatvara" in text, text
    assert "PermissionError" in text and "zakljucan.docx" in text
    shown = (d / "dijalog.txt").read_text(encoding="utf-8")
    assert shown == error_dialog.friendly_message(PermissionError()), shown
    assert "PermissionError" in r.stderr   # u konzoli i dalje standardni ispis


def test_system_info_and_messages():
    info = applog.system_info()
    assert list(info) == ["app", "windows", "arch", "python", "office", "language", "dpi"], info
    assert info["app"].startswith("Konverter fajlova ") and info["windows"].startswith("Windows ")
    assert info["python"].startswith(sys.version.split()[0])
    assert "ARM64" in info["arch"] or "x64" in info["arch"], info["arch"]
    assert info["office"], "Office nije pronađen u registru (a instaliran je)"
    print("  " + "\n  ".join(error_dialog.system_info_text().splitlines()))

    msgs = {error_dialog.friendly_message(e) for e in
            (MemoryError(), PermissionError(), FileNotFoundError(), OSError(28, "No space"), ValueError(), None)}
    assert len(msgs) == 5, msgs
    det = error_dialog.build_details("Poruka X", exc=None, tail=0)
    assert "Poruka X" in det and "Windows" in det and "== " not in det.split("\n")[1]
    try:
        raise KeyError("ključ")
    except KeyError as e:
        det = error_dialog.build_details("", exc=e)
    assert "KeyError: 'ključ'" in det and "test_system_info_and_messages" in det


def main():
    if WORK.exists():
        shutil.rmtree(WORK)
    WORK.mkdir(parents=True)
    try:
        for name, fn in list(globals().items()):
            if name.startswith("test_") and callable(fn):
                print(name)
                fn()
    finally:
        applog.shutdown_logging()
        shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
