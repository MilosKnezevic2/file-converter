"""Prijava e-mailom (account.py, account_ui.py) — bez interneta: lažni server na 127.0.0.1 koji,
kao Google Apps Script, na POST odgovara preusmerenjem (302) na stranu sa JSON rezultatom.

    py -I -X utf8 konverter\\tests\\test_prijava.py
    set KF_PRIJAVA_PRAVA=1 & py ... # + pravi upis i brisanje u tabeli (account.ENDPOINT)
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import threading
import time
import tkinter as tk
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import account  # noqa: E402
import ui_common  # noqa: E402

TMP = Path(tempfile.gettempdir()) / "kf_test_prijava"


class Fake:
    posts: list = []
    mode = "ok"          # ok | email | garbage | down


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        Fake.posts.append(json.loads(self.rfile.read(n)))
        if Fake.mode == "down":
            self.send_response(500)
            self.end_headers()
            return
        self.send_response(302)                                    # kao script.google.com
        self.send_header("Location", f"/echo?n={len(Fake.posts)}")
        self.end_headers()

    def do_GET(self):
        body = {"ok": {"ok": True}, "email": {"ok": False, "error": "email"}}.get(Fake.mode)
        data = json.dumps(body).encode() if body else b"<html>nije json</html>"
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(data)


def test_required():
    old = {k: os.environ.pop(k, None) for k in ("KONVERTER_PRIJAVA", "KONVERTER_BEZ_PRIJAVE")}
    try:
        assert not account.required()                               # iz izvornog koda: bez prijave
        os.environ["KONVERTER_PRIJAVA"] = "1"
        assert account.required()
        os.environ["KONVERTER_BEZ_PRIJAVE"] = "1"
        assert not account.required()                               # testovi zapakovane aplikacije
    finally:
        for k, v in old.items():
            os.environ.pop(k, None)
            if v is not None:
                os.environ[k] = v
    for ok in ("ana@primer.rs", "Ana.Petrovic+kf@mail.co.uk", "o'neil@x.com"):
        assert account.valid_email(ok), ok
    for bad in ("", "bez-majmuna", "a@b", "=1+1@a.bc", "x@-a.com", "a" * 65 + "@x.com", "ana @x.com"):
        assert not account.valid_email(bad), bad
    print("  kada je prijava obavezna, provera e-maila: OK")


def test_flow():
    Fake.posts.clear()
    Fake.mode = "ok"
    account.register("  Ana   Petrović ", "  Ana@Primer.RS ")
    s = ui_common.load_settings()
    assert s[account.KEY_EMAIL] == "ana@primer.rs" and len(s[account.KEY_ID]) == 36, s
    assert s[account.KEY_NAME] == "Ana Petrović", s
    p = Fake.posts[-1]
    assert p["action"] == "register" and p["email"] == "ana@primer.rs" and p["install_id"] == s[account.KEY_ID]
    assert p["name"] == "Ana Petrović"
    assert set(p) == {"action", "name", "email", "install_id", "app", "version", "arch", "lang"}, p   # ništa više
    assert account.signed_in()

    # javljanje: ne pre isteka dana, pa jednom posle
    n = len(Fake.posts)
    assert not account.heartbeat_if_due() and len(Fake.posts) == n
    assert account.heartbeat_if_due(now=time.time() + account.HEARTBEAT + 5)
    assert Fake.posts[-1]["action"] == "heartbeat" and Fake.posts[-1]["install_id"] == s[account.KEY_ID]
    assert Fake.posts[-1]["name"] == "Ana Petrović"

    # ponovna prijava iste instalacije zadržava ID
    account.register("Ana Petrović", "nova@primer.rs")
    assert ui_common.load_settings()[account.KEY_ID] == s[account.KEY_ID]
    # prijava iz 1.6.0 (bez imena) se traži ponovo
    ui_common.save_settings({**ui_common.load_settings(), account.KEY_NAME: ""})
    assert not account.signed_in()
    account.register("Ana Petrović", "nova@primer.rs")
    for bad in ("", " ", "1", "12345"):
        assert not account.valid_name(bad), bad

    # greške: poruka korisniku, prijava se ne pamti
    account.delete_my_data()
    assert Fake.posts[-1]["action"] == "delete" and not account.signed_in()
    for mode, needle in (("down", "nije dostupan"), ("garbage", "neočekivan"), ("email", "nije ispravna")):
        Fake.mode = mode
        try:
            account.register("Ana Petrović", "ana@primer.rs")
            raise AssertionError(mode)
        except account.AccountError as e:
            assert needle in str(e), (mode, str(e))
        assert not account.signed_in(), mode
    Fake.mode = "ok"
    print("  prijava, dnevno javljanje, brisanje, greške servera: OK")


def test_ui():
    import account_ui

    root = tk.Tk()
    root.withdraw()
    try:
        dlg = account_ui.SignInDialog(root)
        dlg._ok()
        assert "ime i prezime" in dlg.error.cget("text")              # bez imena nema prijave
        dlg.name_var.set("Ivan Ivić")
        dlg.var.set("pogresno")
        dlg._ok()
        assert "ispravnu" in dlg.error.cget("text")
        dlg.var.set("ivan@primer.rs")
        dlg._ok()
        assert "saglasnost" in dlg.error.cget("text")              # bez potvrde nema prijave
        dlg.agree.set(True)
        dlg._ok()
        deadline = time.time() + 10
        while dlg.winfo_exists() and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        assert dlg.ok and account.email() == "ivan@primer.rs" and account.name() == "Ivan Ivić"

        # Podešavanja → Nalog → Obriši moje podatke
        from tkinter import messagebox

        ask, info = messagebox.askyesno, messagebox.showinfo
        messagebox.askyesno = lambda *a, **k: True
        messagebox.showinfo = lambda *a, **k: None
        quit_called = []
        try:
            sec = account_ui.AccountSection(root, ui_common.load_settings(), quit_app=lambda: quit_called.append(1))
            sec._delete()
            deadline = time.time() + 10
            while not quit_called and time.time() < deadline:
                root.update()
                time.sleep(0.02)
        finally:
            messagebox.askyesno, messagebox.showinfo = ask, info
        assert quit_called and not account.signed_in() and Fake.posts[-1]["action"] == "delete"
    finally:
        root.destroy()
    print("  prozor za prijavu i brisanje iz podešavanja: OK")


def test_real():
    """Pravi upis i brisanje u tabeli (samo uz KF_PRIJAVA_PRAVA=1 i podešen account.ENDPOINT)."""
    if os.environ.get("KF_PRIJAVA_PRAVA") != "1" or not account.ENDPOINT:
        print("  prava tabela: preskočeno (KF_PRIJAVA_PRAVA=1)")
        return
    os.environ.pop("KONVERTER_PRIJAVA_URL", None)
    account.register("Test File Converter", "test.file.converter@example.com")
    assert account.heartbeat_if_due(now=time.time() + account.HEARTBEAT + 5)
    account.delete_my_data()
    print("  prava tabela: upis, javljanje i brisanje: OK")


def main():
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    orig = ui_common.SETTINGS_FILE
    ui_common.SETTINGS_FILE = TMP / "podesavanja.json"
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    os.environ["KONVERTER_PRIJAVA_URL"] = f"http://127.0.0.1:{server.server_address[1]}/exec"
    try:
        test_required()
        test_flow()
        test_ui()
        test_real()
    finally:
        server.shutdown()
        ui_common.SETTINGS_FILE = orig
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
