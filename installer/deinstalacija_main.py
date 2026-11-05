"""Deinstaliraj.exe (u instaliranoj fascikli; poziva ga „Aplikacije > Instalirane aplikacije“).

    Deinstaliraj.exe                         prozor sa potvrdom
    Deinstaliraj.exe --tiho                  bez prozora
    Deinstaliraj.exe --obrisi-podesavanja    obriši i %APPDATA%\\Konverter (podešavanja, istorija)
    Deinstaliraj.exe --dnevnik <fajl>        dopiši ishod u fajl

Exe koji radi ne može da obriše sam sebe, pa se prvo kopira u %TEMP% i nastavlja
odatle (--iz-kopije <fascikla>); kopija se na kraju sama briše.
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import instalacija as ins  # noqa: E402
import i18n  # noqa: E402
from i18n import t  # noqa: E402

FROZEN = getattr(sys, "frozen", False)


def parse_args(argv):
    hide = argparse.SUPPRESS
    p = argparse.ArgumentParser(prog="Deinstaliraj", add_help=False)
    p.add_argument("--tiho", action="store_true")
    p.add_argument("--obrisi-podesavanja", action="store_true")
    p.add_argument("--dnevnik", type=Path)
    p.add_argument("--putanja", type=Path, help=hide)      # bez build-a: koju instalaciju
    p.add_argument("--iz-kopije", type=Path, help=hide)    # interno
    return p.parse_args(argv)


def write_log(path: Path | None, line: str):
    if path:
        try:
            with open(path, "a", encoding="utf-8") as f:
                f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} deinstalacija {line}\n")
        except OSError:
            pass


def relaunch_from_temp(folder: Path, argv: list[str]):
    copy = Path(tempfile.gettempdir()) / f"Deinstaliraj-{os.getpid()}.exe"
    shutil.copy2(sys.executable, copy)
    subprocess.Popen([str(copy), *argv, "--iz-kopije", str(folder)], close_fds=True,
                     creationflags=0x00000008)  # DETACHED_PROCESS


def finish(a):
    if FROZEN and a.iz_kopije:
        ins.delete_self_later(Path(sys.executable))


def silent(a, folder: Path) -> int:
    try:
        ins.uninstall(folder, a.obrisi_podesavanja)
        write_log(a.dnevnik, f"OK {folder}")
        return 0
    except Exception as e:
        write_log(a.dnevnik, f"GREŠKA {e}")  # i18n: ne (dnevnik)
        return 1
    finally:
        finish(a)


def gui(a, folder: Path, info: ins.Info):
    import tkinter as tk
    from tkinter import messagebox

    from prozor import Wizard

    w = Wizard(t("Uklanjanje — {name}", name=info.app_name))
    body = w.new_page(t("Ukloni {name}", name=info.app_name), t("Verzija {v}", v=info.version))
    w.text(body, t("Ukloniću program, prečice i stavku iz menija desnog klika. Fajlovi koje si konvertovao ostaju."))
    wipe = tk.BooleanVar(value=a.obrisi_podesavanja)
    w.check(body, t("Obriši i podešavanja i istoriju"), wipe)
    w.text(body, info.settings_dir, muted=True)

    def done(_):
        write_log(a.dnevnik, f"OK {folder}")
        page = w.new_page(t("Uklonjeno"))
        w.text(page, t("{name} je uklonjen sa računara.", name=info.app_name))
        w.button(t("Zatvori"), w.root.destroy, primary=True)

    def failed(msg):
        write_log(a.dnevnik, f"GREŠKA {msg}")  # i18n: ne (dnevnik)
        messagebox.showerror(t("Uklanjanje nije uspelo"), msg)
        w.root.destroy()

    def start():
        if ins.processes_in(folder) and not messagebox.askokcancel(
                t("Konverter je otvoren"), t("Konverter fajlova je sada otvoren. Zatvoriću ga. Nastavi?")):
            return
        delete = wipe.get()
        w.progress_page(t("Uklanjam…"))
        w.run(lambda progress: ins.uninstall(folder, delete, progress), done, failed)

    w.button(t("Ukloni"), start, primary=True)
    w.button(t("Otkaži"), w.root.destroy)
    w.root.mainloop()


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    a = parse_args(argv)
    i18n.init()  # pre brisanja podešavanja: jezik koji je korisnik izabrao u aplikaciji
    if FROZEN and not a.iz_kopije and not a.putanja:
        relaunch_from_temp(Path(sys.executable).resolve().parent, argv)
        return 0
    folder = a.iz_kopije or a.putanja
    if folder is None:
        write_log(a.dnevnik, "GREŠKA nije data fascikla (--putanja)")  # i18n: ne (dnevnik)
        return 2
    info = ins.Info.load(folder)
    if a.tiho:
        return silent(a, folder)
    try:
        if info is None:
            from tkinter import messagebox

            messagebox.showerror(t("Uklanjanje"), t("U fascikli „{d}“ nema instalacije Konvertera.", d=folder))
            return 1
        gui(a, folder, info)
        return 0
    finally:
        finish(a)


if __name__ == "__main__":
    sys.exit(main())
