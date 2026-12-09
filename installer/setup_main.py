"""setup.exe: instalira ili nadograđuje Konverter fajlova za trenutnog korisnika.

    setup.exe                          prozor instalera
    setup.exe --tiho                   bez prozora (automatsko ažuriranje); izlazni kod 0 = uspeh
    setup.exe --bez-desktop-precice    bez prečice na radnoj površini
    setup.exe --putanja <dir>          druga fascikla za instalaciju
    setup.exe --pokreni                posle instalacije pokreni aplikaciju
    setup.exe --dnevnik <fajl>         dopiši ishod u fajl

Aplikacija je ugrađena kao paket.zip (PyInstaller --add-data). Bez build-a: --paket <zip>.
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import instalacija as ins  # noqa: E402
import i18n  # noqa: E402
from i18n import t  # noqa: E402


def parse_args(argv):
    hide = argparse.SUPPRESS
    p = argparse.ArgumentParser(prog="setup", add_help=False)
    p.add_argument("--tiho", action="store_true")
    p.add_argument("--bez-desktop-precice", action="store_true")
    p.add_argument("--putanja", type=Path)
    p.add_argument("--pokreni", action="store_true")
    p.add_argument("--dnevnik", type=Path)
    # za testove i razvoj: druga instalacija koja ne dira pravu
    p.add_argument("--paket", type=Path, help=hide)
    p.add_argument("--app-id", help=hide)
    p.add_argument("--naziv", help=hide)
    p.add_argument("--start-meni-dir", type=Path, help=hide)
    p.add_argument("--desktop-dir", type=Path, help=hide)
    p.add_argument("--reg-koren", help=hide)
    p.add_argument("--podesavanja-dir", type=Path, help=hide)
    p.add_argument("--bez-menija", action="store_true", help=hide)
    return p.parse_args(argv)


def options_from(a) -> ins.Options:
    o = ins.Options(target=a.putanja, menu=not a.bez_menija, start_menu_dir=a.start_meni_dir,
                    desktop_dir=a.desktop_dir, settings_dir=a.podesavanja_dir)
    if a.app_id:
        o.app_id = a.app_id
    if a.naziv:
        o.app_name = a.naziv
    if a.reg_koren:
        o.reg_root = a.reg_koren
    if a.bez_desktop_precice:
        o.desktop = False
    return o


def payload_path(a) -> Path:
    if a.paket:
        return a.paket
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "paket.zip"


def write_log(path: Path | None, line: str):
    if path:
        try:
            with open(path, "a", encoding="utf-8") as f:
                f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} setup {line}\n")
        except OSError:
            pass


def launch(exe: Path):
    subprocess.Popen([str(exe)], cwd=str(exe.parent), close_fds=True, creationflags=0x00000008)  # DETACHED


def _install_with_notice(a):
    """Nadogradnja iz aplikacije (--tiho --pokreni): mali prozor „Updating…“ dok traje, da korisnik
    ne pokrene aplikaciju usred zamene fajlova (tada je instaler zatvori). Bez Tk-a: bez prozora."""
    import os
    import threading

    if os.environ.get("KF_SETUP_BEZ_PROZORA") == "1":
        return ins.install(payload_path(a), options_from(a))
    try:
        import tkinter as tk
        from tkinter import ttk

        root = tk.Tk()
    except Exception:
        return ins.install(payload_path(a), options_from(a))
    result: dict = {}

    def work():
        try:
            result["info"] = ins.install(payload_path(a), options_from(a))
        except Exception as e:  # prijavljuje se posle zatvaranja prozora
            result["error"] = e

    root.title(t("Ažuriranje — {name}", name=ins.version.APP_NAME))
    root.resizable(False, False)
    root.attributes("-topmost", True)
    root.protocol("WM_DELETE_WINDOW", lambda: None)          # ne zatvara se dok traje instalacija
    frame = tk.Frame(root, padx=24, pady=18, bg="#FFFFFF")
    frame.pack(fill="both", expand=True)
    tk.Label(frame, text=t("Ažuriram {name}…", name=ins.version.APP_NAME), font=("Segoe UI", 12, "bold"),
             bg="#FFFFFF", anchor="w").pack(fill="x")
    tk.Label(frame, text=t("Aplikacija će se sama ponovo otvoriti za nekoliko sekundi."), font=("Segoe UI", 10),
             bg="#FFFFFF", fg="#5B6472", anchor="w").pack(fill="x", pady=(4, 12))
    bar = ttk.Progressbar(frame, mode="indeterminate", length=360)
    bar.pack(fill="x")
    bar.start(12)
    root.update_idletasks()
    w, h = root.winfo_reqwidth(), root.winfo_reqheight()
    root.geometry(f"+{(root.winfo_screenwidth() - w) // 2}+{(root.winfo_screenheight() - h) // 3}")
    th = threading.Thread(target=work, daemon=True)
    th.start()

    def check():
        if th.is_alive():
            root.after(150, check)
        else:
            root.destroy()

    root.after(150, check)
    root.mainloop()
    th.join()
    if "error" in result:
        raise result["error"]
    return result["info"]


def silent(a) -> int:
    try:
        info = _install_with_notice(a) if a.pokreni else ins.install(payload_path(a), options_from(a))
    except Exception as e:
        write_log(a.dnevnik, f"GREŠKA {e}")  # i18n: ne (dnevnik)
        if a.pokreni:  # ažuriranje: aplikacija je zatvorena, a stara verzija je ostala cela
            old = ins.Info.load(ins.default_target(options_from(a)))
            exe = ins.default_target(options_from(a)) / (old.exe if old else "")
            if old and exe.is_file():
                launch(exe)
        return 1
    folder = ins.default_target(options_from(a))
    write_log(a.dnevnik, f"OK {info.version} {folder}")
    if a.pokreni:
        launch(folder / info.exe)
    return 0


class SetupWindow:
    def __init__(self, a):
        from prozor import Wizard

        self.a = a
        self.opts = options_from(a)
        self.payload = payload_path(a)
        with ins.zipfile.ZipFile(self.payload) as zf:
            self.meta = ins.read_payload_info(zf)
        self.target = ins.default_target(self.opts)
        self.wiz = Wizard(t("Instalacija — {name}", name=self.opts.app_name))
        self.welcome()

    def welcome(self):
        import tkinter as tk

        import ui_common as ui
        from ui_common import C, px

        w, old = self.wiz, ins.Info.load(self.target)
        body = w.new_page(self.opts.app_name, t("Verzija {v}", v=self.meta["version"]))
        if old and old.version == self.meta["version"]:
            msg = t("Ova verzija je već instalirana. Instaliraću je ponovo; podešavanja i istorija ostaju.")
        elif old:
            msg = t("Na računaru je verzija {old}. Zameniću je verzijom {new}; podešavanja i istorija ostaju.",
                    old=old.version, new=self.meta["version"])
        else:
            msg = t("Pretvara PDF u Word, PowerPoint i Excel i nazad — sve lokalno, na tvom računaru.")
        w.text(body, msg)

        row = tk.Frame(body, bg=C["bg"])
        row.pack(fill="x", pady=(px(6), px(6)))
        tk.Label(row, text=t("Fascikla:"), font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        self.dir_label = tk.Label(row, text="", font=(ui.FONT, 9, "underline"), bg=C["bg"], fg=C["accent"],
                                  cursor="hand2", anchor="w")
        self.dir_label.pack(side="left", padx=(px(8), 0), fill="x", expand=True)
        self.dir_label.bind("<Button-1>", lambda e: self.pick_dir())
        self.show_dir()

        default_desktop = not self.a.bez_desktop_precice and ins.wanted_desktop(old)
        self.desktop = tk.BooleanVar(value=default_desktop)
        w.check(body, t("Napravi prečicu na radnoj površini"), self.desktop)
        w.text(body, t("Instalira se samo za tvoj nalog i ne traži administratorska prava."), muted=True)
        w.button(t("Instaliraj"), self.start, primary=True)
        w.button(t("Otkaži"), w.root.destroy)

    def show_dir(self):
        d = str(self.target)
        self.dir_label.configure(text=d if len(d) < 58 else "…" + d[-55:])

    def pick_dir(self):
        from tkinter import filedialog

        d = filedialog.askdirectory(title=t("Gde da instaliram?"), initialdir=str(self.target.parent))
        if d:
            d = Path(d)
            ours = ins.Info.load(d) or not d.exists() or not any(d.iterdir())
            self.target = d if ours else d / self.opts.app_name
            self.show_dir()

    def start(self):
        from tkinter import messagebox

        prev = ins.installed_location(self.opts)   # i aplikacija iz stare fascikle se zatvara
        running = ins.processes_in(self.target) or (prev is not None and ins.processes_in(prev))
        if running and not messagebox.askokcancel(
                t("Konverter je otvoren"),
                t("Konverter fajlova je sada otvoren. Zatvoriću ga da bih ga zamenio novom verzijom. Nastavi?")):
            return
        self.opts.target = self.target
        self.opts.desktop = self.desktop.get()
        self.wiz.progress_page(t("Instaliram…"))
        self.wiz.run(lambda progress: ins.install(self.payload, self.opts, progress, before_close=lambda n: True),
                     self.done, self.failed)

    def done(self, info):
        w = self.wiz
        write_log(self.a.dnevnik, f"OK {info.version} {self.target}")
        body = w.new_page(t("Gotovo!"))
        w.text(body, t("{name} {v} je instaliran. Naći ćeš ga u Start meniju.", name=info.app_name, v=info.version))
        if info.desktop_lnk:
            w.text(body, t("Prečica je i na radnoj površini."), muted=True)
        exe = self.target / info.exe
        w.button(t("Pokreni"), lambda: (launch(exe), w.root.destroy()), primary=True)
        w.button(t("Zatvori"), w.root.destroy)

    def failed(self, msg):
        from tkinter import messagebox

        write_log(self.a.dnevnik, f"GREŠKA {msg}")  # i18n: ne (dnevnik)
        messagebox.showerror(t("Instalacija nije uspela"), msg)
        self.welcome()


def main(argv=None) -> int:
    a = parse_args(sys.argv[1:] if argv is None else argv)
    i18n.init()  # jezik iz podešavanja aplikacije (ako je već instalirana) ili iz Windows-a
    if not payload_path(a).exists():
        write_log(a.dnevnik, "GREŠKA nema paket.zip")  # i18n: ne (dnevnik)
        return 2
    if a.tiho:
        return silent(a)
    SetupWindow(a).wiz.root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
