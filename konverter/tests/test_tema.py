"""Test za #13: tamni režim (theme.py) i prečice na tastaturi (shortcuts.py).

    py -I -X utf8 konverter\\tests\\test_tema.py
    (KF_KEEP=1 ostavlja snimke prozora u %TEMP%\\kf_tema)
"""

from __future__ import annotations

import ctypes
import os
import shutil
import sys
import time
import tkinter as tk
import winreg
from ctypes import wintypes
from pathlib import Path
from tkinter import ttk
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

import shortcuts as sc  # noqa: E402
import theme  # noqa: E402
import ui_common  # noqa: E402
from ui_common import C, FlatButton, Segmented, px  # noqa: E402

TEST_KEY = r"Software\KonverterFajlovaTest\tema"
ERRORS: list[str] = []


def _new_root() -> tk.Tk:
    root = tk.Tk()
    root.report_callback_exception = lambda exc, val, tb: ERRORS.append(f"{exc.__name__}: {val}")
    ui_common.setup_display(root)
    return root
WORK = Path(os.environ["TEMP"]) / "kf_tema"


# ---------------------------------------------------------------------- palete

def test_palettes():
    assert set(theme.LIGHT) == set(theme.DARK)
    for k, v in list(ui_common.C.items())[:11]:      # svetla paleta je trenutna ui_common.C
        assert theme.LIGHT[k].upper() == v.upper(), k
    bad = theme.check_contrast(theme.DARK)
    assert not bad, f"tamna paleta ispod 4.5:1: {bad}"
    worst = min(theme.contrast_ratio(theme.DARK[f], theme.DARK[b]) for f, b in theme.CONTRAST_PAIRS)
    print(f"  tamna: svi parovi ≥ 4.5:1 (najslabiji {worst:.2f})")
    print(f"  svetla (postojeća) ispod 4.5:1: {theme.check_contrast(theme.LIGHT)}")
    assert abs(theme.contrast_ratio("#FFFFFF", "#000000") - 21) < 0.01
    # Ista boja ne sme da znači različit ključ u dve palete (prebojavanje bi pogrešilo)
    for k1, v1 in theme.LIGHT.items():
        for k2, v2 in theme.DARK.items():
            assert v1.upper() != v2.upper(), (k1, k2, v1)
    # Unutar palete dozvoljeni su samo ovi duplikati (u obe palete imaju istu vrednost ili ih rešava redosled)
    allowed = {frozenset({"card", "on_accent", "disabled_on"}), frozenset({"accent", "work"}),
               frozenset({"on_accent", "disabled_on"})}
    for pal in (theme.LIGHT, theme.DARK):
        groups: dict[str, set] = {}
        for k, v in pal.items():
            groups.setdefault(v.upper(), set()).add(k)
        for keys in groups.values():
            assert len(keys) == 1 or frozenset(keys) in allowed, keys


# ---------------------------------------------------------------------- registar

def test_system_theme():
    try:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, TEST_KEY) as k:
            winreg.SetValueEx(k, "AppsUseLightTheme", 0, winreg.REG_DWORD, 0)
        assert theme.current_system_theme(TEST_KEY) == theme.TAMNA
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, TEST_KEY) as k:
            winreg.SetValueEx(k, "AppsUseLightTheme", 0, winreg.REG_DWORD, 1)
        assert theme.current_system_theme(TEST_KEY) == theme.SVETLA
        assert theme.current_system_theme(TEST_KEY, "NemaTeVrednosti") == theme.SVETLA
        assert theme.current_system_theme(TEST_KEY + r"\nema") == theme.SVETLA
    finally:
        for key in (TEST_KEY, TEST_KEY.rsplit("\\", 1)[0]):  # i roditelj, ako je ostao prazan
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key)
            except OSError:
                pass
    print(f"  sistemska tema sada: {theme.current_system_theme()}")


# ---------------------------------------------------------------------- prozor

def _hwnd(win) -> int:
    return int(win.wm_frame(), 16)


def _dark_attr(win) -> int:
    val = ctypes.c_int(-1)
    ctypes.windll.dwmapi.DwmGetWindowAttribute(wintypes.HWND(_hwnd(win)), 20, ctypes.byref(val), 4)
    return val.value


def _bbox(win):
    r = wintypes.RECT()
    if ctypes.windll.dwmapi.DwmGetWindowAttribute(wintypes.HWND(_hwnd(win)), 9, ctypes.byref(r),
                                                  ctypes.sizeof(r)) != 0:
        ctypes.windll.user32.GetWindowRect(wintypes.HWND(_hwnd(win)), ctypes.byref(r))
    return r.left, r.top, r.right, r.bottom


def _snap(win, name):
    from PIL import ImageGrab, ImageStat
    win.lift()
    win.attributes("-topmost", True)
    for _ in range(10):
        win.update()
        time.sleep(0.05)
    img = ImageGrab.grab(bbox=_bbox(win), all_screens=True)
    win.attributes("-topmost", False)
    img.save(WORK / name)
    gray = img.convert("L")
    title = gray.crop((0, 0, gray.width, max(4, int(24 * ui_common.S))))
    return ImageStat.Stat(gray).mean[0], ImageStat.Stat(title).mean[0]


class Demo:
    """Mala kopija glavnog prozora: isti widget-i, isti stilovi."""

    def __init__(self, root):
        self.root = root
        self.drawn = []
        root.title("Konverter — test teme")
        root.configure(bg=C["bg"])
        wrap = self.wrap = tk.Frame(root, bg=C["bg"], padx=px(20), pady=px(14))
        wrap.pack(fill="both", expand=True)
        self.title = tk.Label(wrap, text="Konverter fajlova", font=(ui_common.FONT_TITLE, 16), bg=C["bg"],
                              fg=C["text"])
        self.title.pack(anchor="w")
        self.sub = tk.Label(wrap, text="PDF ⇄ Word · PowerPoint · Excel", font=(ui_common.FONT, 9), bg=C["bg"],
                            fg=C["muted"])
        self.sub.pack(anchor="w")
        self.drop = tk.Canvas(wrap, height=px(70), bg=C["bg"], highlightthickness=0)
        self.drop.pack(fill="x", pady=px(10))
        self.drop.bind("<Configure>", lambda e: self.draw_drop())
        opts = tk.Frame(wrap, bg=C["bg"])
        opts.pack(fill="x")
        tk.Label(opts, text="PDF pretvori u:", font=(ui_common.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left")
        self.seg = Segmented(opts, [("docx", "Word"), ("pptx", "PowerPoint"), ("xlsx", "Excel")], "docx",
                             lambda k: None)
        self.seg.pack(side="left", padx=px(10))
        self.entry = tk.Entry(opts, width=10)
        self.entry.insert(0, "1-3, 5")
        self.entry.pack(side="left", padx=px(10))
        self.radio = tk.Radiobutton(opts, text="u fasciklu", value="x", font=(ui_common.FONT, 10), bg=C["bg"],
                                    fg=C["text"], activebackground=C["bg"], selectcolor=C["card"])
        self.radio.pack(side="left")
        card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True, pady=px(10))
        style = ttk.Style(root)
        style.theme_use("clam")
        style.configure("K.Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                        rowheight=px(26), font=(ui_common.FONT, 10), borderwidth=0)
        style.configure("K.Treeview.Heading", background="#F0F2F7", foreground=C["muted"],
                        font=(ui_common.FONT, 8, "bold"), relief="flat", padding=(px(8), px(5)))
        style.map("K.Treeview", background=[("selected", C["accent_soft"])])
        style.map("K.Treeview.Heading", background=[("active", "#E6E9F1")])
        style.layout("K.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.configure("K.Horizontal.TProgressbar", troughcolor="#E3E7F0", background=C["accent"],
                        bordercolor="#E3E7F0", lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(6))
        style.configure("K.Vertical.TScrollbar", background="#E3E7F0", troughcolor=C["card"],
                        bordercolor=C["card"], arrowcolor=C["muted"], lightcolor="#E3E7F0", darkcolor="#E3E7F0")
        self.tree = ttk.Treeview(card, columns=("file", "status"), show="headings", style="K.Treeview", height=5)
        self.tree.heading("file", text="FAJL", anchor="w")
        self.tree.heading("status", text="STATUS", anchor="w")
        self.tree.tag_configure("done", foreground=C["ok"])
        self.tree.tag_configure("error", foreground=C["err"])
        self.tree.tag_configure("working", foreground=C["work"])
        self.tree.tag_configure("cancelled", foreground=C["muted"])
        for i, (st, txt) in enumerate((("done", "✓ Gotovo — ugovor.docx"), ("error", "✕ Fajl je zaključan"),
                                       ("working", "Strana 3 od 9…"), ("cancelled", "Otkazano"), ("", "Čeka"))):
            self.tree.insert("", "end", iid=str(i), values=(f"fajl_{i}.pdf", txt), tags=(st,) if st else ())
        self.tree.selection_set("4")
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview, style="K.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(fill="x")
        self.prog = ttk.Progressbar(bottom, style="K.Horizontal.TProgressbar", maximum=10, value=6)
        self.prog.pack(side="left", fill="x", expand=True, padx=(0, px(16)))
        self.go = FlatButton(bottom, "Konvertuj", lambda: None, primary=True)
        self.go.pack(side="right")
        self.folder = FlatButton(bottom, "Otvori fasciklu", lambda: None)
        self.folder.pack(side="right", padx=px(6))
        self.off = FlatButton(bottom, "Očisti listu", lambda: None)
        self.off.set_enabled(False)
        self.off.pack(side="right")
        self.child = tk.Toplevel(root)
        self.child.withdraw()
        self.child_lbl = tk.Label(self.child, text="Dete", bg=C["card"], fg=C["text"])
        self.child_lbl.pack()

    def draw_drop(self):
        c = self.drop
        c.delete("all")
        w, h = c.winfo_width(), c.winfo_height()
        c.create_rectangle(2, 2, w - 2, h - 2, fill=C["card"], outline=C["dash"] if "dash" in C else "#B8C2D8",
                           dash=(6, 4), width=2)
        c.create_text(w / 2, h / 2, text="Prevuci fajlove ovde", font=(ui_common.FONT, 11, "bold"),
                      fill=C["text"])
        self.drawn.append(C["card"])


def _assert_palette(d: Demo, pal: dict, root):
    up = str.upper
    assert ui_common.C is C and C["bg"] == pal["bg"]
    assert up(root.cget("bg")) == pal["bg"].upper()
    assert up(d.title.cget("bg")) == pal["bg"].upper() and up(d.title.cget("fg")) == pal["text"].upper()
    assert up(d.sub.cget("fg")) == pal["muted"].upper()
    assert up(d.go.cget("bg")) == pal["accent"].upper() and up(d.go.cget("fg")) == pal["on_accent"].upper()
    assert up(d.folder.cget("bg")) == pal["card"].upper() and up(d.folder.cget("fg")) == pal["text"].upper()
    assert up(d.off.cget("fg")) == pal["disabled_fg"].upper()
    sel = d.seg.labels["docx"]
    assert up(sel.cget("bg")) == pal["accent"].upper() and up(sel.cget("fg")) == pal["on_accent"].upper()
    assert up(d.seg.labels["xlsx"].cget("bg")) == pal["card"].upper()
    assert up(d.seg.cget("bg")) == pal["border"].upper()
    assert up(d.radio.cget("selectcolor")) == pal["card"].upper()
    assert up(d.child_lbl.cget("bg")) == pal["card"].upper()
    assert up(str(d.tree.tag_configure("done", "foreground"))) == pal["ok"].upper()
    assert up(str(d.tree.tag_configure("error", "foreground"))) == pal["err"].upper()
    st = ttk.Style(root)
    assert up(st.lookup("K.Treeview", "background")) == pal["card"].upper()
    assert up(st.lookup("K.Treeview.Heading", "background")) == pal["heading"].upper()
    assert up(st.lookup("K.Vertical.TScrollbar", "background")) == pal["trough"].upper()
    assert up(st.lookup("K.Horizontal.TProgressbar", "troughcolor")) == pal["trough"].upper()
    assert d.drawn and d.drawn[-1] == pal["card"]


def test_window():
    root = _new_root()
    root.withdraw()
    d = Demo(root)
    root.geometry(f"{px(620)}x{px(430)}+{px(60)}+{px(60)}")
    listener = lambda eff: d.draw_drop()  # noqa: E731
    theme.add_listener(listener)
    try:
        root.update()
        theme.apply_theme(root, theme.TAMNA)
        assert theme.effective_theme() == theme.TAMNA and theme.current_mode() == theme.TAMNA
        _assert_palette(d, theme.DARK, root)
        assert d.entry.cget("bg").upper() == theme.DARK["card"].upper()
        assert d.entry.cget("insertbackground").upper() == theme.DARK["text"].upper()
        assert ttk.Style(root).lookup(".", "background").upper() == theme.DARK["bg"].upper()
        assert theme._state["watch"] is None
        root.deiconify()
        root.update()
        theme.refresh_window(root)  # naslovna traka tek kad prozor postoji na ekranu
        assert _dark_attr(root) == 1
        dark_mean, dark_title = _snap(root, "tamna.png")

        theme.apply_theme(root, theme.SVETLA)
        _assert_palette(d, theme.LIGHT, root)
        assert d.entry.cget("bg").upper() == "#FFFFFF"
        assert ttk.Style(root).lookup(".", "background").lower() == "#dcdad5"   # clam vraćen
        assert _dark_attr(root) == 0
        light_mean, light_title = _snap(root, "svetla.png")
        print(f"  osvetljenost prozora: tamna {dark_mean:.0f} (naslov {dark_title:.0f}), "
              f"svetla {light_mean:.0f} (naslov {light_title:.0f})")
        assert dark_mean < 70 < 200 < light_mean, (dark_mean, light_mean)
        assert dark_title < 80 and light_title > 180, (dark_title, light_title)

        # Prozor otvoren posle prebacivanja: <Map> ga sam prebojava, i naslovnu traku
        theme.apply_theme(root, theme.TAMNA)
        top = tk.Toplevel(root)
        lbl = tk.Label(top, text="x", bg="#F0F2F7", fg="#6B7385")   # „upisane“ svetle boje
        lbl.pack()
        for _ in range(10):
            root.update()
            time.sleep(0.02)
        assert lbl.cget("bg").upper() == theme.DARK["heading"].upper()
        assert lbl.cget("fg").upper() == theme.DARK["muted"].upper()
        assert _dark_attr(top) == 1
        top.destroy()

        # Prozor sa prečicama u tamnoj temi
        win = sc.show_shortcuts(root)
        for _ in range(10):
            root.update()
            time.sleep(0.02)
        assert _dark_attr(win) == 1
        assert sc.show_shortcuts(root) is win
        _snap(win, "precice_tamna.png")
        texts = [w.cget("text") for w in _all(win) if isinstance(w, tk.Label)]
        assert "Ctrl" in texts and "F1" in texts and "Dodaj fasciklu" in texts and "PDF u: Excel" in texts
        win.destroy()
        theme.apply_theme(root, theme.SVETLA)
        win = sc.show_shortcuts(root)
        _pump(root, 0.2)
        assert _dark_attr(win) == 0
        _snap(win, "precice_svetla.png")
        win.destroy()
        theme.apply_theme(root, theme.TAMNA)
        win = sc.show_shortcuts(root, available={"add_files", "convert"})
        texts = [w.cget("text") for w in _all(win) if isinstance(w, tk.Label)]
        assert "Dodaj fajlove" in texts and "Istorija" not in texts
        win.event_generate("<Escape>")
        root.update()
        assert not win.winfo_exists()

        # „Sistem“: provera na par sekundi prati promenu
        fake = {"v": theme.SVETLA}
        orig, theme.current_system_theme = theme.current_system_theme, lambda *a, **k: fake["v"]
        theme.WATCH_MS = 100
        try:
            assert theme.apply_theme(root, theme.SISTEM) == theme.SVETLA
            fake["v"] = theme.TAMNA
            _pump(root, 0.6)
            assert theme.effective_theme() == theme.TAMNA and C["bg"] == theme.DARK["bg"]
            fake["v"] = theme.SVETLA
            _pump(root, 0.6)
            assert theme.effective_theme() == theme.SVETLA
            theme.apply_theme(root, theme.TAMNA)
            assert theme._state["watch"] is None
            fake["v"] = theme.SVETLA
            _pump(root, 0.4)
            assert theme.effective_theme() == theme.TAMNA      # izabrana tamna ne prati sistem
        finally:
            theme.current_system_theme = orig
            theme.WATCH_MS = 2500

        # Izbor teme za podešavanja (pamti u privremeni fajl, ne u pravi)
        saved = ui_common.SETTINGS_FILE
        ui_common.SETTINGS_FILE = WORK / "podesavanja.json"
        try:
            ui_common.save_settings({"pdf_target": "pptx"})
            chooser = theme.theme_chooser(d.wrap)
            chooser.select(theme.SVETLA)
            assert theme.effective_theme() == theme.SVETLA
            assert ui_common.load_settings() == {"pdf_target": "pptx", "tema_rezim": "svetla"}
            assert theme.load_mode() == theme.SVETLA
        finally:
            ui_common.SETTINGS_FILE = saved
    finally:
        theme.remove_listener(listener)
        root.destroy()


def _all(w):
    yield w
    for c in w.winfo_children():
        yield from _all(c)


def _pump(root, seconds):
    end = time.time() + seconds
    while time.time() < end:
        root.update()
        time.sleep(0.02)


# ---------------------------------------------------------------------- prečice

def _ev(keysym, state=0, keycode=None, widget=None):
    return SimpleNamespace(keysym=keysym, state=state, keycode=keycode, widget=widget)


def test_match():
    m = lambda *a, **k: (r.action if (r := sc.match(_ev(*a, **k))) else None)  # noqa: E731
    CTRL, SHIFT, LOCK = sc.CONTROL, sc.SHIFT, 0x2
    assert m("o", CTRL, 0x4F) == "add_files"
    assert m("O", CTRL | LOCK, 0x4F) == "add_files"                   # Caps Lock
    assert m("O", CTRL | SHIFT, 0x4F) == "add_folder"
    assert m("Cyrillic_shcha", CTRL, 0x4F) == "add_files"            # ćirilični raspored: po kodu tastera
    assert m("o", CTRL | sc.ALT, 0x4F) is None                        # AltGr
    assert m("o", 0, 0x4F) is None
    assert m("Return", CTRL, 0x0D) == "convert" and m("Return", 0, 0x0D) is None
    assert m("KP_Enter", CTRL) == "convert"
    assert m("Escape", 0, 0x1B) == "cancel"
    assert m("Delete", 0, 0x2E) == "remove"
    assert m("a", CTRL, 0x41) == "select_all"
    for i, a in enumerate(("target_word", "target_ppt", "target_excel", "target_images"), start=1):
        assert m(str(i), CTRL, 0x30 + i) == a
        assert m(f"KP_{i}", CTRL, 0x60 + i) == a
    assert m("space", 0, 0x20) == "preview" and m("space", CTRL, 0x20) is None
    assert m("h", CTRL, 0x48) == "history"
    assert m("t", CTRL, 0x54) == "tools"
    assert m("comma", CTRL, 0xBC) == "settings"
    assert m("F1", 0, 0x70) == "help"
    assert len({s.action for s in sc.SHORTCUTS}) == len(sc.SHORTCUTS)


def test_bindings():
    root = _new_root()
    root.geometry("+40+40")
    hits: list[str] = []
    names = [s.action for s in sc.SHORTCUTS if s.action != "help"]
    actions = {a: (lambda a=a: hits.append(a)) for a in names}
    actions["help"] = lambda: hits.append("help")
    tree = ttk.Treeview(root)
    tree.pack()
    entry = tk.Entry(root)
    entry.pack()
    funcid = sc.bind_shortcuts(root, actions)
    other_hits = []
    root.bind("<KeyPress>", lambda e: other_hits.append(e.keysym), add="+")
    child = tk.Toplevel(root)
    child_entry = tk.Entry(child)
    child_entry.pack()
    try:
        root.update()

        def press(w, keysym, state=0, keycode=None):
            w.focus_force()
            root.update()
            kw = {"keysym": keysym, "state": state}
            if keycode is not None:
                kw["keycode"] = keycode
            w.event_generate("<KeyPress>", **kw)
            root.update()

        press(tree, "o", sc.CONTROL, 0x4F)
        press(tree, "O", sc.CONTROL | sc.SHIFT, 0x4F)
        press(tree, "Return", sc.CONTROL, 0x0D)
        press(tree, "Escape", 0, 0x1B)
        press(tree, "Delete", 0, 0x2E)
        press(tree, "a", sc.CONTROL, 0x41)
        press(tree, "3", sc.CONTROL, 0x33)
        press(tree, "space", 0, 0x20)
        press(tree, "comma", sc.CONTROL, 0xBC)
        press(tree, "F1", 0, 0x70)
        assert hits == ["add_files", "add_folder", "convert", "cancel", "remove", "select_all", "target_excel",
                        "preview", "settings", "help"], hits
        hits.clear()
        # Kucanje u polje: Ctrl+A, Delete, razmak, Ctrl+H, Esc pripadaju polju; F1 i dalje radi
        for args in (("a", sc.CONTROL, 0x41), ("Delete", 0, 0x2E), ("space", 0, 0x20), ("h", sc.CONTROL, 0x48),
                     ("Escape", 0, 0x1B), ("x", 0, 0x58)):
            press(entry, *args)
        assert hits == [], hits
        press(entry, "F1", 0, 0x70)
        assert hits == ["help"], hits
        hits.clear()
        # Drugi prozor ne dobija prečice glavnog
        press(child_entry, "o", sc.CONTROL, 0x4F)
        assert hits == [], hits
        assert other_hits, "tuđa <KeyPress> veza na root-u mora i dalje da radi"
        sc.unbind_shortcuts(root, funcid)
        n = len(other_hits)
        press(tree, "o", sc.CONTROL, 0x4F)
        assert hits == [] and len(other_hits) == n + 1
        # Bez "help" akcije F1 otvara prozor sa spiskom
        sc.bind_shortcuts(root, {"add_files": lambda: None})
        press(tree, "F1", 0, 0x70)
        win = getattr(root, "_kf_shortcuts_win", None)
        assert win is not None and win.winfo_exists()
        win.destroy()
    finally:
        root.destroy()


def main():
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        for name, fn in (("palete i kontrast", test_palettes), ("sistemska tema", test_system_theme),
                         ("prečice (match)", test_match), ("prečice (prozor)", test_bindings),
                         ("tema na prozoru", test_window)):
            print(name)
            fn()
            assert not ERRORS, ERRORS
    finally:
        if os.environ.get("KF_KEEP") != "1":
            shutil.rmtree(WORK, ignore_errors=True)
        else:
            print(f"  snimci: {WORK}")
    print("OK")


if __name__ == "__main__":
    main()
