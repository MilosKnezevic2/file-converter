"""Svetla i tamna tema.

    import theme
    theme.apply_theme(root, theme.load_mode())   # 'sistem' | 'svetla' | 'tamna'
    theme.add_listener(lambda eff: app._draw_drop(False))

apply_theme menja ui_common.C NA MESTU (svi moduli drže isti rečnik), pa novi
prozori odmah dobijaju prave boje. Postojeći widget-i se prebojavaju tako što se
svaka boja koja odgovara nekoj boji iz palete zameni bojom istog ključa iz nove
palete. FlatButton i Segmented se ponovo crtaju, a Canvas-e koje crtaju same
(zona za prevlačenje…) treba prekrtati preko add_listener.
"""

from __future__ import annotations

import ctypes
import sys
import tkinter as tk
from ctypes import wintypes
from tkinter import ttk

import ui_common
from applog import log
from i18n import t
from ui_common import C

SISTEM, SVETLA, TAMNA = "sistem", "svetla", "tamna"
MODES = (SISTEM, SVETLA, TAMNA)
SETTINGS_KEY = "tema_rezim"
WATCH_MS = 2500

PERSONALIZE = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"

# Prvih 11 ključeva su postojeći ui_common.C; ostalo su boje koje su do sada bile upisane direktno u kod.
LIGHT = {
    "bg": "#F4F6FA",
    "card": "#FFFFFF",
    "border": "#DDE2EC",
    "text": "#1E2430",
    "muted": "#6B7385",
    "accent": "#3157D5",
    "accent_hover": "#2647B8",
    "accent_soft": "#EAF0FF",
    "ok": "#1E8E4E",
    "err": "#C62F2F",
    "work": "#3157D5",
    "on_accent": "#FFFFFF",       # tekst na accent podlozi
    "heading": "#F0F2F7",         # zaglavlje tabele
    "heading_active": "#E6E9F1",
    "trough": "#E3E7F0",          # klizač, traka napretka
    "dash": "#B8C2D8",            # isprekidani okvir zone za prevlačenje
    "disabled_bg": "#C9CFDB",
    "disabled_fg": "#A8AFBD",
    "disabled_on": "#FFFFFF",     # tekst onemogućenog glavnog dugmeta
    "canvas": "#E8EBF1",          # pozadina pregleda strana
    "shadow": "#D2D8E3",
    "outline": "#CBD2DF",
    "control": "#9AA3B5",
    "head_soft": "#EEF2FA",
    "tile": "#EEF1F6",
}

DARK = {
    "bg": "#15181E",
    "card": "#1D2129",
    "border": "#343A46",
    "text": "#E6E9EF",
    "muted": "#9BA3B3",
    "accent": "#7EA2FF",
    "accent_hover": "#9DB8FF",
    "accent_soft": "#263352",
    "ok": "#4FC98A",
    "err": "#FF7D75",
    "work": "#7EA2FF",
    "on_accent": "#0D1323",
    "heading": "#232832",
    "heading_active": "#2B313C",
    "trough": "#2C323D",
    "dash": "#4B5468",
    "disabled_bg": "#2F3541",
    "disabled_fg": "#636B7B",
    "disabled_on": "#8A93A4",
    "canvas": "#101216",
    "shadow": "#0A0B0E",
    "outline": "#3A414E",
    "control": "#7D8699",
    "head_soft": "#252A34",
    "tile": "#2A2F39",
}

PALETTES = {SVETLA: LIGHT, TAMNA: DARK}

# Parovi (tekst, podloga) koji se stvarno pojavljuju u aplikaciji; WCAG AA traži ≥ 4.5:1.
CONTRAST_PAIRS = [
    ("text", "bg"), ("text", "card"), ("text", "accent_soft"), ("text", "heading"), ("text", "canvas"),
    ("muted", "bg"), ("muted", "card"), ("muted", "heading"), ("muted", "accent_soft"),
    ("accent", "bg"), ("accent", "card"), ("accent", "accent_soft"),
    ("ok", "bg"), ("ok", "card"), ("ok", "accent_soft"),
    ("err", "bg"), ("err", "card"), ("err", "accent_soft"),
    ("work", "card"), ("work", "accent_soft"),
    ("on_accent", "accent"), ("on_accent", "accent_hover"),
]

_state = {"mode": SISTEM, "effective": SVETLA, "root": None, "watch": None, "listeners": [], "ttk_saved": None}


# ---------------------------------------------------------------- kontrast

def relative_luminance(color: str) -> float:
    h = color.lstrip("#")
    out = []
    for i in (0, 2, 4):
        c = int(h[i:i + 2], 16) / 255
        out.append(c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * out[0] + 0.7152 * out[1] + 0.0722 * out[2]


def contrast_ratio(a: str, b: str) -> float:
    la, lb = relative_luminance(a), relative_luminance(b)
    return (max(la, lb) + 0.05) / (min(la, lb) + 0.05)


def check_contrast(palette: dict, minimum: float = 4.5) -> list[tuple[str, str, float]]:
    """Parovi koji ne prolaze WCAG AA."""
    return [(f, b, round(r, 2)) for f, b in CONTRAST_PAIRS
            if (r := contrast_ratio(palette[f], palette[b])) < minimum]


# ---------------------------------------------------------------- sistemska tema

def current_system_theme(key: str = PERSONALIZE, value: str = "AppsUseLightTheme") -> str:
    """'tamna' ako je u Windows podešavanjima izabran tamni režim za aplikacije, inače 'svetla'."""
    if sys.platform != "win32":
        return SVETLA
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            v, _ = winreg.QueryValueEx(k, value)
        return TAMNA if int(v) == 0 else SVETLA
    except (OSError, ValueError, TypeError):
        return SVETLA


def resolve(mode: str) -> str:
    if mode in (SVETLA, TAMNA):
        return mode
    return current_system_theme()


def current_mode() -> str:
    return _state["mode"]


def effective_theme() -> str:
    return _state["effective"]


def is_dark() -> bool:
    return _state["effective"] == TAMNA


def load_mode() -> str:
    m = ui_common.load_settings().get(SETTINGS_KEY, SISTEM)
    return m if m in MODES else SISTEM


def save_mode(mode: str):
    s = ui_common.load_settings()
    s[SETTINGS_KEY] = mode
    ui_common.save_settings(s)


def add_listener(fn):
    """fn(efektivna_tema) se poziva posle svake promene teme."""
    if fn not in _state["listeners"]:
        _state["listeners"].append(fn)


def remove_listener(fn):
    if fn in _state["listeners"]:
        _state["listeners"].remove(fn)


# ---------------------------------------------------------------- naslovna traka

def set_dark_titlebar(win: tk.Misc, dark: bool) -> bool:
    """Tamna naslovna traka (DWMWA_USE_IMMERSIVE_DARK_MODE). Vraća True ako je Windows prihvatio."""
    if sys.platform != "win32":
        return False
    try:
        win.update_idletasks()
        hwnd = int(win.wm_frame(), 16) or ctypes.windll.user32.GetParent(win.winfo_id())
        dwm = ctypes.windll.dwmapi
        dwm.DwmSetWindowAttribute.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
        val = ctypes.c_int(1 if dark else 0)
        ok = any(dwm.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)) == 0
                 for attr in (20, 19))   # 19 na Windows 10 pre 20H1
        user32 = ctypes.windll.user32
        user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND] + [ctypes.c_int] * 4 + [wintypes.UINT]
        # SWP_NOSIZE|NOMOVE|NOZORDER|NOACTIVATE|FRAMECHANGED: Windows ponovo iscrta okvir
        user32.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0004 | 0x0010 | 0x0020)
        return ok
    except Exception:
        log.exception("Naslovna traka nije promenjena")
        return False


# ---------------------------------------------------------------- prebojavanje widget-a

_FG_ORDER = ("text", "muted", "accent", "work", "ok", "err", "on_accent", "disabled_fg", "disabled_on", "control")
_BG_ORDER = ("bg", "card", "border", "accent_soft", "accent", "accent_hover", "heading", "heading_active",
             "trough", "disabled_bg", "canvas", "head_soft", "tile", "shadow", "outline", "dash")
_FG_OPTS = ("foreground", "activeforeground", "disabledforeground", "selectforeground", "insertbackground")
_BG_OPTS = ("background", "activebackground", "highlightbackground", "highlightcolor", "selectcolor",
            "selectbackground", "troughcolor", "readonlybackground", "disabledbackground")
_SYSTEM_COLORS = {  # podrazumevane Windows boje widget-a kojima niko nije zadao boju
    "SYSTEMBUTTONFACE": "bg", "SYSTEMWINDOW": "card", "SYSTEMWINDOWTEXT": "text", "SYSTEMBUTTONTEXT": "text",
    "SYSTEMHIGHLIGHT": "accent", "SYSTEMHIGHLIGHTTEXT": "on_accent", "SYSTEMDISABLEDTEXT": "disabled_fg",
    "SYSTEMWINDOWFRAME": "border", "SYSTEMMENU": "card", "SYSTEMMENUTEXT": "text",
}


def _lookup(order) -> dict[str, str]:
    """boja (velika slova) → ključ palete; obe palete, ključevi po prioritetu."""
    keys = list(order) + [k for k in LIGHT if k not in order]
    out: dict[str, str] = {}
    for k in keys:
        for pal in (LIGHT, DARK):
            out.setdefault(pal[k].upper(), k)
    return out


_FG_MAP = _lookup(_FG_ORDER)
_BG_MAP = _lookup(_BG_ORDER)


def _new_color(value, table: dict, system_ok: bool) -> str | None:
    if not isinstance(value, str) or not value:
        return None
    v = value.upper()
    key = table.get(v)
    if key is None and system_ok:
        key = _SYSTEM_COLORS.get(v)
    if key is None:
        return None
    new = C[key]
    return new if new.upper() != v else None


def _recolor_widget(w: tk.Misc):
    try:
        keys = set(w.keys())
    except tk.TclError:
        return
    sysmap = is_dark() or w.winfo_class() in ("Toplevel", "Tk")
    changes = {}
    for opts, table in ((_FG_OPTS, _FG_MAP), (_BG_OPTS, _BG_MAP)):
        for o in opts:
            if o in keys:
                try:
                    new = _new_color(str(w.cget(o)), table, sysmap)
                except tk.TclError:
                    continue
                if new:
                    changes[o] = new
    if changes:
        try:
            w.configure(**changes)
        except tk.TclError:
            pass


def _recolor_canvas_items(cnv: tk.Canvas):
    """Najbolje što se može za Canvas-e koji se sami ne prekrtavaju; čisto belo/crno se ne dira (strane, ikone)."""
    for item in cnv.find_all():
        try:
            kind = cnv.type(item)
            if kind in ("image", "window", "bitmap"):
                continue
            changes = {}
            for o in ("fill", "outline", "activefill"):
                try:
                    v = cnv.itemcget(item, o)
                except tk.TclError:
                    continue
                if not v or v.upper() in ("#FFFFFF", "#000000", "WHITE", "BLACK"):
                    continue
                new = _new_color(v, _FG_MAP if kind == "text" else _BG_MAP, False)
                if new:
                    changes[o] = new
            if changes:
                cnv.itemconfigure(item, **changes)
        except tk.TclError:
            pass


def _recolor_tree_tags(tree: ttk.Treeview):
    try:
        tags = tree.tk.splitlist(tree.tk.call(tree, "tag", "names"))
    except tk.TclError:
        tags = ("done", "error", "working", "cancelled")
    for tag in tags:
        for o, table in (("foreground", _FG_MAP), ("background", _BG_MAP)):
            try:
                new = _new_color(str(tree.tag_configure(tag, o) or ""), table, False)
                if new:
                    tree.tag_configure(tag, **{o: new})
            except tk.TclError:
                pass


def _walk(w: tk.Misc):
    if isinstance(w, ttk.Treeview):
        _recolor_tree_tags(w)
    elif not isinstance(w, ttk.Widget):
        _recolor_widget(w)
        if isinstance(w, tk.Canvas):
            _recolor_canvas_items(w)
    if isinstance(w, ui_common.FlatButton):
        w._paint(False)
    elif isinstance(w, ui_common.Segmented):
        w._paint()
    hook = getattr(w, "on_theme_change", None)
    if callable(hook):
        try:
            hook()
        except Exception:
            log.exception("on_theme_change")
    for child in w.winfo_children():
        _walk(child)


def refresh_window(win: tk.Misc):
    """Prebojava jedan prozor (i sve u njemu) po trenutnoj temi i podešava naslovnu traku."""
    _walk(win)
    if isinstance(win, (tk.Tk, tk.Toplevel)):
        set_dark_titlebar(win, is_dark())


# ---------------------------------------------------------------- ttk stilovi

_BASE_STYLES = (".", "Treeview", "Heading", "TEntry", "TCombobox", "TSpinbox", "TCheckbutton", "TRadiobutton",
                "TButton", "TNotebook", "TNotebook.Tab", "TProgressbar", "TScrollbar")
_LIGHT_FALLBACK = {"fieldbackground": "#ffffff", "insertcolor": "#000000", "arrowcolor": "#000000",
                   "foreground": "black", "background": "#dcdad5", "bordercolor": "#9e9a91",
                   "lightcolor": "#eeebe7", "darkcolor": "#cfcdc8", "troughcolor": "#bab5ab",
                   "indicatorbackground": "#ffffff", "indicatorforeground": "#000000"}


def _dark_base(c: dict) -> dict[str, tuple[dict, dict]]:
    return {
        ".": ({"background": c["bg"], "foreground": c["text"], "bordercolor": c["border"], "lightcolor": c["card"],
               "darkcolor": c["bg"], "troughcolor": c["trough"], "selectbackground": c["accent"],
               "selectforeground": c["on_accent"], "fieldbackground": c["card"], "insertcolor": c["text"],
               "arrowcolor": c["muted"]},
              {"foreground": [("disabled", c["disabled_fg"])],
               "background": [("disabled", c["bg"]), ("active", c["heading_active"])],
               "selectbackground": [("!focus", c["accent_soft"])], "selectforeground": [("!focus", c["text"])]}),
        "Treeview": ({"background": c["card"], "fieldbackground": c["card"], "foreground": c["text"]},
                     {"background": [("disabled", c["bg"]), ("selected", c["accent_soft"])],
                      "foreground": [("disabled", c["disabled_fg"]), ("selected", c["text"])],
                      "bordercolor": [("focus", c["accent"])]}),
        "Heading": ({"background": c["heading"], "foreground": c["muted"]},
                    {"background": [("active", c["heading_active"])]}),
        "TEntry": ({"fieldbackground": c["card"], "foreground": c["text"]},
                   {"lightcolor": [("focus", c["accent"])], "bordercolor": [("focus", c["accent"])],
                    "background": [("readonly", c["bg"])]}),
        "TCombobox": ({"fieldbackground": c["card"], "foreground": c["text"], "background": c["heading"]},
                      {"foreground": [("readonly", "focus", c["on_accent"])],
                       "fieldbackground": [("readonly", "focus", c["accent"]), ("readonly", c["heading"])],
                       "background": [("active", c["heading_active"]), ("pressed", c["heading_active"])],
                       "bordercolor": [("focus", c["accent"])], "arrowcolor": [("disabled", c["disabled_fg"])]}),
        "TSpinbox": ({"fieldbackground": c["card"], "foreground": c["text"], "background": c["heading"]}, {}),
        "TCheckbutton": ({"indicatorbackground": c["card"], "indicatorforeground": c["text"]},
                         {"indicatorbackground": [("pressed", c["bg"]), ("disabled", c["bg"])]}),
        "TRadiobutton": ({"indicatorbackground": c["card"], "indicatorforeground": c["text"]},
                         {"indicatorbackground": [("pressed", c["bg"]), ("disabled", c["bg"])]}),
        "TButton": ({"background": c["heading"]},
                    {"background": [("disabled", c["bg"]), ("pressed", c["trough"]), ("active", c["heading_active"])],
                     "lightcolor": [("pressed", c["trough"])], "darkcolor": [("pressed", c["trough"])]}),
        "TNotebook": ({"background": c["bg"]}, {}),
        "TNotebook.Tab": ({"background": c["heading"]},
                          {"background": [("selected", c["card"]), (c["heading"],)],
                           "lightcolor": [("selected", c["card"]), (c["heading"],)]}),
        "TProgressbar": ({"background": c["accent"]}, {}),
        "TScrollbar": ({"background": c["trough"], "troughcolor": c["card"]}, {}),
    }


def configure_styles(style: ttk.Style | None = None):
    """Boje ttk stilova po trenutnoj temi: K.* (glavni prozor i alati), Pv.* (pregled) i osnovni stilovi."""
    style = style or ttk.Style()
    c = C
    if _state["ttk_saved"] is None:  # osnovne (clam) vrednosti, za povratak na svetlu temu
        saved = {}
        for name in _BASE_STYLES:
            cfg = style.configure(name) or {}
            mp = {k: style.map(name, k) for k in ("background", "foreground", "fieldbackground", "selectbackground",
                                                  "selectforeground", "bordercolor", "lightcolor", "darkcolor",
                                                  "arrowcolor", "indicatorbackground")}
            saved[name] = (dict(cfg), {k: v for k, v in mp.items() if v})
        _state["ttk_saved"] = saved
    saved = _state["ttk_saved"]
    for name, (cfg, mp) in _dark_base(c).items():
        if is_dark():
            style.configure(name, **cfg)
            style.map(name, **mp)
        else:
            orig_cfg, orig_map = saved.get(name, ({}, {}))
            restore = {k: orig_cfg.get(k, _LIGHT_FALLBACK.get(k)) for k in cfg}
            style.configure(name, **{k: v for k, v in restore.items() if v is not None})
            style.map(name, **{k: orig_map.get(k, []) for k in mp})

    for prefix in ("K", "H"):  # H.* = prozor istorije
        style.configure(f"{prefix}.Treeview", background=c["card"], fieldbackground=c["card"], foreground=c["text"])
        style.map(f"{prefix}.Treeview", background=[("selected", c["accent_soft"])],
                  foreground=[("selected", c["text"])])
        style.configure(f"{prefix}.Treeview.Heading", background=c["heading"], foreground=c["muted"])
        style.map(f"{prefix}.Treeview.Heading", background=[("active", c["heading_active"])])
    for prefix in ("K", "Pv", "H"):
        style.configure(f"{prefix}.Horizontal.TProgressbar", troughcolor=c["trough"], background=c["accent"],
                        bordercolor=c["trough"], lightcolor=c["accent"], darkcolor=c["accent"])
        for orient in ("Vertical", "Horizontal"):
            style.configure(f"{prefix}.{orient}.TScrollbar", background=c["trough"], troughcolor=c["card"],
                            bordercolor=c["card"], arrowcolor=c["muted"], lightcolor=c["trough"],
                            darkcolor=c["trough"])
            style.map(f"{prefix}.{orient}.TScrollbar", background=[("active", c["heading_active"])])


def _option_defaults(root: tk.Misc):
    """Podrazumevane boje za tk widget-e koji se tek prave bez zadate boje (Entry, Listbox, Text, Menu…)."""
    c = C
    for cls in ("Entry", "Text", "Listbox", "Spinbox"):
        root.option_add(f"*{cls}.background", c["card"], "widgetDefault")
        root.option_add(f"*{cls}.foreground", c["text"], "widgetDefault")
        root.option_add(f"*{cls}.insertBackground", c["text"], "widgetDefault")
        root.option_add(f"*{cls}.selectBackground", c["accent"], "widgetDefault")
        root.option_add(f"*{cls}.selectForeground", c["on_accent"], "widgetDefault")
    root.option_add("*TCombobox*Listbox.background", c["card"], "widgetDefault")
    root.option_add("*TCombobox*Listbox.foreground", c["text"], "widgetDefault")
    root.option_add("*TCombobox*Listbox.selectBackground", c["accent"], "widgetDefault")
    root.option_add("*TCombobox*Listbox.selectForeground", c["on_accent"], "widgetDefault")
    root.option_add("*Menu.background", c["card"], "widgetDefault")
    root.option_add("*Menu.foreground", c["text"], "widgetDefault")
    root.option_add("*Menu.activeBackground", c["accent_soft"], "widgetDefault")
    root.option_add("*Menu.activeForeground", c["text"], "widgetDefault")


# ---------------------------------------------------------------- FlatButton / Segmented

def _flat_paint(self, hover):
    if not self.enabled:
        self.configure(bg=C["disabled_bg"] if self.primary else C["card"],
                       fg=C["disabled_on"] if self.primary else C["disabled_fg"])
    elif self.primary:
        self.configure(bg=C["accent_hover"] if hover else C["accent"], fg=C["on_accent"])
    else:
        self.configure(bg=C["accent_soft"] if hover else C["card"], fg=C["text"])
    ui_common.focus_ring(self, self.cget("bg") if self.primary else C["border"], None if self.primary else 1)


def _segmented_paint(self):
    self.configure(bg=C["border"])
    try:
        ui_common.focus_ring(self, self.master.cget("bg"))
    except tk.TclError:
        pass
    for key, lbl in self.labels.items():
        on = key == self.value
        lbl.configure(bg=C["accent"] if on else C["card"], fg=C["on_accent"] if on else C["text"],
                      font=(ui_common.FONT, 10, "bold" if on else "normal"))


def install_widget_patches():
    """FlatButton/Segmented u ui_common imaju upisano belo (#FFFFFF) i sive za onemogućeno; ovde čitaju
    ključeve palete. U svetloj temi crtaju potpuno isto kao pre. Ako ui_common jednom dobije ove ključeve
    (vidi integration/13-tema.md), ovo postaje nepotrebno."""
    if not getattr(ui_common.FlatButton, "THEMED", False):
        ui_common.FlatButton._paint = _flat_paint
    if not getattr(ui_common.Segmented, "THEMED", False):
        ui_common.Segmented._paint = _segmented_paint


# ---------------------------------------------------------------- glavna funkcija

def apply_theme(root: tk.Misc, mode: str = SISTEM) -> str:
    """Primeni temu ('sistem' | 'svetla' | 'tamna') na root i sve njegove prozore. Vraća efektivnu temu."""
    if mode not in MODES:
        mode = SISTEM
    root = root._root()
    first = _state["root"] is not root
    _state["root"], _state["mode"] = root, mode
    _set_effective(root, resolve(mode), force=True)
    if first:
        root.bind_class("Toplevel", "<Map>", _on_map, add="+")
    _restart_watch(root)
    return _state["effective"]


def _set_effective(root: tk.Misc, eff: str, force: bool = False):
    if eff == _state["effective"] and not force:
        return
    _state["effective"] = eff
    C.update(PALETTES[eff])
    install_widget_patches()
    try:
        configure_styles(ttk.Style(root))
        _option_defaults(root)
        refresh_window(root)  # Toplevel-i su deca root-a, pa ih _walk obiđe; naslovne trake ide posebno
        for w in _toplevels(root):
            set_dark_titlebar(w, is_dark())
    except tk.TclError:
        log.exception("Tema nije primenjena do kraja")
    for fn in list(_state["listeners"]):
        try:
            fn(eff)
        except Exception:
            log.exception("Slušalac teme")
    log.info("Tema: %s (%s)", eff, _state["mode"])


def _toplevels(w: tk.Misc):
    for child in w.winfo_children():
        if isinstance(child, tk.Toplevel):
            yield child
        yield from _toplevels(child)


def _on_map(event):
    w = event.widget
    if not isinstance(w, tk.Toplevel) or getattr(w, "_kf_theme", None) == _state["effective"]:
        return
    w._kf_theme = _state["effective"]
    try:
        configure_styles(ttk.Style(w))   # drugi prozori pri otvaranju ponovo postavljaju K.* stilove svojim (svetlim) bojama
        refresh_window(w)
    except tk.TclError:
        pass


def _restart_watch(root: tk.Misc):
    job = _state["watch"]
    if job is not None:
        try:
            root.after_cancel(job)
        except tk.TclError:
            pass
        _state["watch"] = None
    if _state["mode"] == SISTEM:
        _state["watch"] = root.after(WATCH_MS, lambda: _watch(root))


def _watch(root: tk.Misc):
    _state["watch"] = None
    if _state["mode"] != SISTEM or _state["root"] is not root:
        return
    try:
        _set_effective(root, current_system_theme())
        _state["watch"] = root.after(WATCH_MS, lambda: _watch(root))
    except tk.TclError:  # prozor je zatvoren
        pass


def mode_options() -> list[tuple[str, str]]:
    return [(SISTEM, t("Kao sistem")), (SVETLA, t("Svetla")), (TAMNA, t("Tamna"))]


def theme_chooser(master: tk.Misc, on_change=None) -> ui_common.Segmented:
    """Izbor teme za prozor podešavanja: odmah primenjuje i pamti izbor."""
    def change(mode):
        apply_theme(master, mode)
        save_mode(mode)
        if on_change:
            on_change(mode)

    return ui_common.Segmented(master, mode_options(), current_mode(), change)
