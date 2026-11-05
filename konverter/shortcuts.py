"""Prečice na tastaturi za glavni prozor.

    import shortcuts
    shortcuts.bind_shortcuts(root, {"add_files": app._pick_files, "convert": app._start_or_cancel, …})

Prepoznaju se i po virtuelnom kodu tastera, pa rade i na ćiriličnom rasporedu
tastature i sa uključenim Caps Lock-om. Dok se kuca u polje za unos, rade samo
prečice koje ne smetaju kucanju (F1).
"""

from __future__ import annotations

import sys
import tkinter as tk
from dataclasses import dataclass

import ui_common
from i18n import t
from ui_common import C, FlatButton, px

SHIFT, CONTROL = 0x0001, 0x0004
ALT = 0x20000 if sys.platform == "win32" else 0x0008

# Polja u kojima Ctrl+A, Delete, razmak, Ctrl+H (brisanje unazad u Tk), Ctrl+O/T (Tk Text)… pripadaju kucanju
INPUT_CLASSES = {"Entry", "Text", "Spinbox", "TEntry", "TCombobox", "TSpinbox"}
# Kontrole kojima razmak i Enter pripadaju (kvačica, radio-dugme, dugme, izbor)
CONTROL_CLASSES = {"Checkbutton", "Radiobutton", "Button", "TCheckbutton", "TRadiobutton", "TButton"}


@dataclass(frozen=True)
class Shortcut:
    action: str
    keys: str                 # kako se prikazuje
    label: str                # srpski tekst; prevodi se tek pri prikazu
    group: str
    keysyms: tuple[str, ...]
    vks: tuple[int, ...] = ()
    ctrl: bool = False
    shift: bool = False
    in_input: bool = False    # radi i dok je fokus u polju za unos
    display: bool = False     # samo u spisku (F1): taster obrađuje lista fajlova


G_FILES, G_CONVERT, G_TARGET, G_WINDOWS = "Fajlovi", "Konverzija", "Cilj za PDF", "Prozori"

SHORTCUTS: list[Shortcut] = [
    Shortcut("add_files", "Ctrl+O", "Dodaj fajlove", G_FILES, ("o",), (0x4F,), ctrl=True),
    Shortcut("add_folder", "Ctrl+Shift+O", "Dodaj fasciklu", G_FILES, ("o",), (0x4F,), ctrl=True, shift=True),
    Shortcut("remove", "Delete", "Ukloni izabrane", G_FILES, ("delete",), (0x2E,)),
    Shortcut("select_all", "Ctrl+A", "Izaberi sve", G_FILES, ("a",), (0x41,), ctrl=True),
    Shortcut("preview", "Razmak", "Pregled izabranog fajla", G_FILES, ("space",), (0x20,)),
    Shortcut("convert", "Ctrl+Enter", "Konvertuj", G_CONVERT, ("return", "kp_enter"), (0x0D,), ctrl=True),
    Shortcut("cancel", "Esc", "Otkaži konverziju", G_CONVERT, ("escape",), (0x1B,)),  # i18n: ne
    Shortcut("target_word", "Ctrl+1", "Word", G_TARGET, ("1", "kp_1", "kp_end"), (0x31, 0x61), ctrl=True),
    Shortcut("target_ppt", "Ctrl+2", "PowerPoint", G_TARGET, ("2", "kp_2", "kp_down"), (0x32, 0x62), ctrl=True),
    Shortcut("target_excel", "Ctrl+3", "Excel", G_TARGET, ("3", "kp_3", "kp_next"), (0x33, 0x63), ctrl=True),
    Shortcut("target_images", "Ctrl+4", "Slike", G_TARGET, ("4", "kp_4", "kp_left"), (0x34, 0x64), ctrl=True),
    Shortcut("history", "Ctrl+H", "Istorija", G_WINDOWS, ("h",), (0x48,), ctrl=True),
    Shortcut("tools", "Ctrl+T", "PDF alati", G_WINDOWS, ("t",), (0x54,), ctrl=True),
    Shortcut("settings", "Ctrl+,", "Podešavanja", G_WINDOWS, ("comma",), (0xBC,), ctrl=True),  # i18n: ne
    Shortcut("help", "F1", "Spisak prečica", G_WINDOWS, ("f1",), (0x70,), in_input=True),  # i18n: ne
    Shortcut("open_file", "Enter", "Otvori izabrani fajl", G_FILES, (), display=True),
    Shortcut("edit_pages", "F2", "Izaberi strane", G_FILES, (), display=True),
    Shortcut("row_menu", "Shift+F10", "Meni za izabrani red", G_FILES, (), display=True),
]


def _is_input(widget) -> bool:
    try:
        return widget.winfo_class() in INPUT_CLASSES
    except (tk.TclError, AttributeError):
        return False


def _is_control(widget) -> bool:
    try:
        return widget.winfo_class() in CONTROL_CLASSES or isinstance(widget, (FlatButton, ui_common.Segmented))
    except (tk.TclError, AttributeError):
        return False


def match(event) -> Shortcut | None:
    """Prečica koja odgovara događaju KeyPress (bez obzira na to ima li akciju)."""
    state = int(getattr(event, "state", 0) or 0)
    if state & ALT:  # i AltGr (Ctrl+Alt) — tako se kucaju slova na nekim rasporedima
        return None
    ctrl, shift = bool(state & CONTROL), bool(state & SHIFT)
    keysym = str(getattr(event, "keysym", "") or "").lower()
    keycode = getattr(event, "keycode", None)
    for sc in SHORTCUTS:
        if sc.display or sc.ctrl != ctrl or sc.shift != shift:
            continue
        if keysym in sc.keysyms or (sys.platform == "win32" and keycode in sc.vks):
            return sc
    return None


def bind_shortcuts(root: tk.Misc, actions: dict) -> str:
    """Veže prečice na prozor `root` (važe samo u njemu, ne u drugim prozorima).

    actions: {akcija: funkcija bez argumenata}; nepoznate i izostavljene akcije se preskaču.
    Ako "help" nije zadat, F1 otvara show_shortcuts(root). Vraća id veze (za unbind_shortcuts)."""
    actions = dict(actions)
    actions.setdefault("help", lambda: show_shortcuts(root, available=set(actions)))

    def on_key(event):
        sc = match(event)
        if sc is None or sc.action not in actions:
            return None
        if _is_input(event.widget) and not sc.in_input:
            return None
        if "space" in sc.keysyms and not sc.ctrl and _is_control(event.widget):
            return None   # razmak na kvačici ili dugmetu radi samo njih (ne otvara i pregled)
        actions[sc.action]()
        return "break"

    return root.bind("<KeyPress>", on_key, add="+")


def unbind_shortcuts(root: tk.Misc, funcid: str):
    """Uklanja samo našu vezu, ostale <KeyPress> veze na root-u ostaju."""
    script = root.bind("<KeyPress>") or ""
    keep = "\n".join(line for line in script.split("\n") if funcid not in line)
    root.bind("<KeyPress>", keep)
    try:
        root.deletecommand(funcid)
    except tk.TclError:
        pass


# ---------------------------------------------------------------- prozor sa spiskom prečica

def show_shortcuts(parent: tk.Misc, available: set[str] | None = None) -> tk.Toplevel:
    """Prozor sa spiskom prečica (F1). Ako je već otvoren, samo ga izvlači napred."""
    old = getattr(parent, "_kf_shortcuts_win", None)
    if old is not None:
        try:
            if old.winfo_exists():
                old.deiconify()
                old.lift()
                old.focus_force()
                return old
        except tk.TclError:
            pass

    top = tk.Toplevel(parent)
    parent._kf_shortcuts_win = top
    top.title(t("Prečice na tastaturi"))
    top.configure(bg=C["bg"])
    top.resizable(False, False)
    try:
        top.transient(parent.winfo_toplevel())
    except tk.TclError:
        pass

    wrap = tk.Frame(top, bg=C["bg"], padx=px(22), pady=px(18))
    wrap.pack(fill="both", expand=True)
    tk.Label(wrap, text=t("Prečice na tastaturi"), font=(ui_common.FONT_TITLE, 14), bg=C["bg"],
             fg=C["text"]).pack(anchor="w")
    tk.Label(wrap, text=t("Dok kucaš u polje za unos, radi samo F1."), font=(ui_common.FONT, 9),
             bg=C["bg"], fg=C["muted"]).pack(anchor="w", pady=(px(2), px(10)))

    card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"],
                    padx=px(16), pady=px(10))
    card.pack(fill="both", expand=True)
    shown = [s for s in SHORTCUTS if available is None or s.action in available or s.display]
    groups = list(dict.fromkeys(s.group for s in shown))
    cols = []  # dve kolone: prva polovina grupa levo, ostatak desno
    for i in range(2 if len(groups) > 2 else 1):
        col = tk.Frame(card, bg=C["card"])
        col.pack(side="left", anchor="n", padx=(px(28) if i else 0, 0))
        cols.append(col)
    half = (len(groups) + 1) // 2
    rows = {id(c): 0 for c in cols}
    group = None
    for sc in shown:
        col = cols[min(groups.index(sc.group) // max(half, 1), len(cols) - 1)]
        row = rows[id(col)]
        if sc.group != group:
            group = sc.group
            tk.Label(col, text=t(group).upper(), font=(ui_common.FONT, 8, "bold"), bg=C["card"],
                     fg=C["muted"]).grid(row=row, column=0, columnspan=2, sticky="w",
                                         pady=(px(10) if row else 0, px(4)))
            row += 1
        rows[id(col)] = row + 1
        keys = tk.Frame(col, bg=C["card"])
        keys.grid(row=row, column=0, sticky="w", pady=px(2))
        for i, part in enumerate(_key_parts(sc.keys)):
            if i:
                tk.Label(keys, text="+", font=(ui_common.FONT, 9), bg=C["card"], fg=C["muted"]).pack(side="left")
            tk.Label(keys, text=part, font=(ui_common.FONT, 9, "bold"), bg=C.get("heading", "#F0F2F7"), fg=C["text"],
                     padx=px(7), pady=px(1), highlightthickness=1,
                     highlightbackground=C["border"]).pack(side="left", padx=px(2))
        text = t(sc.label)
        if sc.group == G_TARGET:
            text = t("PDF u: {cilj}", cilj=text)
        tk.Label(col, text=text, font=(ui_common.FONT, 10), bg=C["card"], fg=C["text"],
                 anchor="w").grid(row=row, column=1, sticky="w", padx=(px(18), 0), pady=px(2))

    btns = tk.Frame(wrap, bg=C["bg"])
    btns.pack(fill="x", pady=(px(14), 0))
    FlatButton(btns, t("Zatvori"), top.destroy, primary=True).pack(side="right")

    top.bind("<Escape>", lambda e: top.destroy())
    top.bind("<F1>", lambda e: top.destroy())
    _center_on(top, parent)
    top.focus_force()
    return top


def _key_parts(keys: str) -> list[str]:
    parts = keys.split("+") if keys != "Ctrl+," else ["Ctrl", ","]
    return [t(p) if p == "Razmak" else p for p in parts]


def _center_on(top: tk.Toplevel, parent: tk.Misc):
    top.update_idletasks()
    w, h = top.winfo_reqwidth(), top.winfo_reqheight()
    try:
        p = parent.winfo_toplevel()
        if p.winfo_viewable():
            x = p.winfo_rootx() + (p.winfo_width() - w) // 2
            y = p.winfo_rooty() + (p.winfo_height() - h) // 3
        else:
            raise tk.TclError
    except tk.TclError:
        x, y = (top.winfo_screenwidth() - w) // 2, (top.winfo_screenheight() - h) // 3
    top.geometry(f"+{max(0, x)}+{max(0, y)}")
