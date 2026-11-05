"""Prozor „PDF alati“: Spoji, Podeli, Strane i Smanji veličinu.

Nove kartice (vodeni žig, brojevi strana, zaštita…) dodaju se bez menjanja ovog fajla:

    import tools_window
    tools_window.register_tool("zig", t("Vodeni žig"), ZigFrame, icon="\\uE7C3")   # pre otvaranja
    win.add_tool("zig", t("Vodeni žig"), ZigFrame)                                 # ili na otvorenom prozoru

factory(parent, win) vraća tk.Frame. Preko `win` kartica dobija: run() za posao u
pozadini sa trakom napretka, busy(), set_status(), ask_pdfs(), ask_save(),
enable_drop(), setting()/set_setting() i reveal(). Ako frame ima metode
add_files(paths) i can_close(), prozor ih poziva. Za isti izgled kao ugrađene
kartice koristi heading(), DropZone, file_tree(), option_row() i bold_label().
"""

from __future__ import annotations

import base64
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pdf_tools as pt  # noqa: E402
import ui_common as ui  # noqa: E402
from applog import log  # noqa: E402
from i18n import t  # noqa: E402
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings  # noqa: E402

ToolFactory = Callable[[tk.Misc, "ToolsWindow"], tk.Frame]
_EXTRA_TOOLS: list[tuple[str, str, ToolFactory, str | None]] = []
_instance: ToolsWindow | None = None


def register_tool(key: str, name: str, factory: ToolFactory, icon: str | None = None):
    """Kartica koju će dobiti svaki prozor otvoren posle ovog poziva (redom posle ugrađenih)."""
    if all(k != key for k, *_ in _EXTRA_TOOLS):
        _EXTRA_TOOLS.append((key, name, factory, icon))


def open_tools(master: tk.Misc, files=None, tool: str | None = None) -> ToolsWindow:
    """Otvara prozor (ili vraća već otvoren) i prosleđuje mu fajlove."""
    global _instance
    if _instance is None or not _instance.winfo_exists():
        _instance = ToolsWindow(master)
    else:
        _instance.deiconify()
        _instance.lift()
        _instance.focus_force()
    if files:
        files = [Path(f) for f in files]
        _instance.add_files(files, tool or ("merge" if len(files) > 1 else "pages"))
    elif tool:
        _instance.show(tool)
    return _instance


def _init_dnd(widget: tk.Misc) -> bool:
    try:
        from tkinterdnd2 import TkinterDnD
        try:
            widget.tk.call("package", "present", "tkdnd")
        except tk.TclError:
            TkinterDnD._require(widget._root())
        return True
    except Exception:
        return False


def _pdfs_in(paths) -> list[Path]:
    out = []
    for p in map(Path, paths):
        cands = sorted(p.rglob("*.pdf"), key=lambda x: str(x).lower()) if p.is_dir() else [p]
        out += [c for c in cands if c.suffix.lower() == ".pdf" and c.is_file()]
    return out


def _styles():
    style = ttk.Style()
    if style.theme_use() != "clam":
        style.theme_use("clam")
    style.configure("K.Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                    rowheight=px(28), font=(ui.FONT, 10), borderwidth=0)
    style.configure("K.Treeview.Heading", background="#F0F2F7", foreground=C["muted"],
                    font=(ui.FONT, 8, "bold"), relief="flat", padding=(px(8), px(5)))
    style.map("K.Treeview", background=[("selected", C["accent_soft"])], foreground=[("selected", C["text"])])
    style.map("K.Treeview.Heading", background=[("active", "#E6E9F1")])
    style.layout("K.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    style.configure("K.Horizontal.TProgressbar", troughcolor="#E3E7F0", background=C["accent"],
                    bordercolor="#E3E7F0", lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(6))
    style.configure("K.Vertical.TScrollbar", background="#E3E7F0", troughcolor=C["card"], bordercolor=C["card"],
                    arrowcolor=C["muted"], lightcolor="#E3E7F0", darkcolor="#E3E7F0")


# ====================================================================== posao u pozadini

class Job:
    """Ono što posao dobija u pozadinskom thread-u."""

    def __init__(self, win: ToolsWindow):
        self._win = win

    @property
    def cancelled(self) -> bool:
        return self._win._cancel.is_set()

    def progress(self, done: int, total: int, text: str | None = None):
        if self.cancelled:
            raise pt.Cancelled()
        self._win._events.put(("progress", done, total, text))

    def ui(self, fn: Callable, *args):
        """Izvrši fn(*args) u glavnom thread-u (za ažuriranje prikaza)."""
        self._win._events.put(("call", fn, args))


# ====================================================================== prozor

class ToolsWindow(tk.Toplevel):
    def __init__(self, master: tk.Misc):
        super().__init__(master)
        self.title(t("PDF alati"))
        self.configure(bg=C["bg"])
        w, h = min(px(900), int(self.winfo_screenwidth() * 0.9)), min(px(640), int(self.winfo_screenheight() * 0.85))
        self.geometry(f"{w}x{h}+{(self.winfo_screenwidth() - w) // 2 + px(30)}"
                      f"+{max(0, (self.winfo_screenheight() - h) // 2)}")
        self.minsize(px(840), px(600))   # najveća kartica (Zaštita, Strane) staje cela
        _styles()
        self.dnd = _init_dnd(self)
        self._events: queue.Queue = queue.Queue()
        self._cancel = threading.Event()
        self._worker: threading.Thread | None = None
        self._tools: dict[str, dict] = {}
        self.current: str | None = None

        self._build()
        self.add_tool("merge", t("Spoji"), MergeTool, "")
        self.add_tool("split", t("Podeli"), SplitTool, "")
        self.add_tool("pages", t("Strane"), PagesTool, "")
        self.add_tool("compress", t("Smanji veličinu"), CompressTool, "")
        # Mesto za kartice iz drugih modula (#16: vodeni žig, brojevi strana, zaštita)
        for key, name, factory, icon in _EXTRA_TOOLS:
            self.add_tool(key, name, factory, icon)
        last = self.setting("alati_tool", "merge")
        self.show(last if last in self._tools else "merge")
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<Escape>", lambda e: self._on_close() if not isinstance(e.widget, ttk.Combobox) else None)
        self.after(60, self._poll)

    # ------------------------------------------------------------ izgled

    def _build(self):
        self.side = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"], width=px(190))
        self.side.pack(side="left", fill="y")
        self.side.pack_propagate(False)
        tk.Label(self.side, text=t("PDF alati"), font=(ui.FONT_TITLE, 14), bg=C["card"], fg=C["text"],
                 anchor="w").pack(fill="x", padx=px(18), pady=(px(18), px(12)))
        self.menu = tk.Frame(self.side, bg=C["card"])
        self.menu.pack(fill="x")

        right = tk.Frame(self, bg=C["bg"], padx=px(22), pady=px(16))
        right.pack(side="left", fill="both", expand=True)
        # Dno (status, napredak) se pakuje pre kartice: na malom prozoru skuplja se kartica
        bottom = tk.Frame(right, bg=C["bg"])
        bottom.pack(side="bottom", fill="x", pady=(px(12), 0))
        self.body = tk.Frame(right, bg=C["bg"])
        self.body.pack(fill="both", expand=True)
        left = tk.Frame(bottom, bg=C["bg"])
        left.pack(side="left", fill="x", expand=True)
        self.status = tk.Label(left, text=t("Spremno."), font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"],
                               anchor="w", justify="left")
        self.status.pack(fill="x")
        self.status.bind("<Configure>", lambda e: self.status.configure(wraplength=max(50, e.width)))
        self.progress = ttk.Progressbar(left, style="K.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", pady=(px(6), 0), padx=(0, px(16)))
        self.btn_cancel = FlatButton(bottom, t("Otkaži"), self.cancel)
        self._reveal_target: Path | None = None
        self.btn_reveal = FlatButton(bottom, t("Prikaži u fascikli"), lambda: self.reveal(self._reveal_target))

    def add_tool(self, key: str, name: str, factory: ToolFactory, icon: str | None = None):
        """Dodaje karticu u levi meni. Frame se pravi tek kad se kartica prvi put otvori."""
        if key in self._tools:
            return
        row = tk.Frame(self.menu, bg=C["card"], cursor="hand2")
        row.pack(fill="x")
        bar = tk.Frame(row, bg=C["card"], width=px(4))
        bar.pack(side="left", fill="y")
        glyph = None
        if icon and ui.ICON_FONT:
            glyph = tk.Label(row, text=icon, font=(ui.ICON_FONT, 12), bg=C["card"], fg=C["muted"], width=2)
            glyph.pack(side="left", padx=(px(12), 0))
        lbl = tk.Label(row, text=name, font=(ui.FONT, 10), bg=C["card"], fg=C["text"], anchor="w",
                       padx=px(8 if glyph else 14), pady=px(9))
        lbl.pack(side="left", fill="x", expand=True)
        for w in filter(None, (row, glyph, lbl)):
            w.bind("<Button-1>", lambda e, k=key: self.show(k))
            w.bind("<Enter>", lambda e, k=key: self._paint_menu(k, True))
            w.bind("<Leave>", lambda e, k=key: self._paint_menu(k, False))
        self._tools[key] = {"name": name, "factory": factory, "frame": None, "row": row, "bar": bar,
                            "glyph": glyph, "label": lbl}

    def _paint_menu(self, key: str, hover: bool = False):
        d = self._tools[key]
        on = key == self.current
        bg = C["accent_soft"] if on or hover else C["card"]
        for w in filter(None, (d["row"], d["glyph"], d["label"])):
            w.configure(bg=bg)
        d["bar"].configure(bg=C["accent"] if on else bg)
        d["label"].configure(fg=C["accent"] if on else C["text"], font=(ui.FONT, 10, "bold" if on else "normal"))
        if d["glyph"]:
            d["glyph"].configure(fg=C["accent"] if on else C["muted"])

    def show(self, key: str):
        if key not in self._tools:
            return
        d = self._tools[key]
        if d["frame"] is None:
            d["frame"] = d["factory"](self.body, self)
        for k, other in self._tools.items():
            if other["frame"] is not None and k != key:
                other["frame"].pack_forget()
        d["frame"].pack(fill="both", expand=True)
        prev, self.current = self.current, key
        for k in {prev, key} - {None}:
            self._paint_menu(k)
        if prev != key and not self.busy():  # poruka prethodne kartice ovde ne znači ništa
            self.progress.configure(value=0)
            self.set_status(t("Spremno."))
        self.set_setting("alati_tool", key)

    def frame(self, key: str) -> tk.Frame | None:
        """Frame kartice (pravi ga ako još ne postoji)."""
        if key not in self._tools:
            return None
        if self._tools[key]["frame"] is None:
            self._tools[key]["frame"] = self._tools[key]["factory"](self.body, self)
        return self._tools[key]["frame"]

    def add_files(self, paths, tool: str):
        self.show(tool)
        fr = self.frame(tool)
        if hasattr(fr, "add_files"):
            fr.add_files(_pdfs_in(paths))

    # ------------------------------------------------------------ usluge za kartice

    def busy(self) -> bool:
        return self._worker is not None and self._worker.is_alive()

    def set_status(self, text: str, kind: str = "muted", reveal: Path | None = None):
        self.status.configure(text=text, fg={"ok": C["ok"], "err": C["err"]}.get(kind, C["muted"]))
        self._reveal_target = reveal
        if reveal is not None and not self.busy():
            self.btn_reveal.pack(side="right")
        else:
            self.btn_reveal.pack_forget()

    def run(self, work: Callable[[Job], object], on_done: Callable[[object], None] | None = None,
            label: str | None = None, on_error: Callable[[Exception], None] | None = None) -> bool:
        """Pokreće work(job) u pozadini. on_done(rezultat) / on_error(greška) idu u glavnom thread-u."""
        if self.busy():
            self.bell()
            return False
        self._cancel.clear()
        self.progress.configure(value=0, maximum=1)
        self.set_status(label or t("Radim…"))
        self.btn_cancel.pack(side="right")

        def target():
            try:
                result = work(Job(self))
                self._events.put(("done", on_done, result))
            except pt.Cancelled as e:
                self._events.put(("cancelled", on_error, e))
            except Exception as e:
                if not isinstance(e, pt.ToolError):
                    log.exception("PDF alat nije uspeo")
                self._events.put(("error", on_error, e))

        self._worker = threading.Thread(target=target, daemon=True)
        self._worker.start()
        return True

    def cancel(self):
        if self.busy():
            self._cancel.set()
            self.status.configure(text=t("Otkazujem…"))

    def _poll(self):
        try:
            while True:
                ev = self._events.get_nowait()
                kind = ev[0]
                if kind == "progress":
                    _, done, total, text = ev
                    self.progress.configure(maximum=max(total, 1), value=done)
                    if text:
                        self.status.configure(text=text, fg=C["muted"])
                elif kind == "call":
                    ev[1](*ev[2])
                else:
                    self._worker = None
                    self.btn_cancel.pack_forget()
                    cb, payload = ev[1], ev[2]
                    if kind == "done":
                        self.progress.configure(value=float(self.progress["maximum"]))
                    elif kind == "cancelled":
                        self.progress.configure(value=0)
                        self.set_status(t("Otkazano."))
                    else:
                        self.progress.configure(value=0)
                        self.set_status(str(payload) or payload.__class__.__name__, "err")
                    if cb:
                        try:
                            cb(payload)
                        except Exception as e:
                            log.exception("Greška u obradi rezultata")
                            self.set_status(str(e), "err")
        except queue.Empty:
            pass
        except tk.TclError:
            return  # prozor je zatvoren usred obrade
        self.after(60, self._poll)

    def ask_pdfs(self, multiple: bool = True, title: str | None = None) -> list[Path]:
        kw = {"parent": self, "title": title or t("Izaberi PDF"), "filetypes": [("PDF", "*.pdf")]}
        if multiple:
            return [Path(f) for f in filedialog.askopenfilenames(**kw)]
        f = filedialog.askopenfilename(**kw)
        return [Path(f)] if f else []

    def ask_save(self, initial: Path, title: str | None = None) -> Path | None:
        f = filedialog.asksaveasfilename(parent=self, title=title or t("Sačuvaj kao"), defaultextension=".pdf",
                                         initialdir=str(initial.parent), initialfile=initial.name,
                                         filetypes=[("PDF", "*.pdf")])
        return Path(f) if f else None

    def enable_drop(self, widget: tk.Misc, on_files: Callable[[list[Path]], None],
                    on_hover: Callable[[bool], None] | None = None):
        """Prevlačenje PDF-ova (i fascikli) na widget, ako tkinterdnd2 radi."""
        if not self.dnd:
            return
        try:
            from tkinterdnd2 import DND_FILES

            def drop(e):
                on_hover and on_hover(False)
                if not self.busy():
                    on_files(_pdfs_in(widget.tk.splitlist(e.data)))
                return e.action

            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", drop)
            if on_hover:
                widget.dnd_bind("<<DropEnter>>", lambda e: (on_hover(True), e.action)[1])
                widget.dnd_bind("<<DropLeave>>", lambda e: (on_hover(False), e.action)[1])
        except Exception:
            log.exception("Prevlačenje nije dostupno")

    def setting(self, key: str, default=None):
        return load_settings().get(key, default)

    def set_setting(self, key: str, value):
        s = load_settings()  # čitamo ceo fajl da ne pregazimo podešavanja glavnog prozora
        if s.get(key) != value:
            s[key] = value
            save_settings(s)

    def reveal(self, path: Path | None):
        if not path:
            return
        if path.is_file():
            subprocess.Popen(["explorer", "/select,", str(path)])
        elif path.is_dir():
            os.startfile(path)

    def _on_close(self):
        global _instance
        if self.busy():
            if not messagebox.askyesno(t("Posao u toku"), t("Posao još traje. Da ga prekinem i zatvorim?"),
                                       parent=self):
                return
            self._cancel.set()
        for d in self._tools.values():
            fr = d["frame"]
            if fr is not None and hasattr(fr, "can_close") and not fr.can_close():
                return
        _instance = None
        self.destroy()


# ====================================================================== zajednički delovi

class DropZone(tk.Canvas):
    def __init__(self, master, win: ToolsWindow, text: str, on_files: Callable[[list[Path]], None],
                 multiple: bool = True, height: int = 84):
        super().__init__(master, height=px(height), bg=C["bg"], highlightthickness=0, cursor="hand2")
        self.text = text
        self.on_theme_change = lambda: self._draw(False)   # theme.refresh_window: podloga i okvir po novoj temi
        self.bind("<Configure>", lambda e: self._draw(False))
        self.bind("<Button-1>", lambda e: win.busy() or on_files(win.ask_pdfs(multiple)))
        win.enable_drop(self, on_files, self._draw)

    def _draw(self, active: bool):
        self.delete("all")
        self.configure(bg=C["bg"])
        w, h, b, r = self.winfo_width(), self.winfo_height(), px(2), px(12)
        pts = [b + r, b, w - b - r, b, w - b, b, w - b, b + r, w - b, h - b - r, w - b, h - b, w - b - r, h - b,
               b + r, h - b, b, h - b, b, h - b - r, b, b + r, b, b]
        self.create_polygon(pts, smooth=True, fill=C["accent_soft"] if active else C["card"],
                            outline=C["accent"] if active else C.get("dash", "#B8C2D8"), dash=(6, 4), width=b)
        self.create_text(w / 2, h / 2 - px(9), text=self.text, font=(ui.FONT, 10, "bold"), fill=C["text"])
        self.create_text(w / 2, h / 2 + px(13), text=t("ili klikni da izabereš"), font=(ui.FONT, 9),
                         fill=C["muted"])


def heading(parent, title: str, sub: str):
    tk.Label(parent, text=title, font=(ui.FONT_TITLE, 16), bg=C["bg"], fg=C["text"], anchor="w").pack(fill="x")
    lbl = tk.Label(parent, text=sub, font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"], anchor="w", justify="left")
    lbl.pack(fill="x", pady=(px(2), px(12)))
    lbl.bind("<Configure>", lambda e: lbl.configure(wraplength=max(50, e.width)))


def file_tree(parent, win: ToolsWindow, columns: list[tuple[str, str, int, bool]], on_files):
    """Kartica sa ttk.Treeview listom fajlova; columns = (ključ, naslov, širina, rasteže se)."""
    card = tk.Frame(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
    tree = ttk.Treeview(card, columns=[c[0] for c in columns], show="headings", style="K.Treeview",
                        selectmode="extended", height=4)
    for key, title, width, stretch in columns:
        tree.heading(key, text=title, anchor="w")
        tree.column(key, width=px(width), anchor="w", stretch=stretch, minwidth=px(50))
    tree.tag_configure("error", foreground=C["err"])
    tree.tag_configure("done", foreground=C["ok"])
    sb = ttk.Scrollbar(card, orient="vertical", command=tree.yview, style="K.Vertical.TScrollbar")
    tree.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")   # pre liste: na uskom prozoru klizač ne sme da nestane
    tree.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
    win.enable_drop(tree, on_files)
    return card, tree


def option_row(parent, bg=None) -> tk.Frame:
    f = tk.Frame(parent, bg=bg or C["bg"])
    f.pack(fill="x", pady=(px(10), 0))
    return f


def bold_label(parent, text):
    return tk.Label(parent, text=text, font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"])


# ====================================================================== Spoji

class MergeTool(tk.Frame):
    def __init__(self, parent, win: ToolsWindow):
        super().__init__(parent, bg=C["bg"])
        self.win = win
        self.files: dict[str, Path] = {}  # iid -> putanja
        heading(self, t("Spoji PDF-ove"), t("Fajlovi se spajaju redom iz liste. Redosled menjaš prevlačenjem "
                                             "redova ili dugmadima."))
        DropZone(self, win, t("Prevuci PDF-ove ovde"), self.add_files, height=72).pack(fill="x")
        card, self.tree = file_tree(self, win, [("file", t("FAJL"), 240, True), ("pages", t("STRANA"), 70, False),
                                                 ("folder", t("FASCIKLA"), 160, True)], self.add_files)
        card.pack(fill="both", expand=True, pady=(px(12), 0))
        self.tree.bind("<Delete>", lambda e: self._remove())
        self.tree.bind("<ButtonPress-1>", self._drag_start, add="+")
        self.tree.bind("<B1-Motion>", self._drag_move, add="+")
        self._drag_iid: str | None = None

        bar = option_row(self)
        self.bookmarks = tk.BooleanVar(value=win.setting("alati_merge_bookmarks", True))
        tk.Checkbutton(bar, text=t("Obeleživač za svaki fajl"), variable=self.bookmarks, font=(ui.FONT, 10),
                       bg=C["bg"], fg=C["text"], activebackground=C["bg"], selectcolor=C["card"], cursor="hand2",
                       command=lambda: win.set_setting("alati_merge_bookmarks", self.bookmarks.get())
                       ).pack(side="left")
        self.btn_go = FlatButton(bar, t("Spoji i sačuvaj…"), self._go, primary=True)
        self.btn_go.pack(side="right")
        for text, cmd in ((t("Ukloni"), self._remove), (t("Dole"), lambda: self._move(1)),
                          (t("Gore"), lambda: self._move(-1))):
            FlatButton(bar, text, cmd).pack(side="right", padx=(0, px(8)))
        self._refresh()

    def add_files(self, paths: list[Path]):
        known = set(self.files.values())
        for p in paths:
            p = p.resolve()
            if p in known:
                continue
            try:
                pages, tag = str(pt.page_count(p)), ()
            except pt.ToolError as e:
                pages, tag = "—", ("error",)
                self.win.set_status(str(e), "err")
            iid = self.tree.insert("", "end", values=(p.name, pages, str(p.parent)), tags=tag)
            self.files[iid] = p
            known.add(p)
        self._refresh()

    def _remove(self):
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.files.pop(iid, None)
        self._refresh()

    def _move(self, step: int):
        sel = list(self.tree.selection())
        kids = list(self.tree.get_children())
        for iid in (sel if step < 0 else reversed(sel)):
            i = kids.index(iid)
            j = i + step
            if 0 <= j < len(kids) and kids[j] not in sel:
                self.tree.move(iid, "", j)
                kids.insert(j, kids.pop(i))

    def _drag_start(self, e):
        self._drag_iid = self.tree.identify_row(e.y) or None

    def _drag_move(self, e):
        target = self.tree.identify_row(e.y)
        if self._drag_iid and target and target != self._drag_iid:
            self.tree.move(self._drag_iid, "", self.tree.index(target))

    def _refresh(self):
        self.btn_go.set_enabled(len(self.files) >= 2)

    def _go(self):
        files = [self.files[i] for i in self.tree.get_children()]
        if len(files) < 2 or self.win.busy():
            return
        dst = self.win.ask_save(files[0].with_name(t("Spojeno") + ".pdf"))
        if not dst:
            return
        bookmarks = self.bookmarks.get()

        def work(job: Job):
            return pt.merge(files, dst, bookmarks=bookmarks,
                            progress=lambda d, n: job.progress(d, n, t("Spajam {d} od {n}…", d=d, n=n)))

        def done(path: Path):
            self.win.set_status(t("Gotovo! Spojeni fajlovi ({n}) su u „{name}“.", n=len(files), name=path.name),
                                "ok", reveal=path)

        self.win.run(work, done, t("Spajam…"))


# ====================================================================== Podeli

class SplitTool(tk.Frame):
    def __init__(self, parent, win: ToolsWindow):
        super().__init__(parent, bg=C["bg"])
        self.win = win
        self.src: Path | None = None
        self.count = 0
        self.out_dir: Path | None = None
        heading(self, t("Podeli PDF"), t("Napravi više manjih fajlova od jednog PDF-a. Novi fajlovi dobijaju "
                                          "ime originala i opseg strana, npr. „Ugovor_1-3.pdf“."))
        DropZone(self, win, t("Prevuci jedan PDF ovde"), self.add_files, multiple=False, height=72).pack(fill="x")
        self.file_label = tk.Label(self, text=t("Fajl nije izabran."), font=(ui.FONT, 10), bg=C["bg"],
                                   fg=C["muted"], anchor="w")
        self.file_label.pack(fill="x", pady=(px(10), 0))

        mode_row = option_row(self)
        bold_label(mode_row, t("Način:")).pack(side="left")
        self.mode = win.setting("alati_split_mode", "every")
        Segmented(mode_row, [("every", t("Na svakih N strana")), ("ranges", t("Po opsezima")),
                             ("extract", t("Izdvoji u jedan fajl"))], self.mode, self._on_mode
                  ).pack(side="left", padx=(px(10), 0))

        self.opt_row = option_row(self)
        self.opt_label = bold_label(self.opt_row, "")
        self.opt_label.pack(side="left")
        self.n_var = tk.StringVar(value=str(win.setting("alati_split_n", 1)))
        self.n_entry = tk.Spinbox(self.opt_row, from_=1, to=9999, width=6, textvariable=self.n_var,
                                  font=(ui.FONT, 10), relief="solid", bd=1)
        self.r_var = tk.StringVar()
        self.r_entry = tk.Entry(self.opt_row, textvariable=self.r_var, font=(ui.FONT, 10), relief="solid", bd=1,
                                width=34)
        for var in (self.n_var, self.r_var):
            var.trace_add("write", lambda *a: self._preview())

        self.preview = tk.Label(self, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w",
                                justify="left")
        self.preview.pack(fill="x", pady=(px(8), 0))
        self.preview.bind("<Configure>", lambda e: self.preview.configure(wraplength=max(50, e.width)))

        out = option_row(self)
        bold_label(out, t("Sačuvaj u:")).pack(side="left")
        self.out_label = tk.Label(out, text="", font=(ui.FONT, 9, "underline"), bg=C["bg"], fg=C["accent"],
                                  cursor="hand2")
        self.out_label.pack(side="left", padx=(px(8), 0))
        self.out_label.bind("<Button-1>", lambda e: self._pick_dir())

        tk.Frame(self, bg=C["bg"]).pack(fill="both", expand=True)
        go = option_row(self)
        self.btn_go = FlatButton(go, t("Podeli"), self._go, primary=True)
        self.btn_go.pack(side="right")
        self._on_mode(self.mode)

    def add_files(self, paths: list[Path]):
        if not paths:
            return
        p = paths[0].resolve()
        try:
            self.count = pt.page_count(p)
        except pt.ToolError as e:
            self.win.set_status(str(e), "err")
            return
        self.src = p
        self.out_dir = None
        self.file_label.configure(text=t("{name}  ·  {n} strana", name=p.name, n=self.count), fg=C["text"])
        self._preview()

    def _on_mode(self, mode):
        self.mode = mode
        self.win.set_setting("alati_split_mode", mode)
        self.n_entry.pack_forget()
        self.r_entry.pack_forget()
        if mode == "every":
            self.opt_label.configure(text=t("Strana po fajlu:"))
            self.n_entry.pack(side="left", padx=(px(10), 0))
        else:
            self.opt_label.configure(text=t("Strane:"))
            self.r_entry.pack(side="left", padx=(px(10), 0), fill="x", expand=True)
        self._preview()

    def _parts(self) -> list[list[int]]:
        """Delovi kakvi će nastati; baca ToolError ako unos nije dobar."""
        if self.mode == "every":
            try:
                n = int(self.n_var.get())
            except ValueError:
                raise pt.ToolError(t("Upiši broj strana po fajlu.")) from None
            if n < 1:
                raise pt.ToolError(t("Broj strana po delu mora biti bar 1."))
            return [list(range(a, min(a + n, self.count + 1))) for a in range(1, self.count + 1, n)]
        if self.mode == "ranges":
            return [list(range(a, b + 1)) for a, b in pt.parse_ranges(self.r_var.get(), self.count)]
        return [pt.parse_pages(self.r_var.get(), self.count)]

    def _preview(self):
        self.out_label.configure(text=str(self.out_dir or (self.src.parent if self.src else "")) or
                                 t("pored originala"))
        if not self.src:
            self.preview.configure(text=t("Izaberi PDF koji deliš."), fg=C["muted"])
            self.btn_go.set_enabled(False)
            return
        if self.mode != "every" and not self.r_var.get().strip():
            self.preview.configure(text=t("Primer: 1-3, 5, 8-   (8- znači od 8. strane do kraja)"), fg=C["muted"])
            self.btn_go.set_enabled(False)
            return
        try:
            parts = self._parts()
        except pt.ToolError as e:
            self.preview.configure(text=str(e), fg=C["err"])
            self.btn_go.set_enabled(False)
            return
        if self.mode == "extract":
            text = t("Nastaje jedan fajl; strana u njemu: {n}.", n=len(parts[0]))
        else:
            names = [f"{p[0]}" if len(p) == 1 else f"{p[0]}-{p[-1]}" for p in parts]
            shown = ", ".join(names[:8]) + (" …" if len(names) > 8 else "")
            text = t("Novih fajlova: {n}  ({list})", n=len(parts), list=shown)
        self.preview.configure(text=text, fg=C["muted"])
        self.btn_go.set_enabled(True)

    def _pick_dir(self):
        d = filedialog.askdirectory(parent=self.win, title=t("Gde da sačuvam delove?"),
                                    initialdir=str(self.out_dir or (self.src.parent if self.src else Path.home())))
        if d:
            self.out_dir = Path(d)
            self._preview()

    def _go(self):
        if not self.src or self.win.busy():
            return
        try:
            parts = self._parts()
        except pt.ToolError as e:
            self.win.set_status(str(e), "err")
            return
        src, out_dir, mode = self.src, self.out_dir or self.src.parent, self.mode
        if mode == "every":
            self.win.set_setting("alati_split_n", len(parts[0]))
        if mode == "extract":
            dst = self.win.ask_save(out_dir / f"{src.stem}_{t('izdvojeno')}.pdf")
            if not dst:
                return

        def work(job: Job):
            prog = lambda d, n: job.progress(d, n, t("Pravim deo {d} od {n}…", d=d, n=n))  # noqa: E731
            if mode == "every":
                return pt.split_every(src, len(parts[0]), out_dir, progress=prog)
            if mode == "ranges":
                return pt.split_ranges(src, [(p[0], p[-1]) for p in parts], out_dir, progress=prog)
            return [pt.extract(src, parts[0], dst, progress=prog)]

        def done(paths: list[Path]):
            if len(paths) == 1:
                self.win.set_status(t("Gotovo! Sačuvano: {name}", name=paths[0].name), "ok", reveal=paths[0])
            else:
                self.win.set_status(t("Gotovo! Napravljeno fajlova: {n}, u „{dir}“.", n=len(paths), dir=out_dir),
                                    "ok", reveal=paths[0])

        self.win.run(work, done, t("Delim…"))


# ====================================================================== Strane

@dataclass(eq=False)
class _Page:
    orig: int       # broj strane u originalu (od 1)
    rot: int = 0    # dodatna rotacija


class PagesTool(tk.Frame):
    THUMB = 112     # najduža stranica sličice, pre skaliranja

    def __init__(self, parent, win: ToolsWindow):
        super().__init__(parent, bg=C["bg"])
        self.win = win
        self.src: Path | None = None
        self.doc = None                     # samo za glavni thread (rotirane sličice)
        self.pages: list[_Page] = []
        self.sel: set[_Page] = set()
        self.anchor: _Page | None = None
        self.base: dict[int, tk.PhotoImage] = {}
        self.rotated: dict[tuple[int, int], tk.PhotoImage] = {}
        self.dirty = False
        self.gen = 0
        self._press: tuple[int, int, _Page | None] | None = None
        self._dragging = False
        self._insert_at: int | None = None

        top = tk.Frame(self, bg=C["bg"])
        top.pack(fill="x")
        tk.Label(top, text=t("Strane"), font=(ui.FONT_TITLE, 16), bg=C["bg"], fg=C["text"]).pack(side="left")
        self.title_lbl = tk.Label(top, text="", font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"], anchor="w")
        self.title_lbl.pack(side="left", padx=(px(12), 0), fill="x", expand=True)
        FlatButton(top, t("Otvori PDF…"), self._open_dialog).pack(side="right")

        tools = option_row(self)
        self.btns = {}
        for key, text, cmd in (("left", t("↺ Levo"), lambda: self._rotate(-90)),
                               ("right", t("↻ Desno"), lambda: self._rotate(90)),
                               ("delete", t("Obriši"), self._delete),
                               ("extract", t("Izdvoji izabrane…"), self._extract),
                               ("reset", t("Vrati sve"), self._reset)):
            b = FlatButton(tools, text, cmd)
            b.configure(padx=px(12), pady=px(6))
            b.pack(side="left", padx=(0, px(6)))
            self.btns[key] = b
        self.btn_save = FlatButton(tools, t("Sačuvaj kao…"), self._save, primary=True)
        self.btn_save.pack(side="right")

        card = tk.Frame(self, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True, pady=(px(10), 0))
        self.canvas = tk.Canvas(card, bg=C["card"], highlightthickness=0, takefocus=1, width=px(200), height=px(120),
                                yscrollincrement=px(20))
        sb = ttk.Scrollbar(card, orient="vertical", command=self.canvas.yview, style="K.Vertical.TScrollbar")
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.empty = tk.Label(card, text=t("Prevuci PDF ovde ili klikni na „Otvori PDF…“."), font=(ui.FONT, 10),
                              bg=C["card"], fg=C["muted"])
        self.empty.place(relx=0.5, rely=0.5, anchor="center")
        self.hint = tk.Label(self, text=t("Klik bira stranu, Ctrl+klik dodaje, Shift+klik bira opseg. "
                                          "Prevuci izabrane strane da promeniš redosled."),
                             font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w", justify="left")
        self.hint.pack(fill="x", pady=(px(6), 0))
        self.hint.bind("<Configure>", lambda e: self.hint.configure(wraplength=max(50, e.width)))

        c = self.canvas
        c.bind("<Configure>", lambda e: self._redraw())
        c.bind("<ButtonPress-1>", self._on_press)
        c.bind("<B1-Motion>", self._on_motion)
        c.bind("<ButtonRelease-1>", self._on_release)
        c.bind("<MouseWheel>", lambda e: c.yview_scroll(-int(e.delta / 40), "units"))
        c.bind("<Delete>", lambda e: self._delete())
        c.bind("<Control-a>", lambda e: self._select_all())
        win.enable_drop(c, self.add_files)
        win.enable_drop(self.empty, self.add_files)
        self.empty.bind("<Button-1>", lambda e: self._open_dialog())
        self._refresh()

    # ------------------------------------------------------------ učitavanje

    def _open_dialog(self):
        if not self.win.busy():
            self.add_files(self.win.ask_pdfs(multiple=False))

    def add_files(self, paths: list[Path]):
        if not paths or self.win.busy() or not self._confirm_discard():
            return
        self.load(paths[0].resolve())

    def load(self, src: Path, done_message: str | None = None):
        import pymupdf

        try:
            data = src.read_bytes()  # iz memorije, da fajl ne ostane zaključan (čuvanje preko originala)
            doc = pymupdf.open(stream=data, filetype="pdf")
        except Exception as e:
            self.win.set_status(t("Ne mogu da otvorim „{name}“: {err}", name=src.name, err=e), "err")
            return
        if doc.needs_pass:
            doc.close()
            self.win.set_status(t("„{name}“ je zaštićen lozinkom. Prvo ukloni lozinku.", name=src.name), "err")
            return
        if self.doc is not None:
            self.doc.close()
        self.src, self.doc = src, doc
        self.pages = [_Page(i + 1) for i in range(doc.page_count)]
        self.sel.clear()
        self.anchor = None
        self.base.clear()
        self.rotated.clear()
        self.dirty = False
        self.gen += 1
        gen, size = self.gen, px(self.THUMB)
        self.canvas.yview_moveto(0)
        self._refresh()
        self._redraw()

        def work(job: Job):
            import pymupdf

            tdoc = pymupdf.open(stream=data, filetype="pdf")
            try:
                n = tdoc.page_count
                for i in range(n):
                    png = pt.thumbnail_png(tdoc, i + 1, size)
                    job.ui(self._on_thumb, gen, i + 1, png)
                    job.progress(i + 1, n, t("Učitavam strane {d} od {n}…", d=i + 1, n=n))
            finally:
                tdoc.close()

        def done(_):
            if done_message:
                self.win.set_status(done_message, "ok", reveal=src)
            else:
                self.win.set_status(t("Učitano strana: {n}.", n=len(self.pages)))

        self.win.run(work, done,
                     t("Učitavam strane…"))

    def _on_thumb(self, gen: int, orig: int, png: bytes):
        if gen != self.gen:
            return
        self.base[orig] = tk.PhotoImage(data=base64.b64encode(png).decode("ascii"))
        for i, pg in enumerate(self.pages):
            if pg.orig == orig:
                self._draw_cell(i)

    def _image(self, pg: _Page) -> tk.PhotoImage | None:
        if pg.rot % 360 == 0:
            return self.base.get(pg.orig)
        key = (pg.orig, pg.rot % 360)
        if key not in self.rotated and self.doc is not None:
            png = pt.thumbnail_png(self.doc, pg.orig, px(self.THUMB), pg.rot % 360)
            self.rotated[key] = tk.PhotoImage(data=base64.b64encode(png).decode("ascii"))
        return self.rotated.get(key)

    # ------------------------------------------------------------ crtanje

    def _cell(self) -> tuple[int, int]:
        return px(self.THUMB + 28), px(self.THUMB + 46)

    def _cols(self) -> int:
        return max(1, (self.canvas.winfo_width() - px(12)) // self._cell()[0])

    def _origin(self, i: int) -> tuple[int, int]:
        cw, ch = self._cell()
        r, c = divmod(i, self._cols())
        return px(12) + c * cw, px(10) + r * ch

    def _redraw(self):
        c = self.canvas
        c.delete("all")
        for i in range(len(self.pages)):
            self._draw_cell(i)
        cw, ch = self._cell()
        rows = -(-len(self.pages) // self._cols())
        c.configure(scrollregion=(0, 0, c.winfo_width(), rows * ch + px(16)))
        self._draw_marker()

    def _draw_cell(self, i: int):
        c, pg = self.canvas, self.pages[i]
        tag = f"cell{i}"
        c.delete(tag)
        x, y = self._origin(i)
        cw, ch = self._cell()
        w, h, T = cw - px(12), ch - px(8), px(self.THUMB)
        on = pg in self.sel
        c.create_rectangle(x, y, x + w, y + h, fill=C["accent_soft"] if on else C["card"],
                           outline=C["accent"] if on else C["card"], width=px(2), tags=tag)
        cx, cy = x + w / 2, y + px(6) + T / 2
        img = self._image(pg)
        if img is not None:
            c.create_image(cx, cy, image=img, tags=tag)
            iw, ih = img.width(), img.height()
            c.create_rectangle(cx - iw / 2, cy - ih / 2, cx + iw / 2, cy + ih / 2, outline=C["border"], tags=tag)
        else:
            c.create_rectangle(cx - T * 0.35, cy - T / 2, cx + T * 0.35, cy + T / 2, fill="#EEF1F6",
                               outline=C["border"], tags=tag)
        label = str(pg.orig) + (f"   ↻ {pg.rot % 360}°" if pg.rot % 360 else "")
        c.create_text(cx, y + px(14) + T + px(8), text=label, font=(ui.FONT, 9, "bold" if on else "normal"),
                      fill=C["accent"] if on else C["text"], tags=tag)

    def _draw_marker(self):
        c = self.canvas
        c.delete("marker")
        if self._insert_at is None or not self.pages:
            return
        cw, ch = self._cell()
        i = self._insert_at
        if i < len(self.pages):
            x, y = self._origin(i)
            x -= px(6)
        else:
            x, y = self._origin(len(self.pages) - 1)
            x += cw - px(6)
        c.create_line(x, y, x, y + ch - px(8), fill=C["accent"], width=px(3), tags="marker")

    def _refresh(self):
        has, sel = bool(self.pages), bool(self.sel)
        for key in ("left", "right", "delete", "extract"):
            self.btns[key].set_enabled(sel)
        self.btns["reset"].set_enabled(self.dirty)
        self.btn_save.set_enabled(has and self.dirty)
        if self.src:
            extra = t("  ·  izabrano {s} od {n}", s=len(self.sel), n=len(self.pages)) if sel else \
                t("  ·  {n} strana", n=len(self.pages))
            self.title_lbl.configure(text=self.src.name + extra + ("  ·  " + t("nesačuvane izmene")
                                                                    if self.dirty else ""))
        if has:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.5, anchor="center")

    # ------------------------------------------------------------ miš

    def _index_at(self, x: float, y: float) -> int | None:
        cw, ch = self._cell()
        col, row = int((x - px(12)) // cw), int((y - px(10)) // ch)
        if x < px(12) or y < px(10) or col >= self._cols():
            return None
        i = row * self._cols() + col
        return i if i < len(self.pages) else None

    def _insert_index(self, x: float, y: float) -> int:
        cw, ch = self._cell()
        cols = self._cols()
        col = min(cols, max(0, round((x - px(12)) / cw)))
        row = max(0, int((y - px(10)) // ch))
        return max(0, min(len(self.pages), row * cols + col))

    def _on_press(self, e):
        self.canvas.focus_set()
        x, y = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        i = self._index_at(x, y)
        pg = self.pages[i] if i is not None else None
        ctrl, shift = e.state & 0x4, e.state & 0x1
        self._dragging = False
        self._press = (e.x, e.y, pg)
        if pg is None:
            if not ctrl:
                self.sel.clear()
        elif shift and self.anchor in self.pages:
            a, b = sorted((self.pages.index(self.anchor), i))
            self.sel = set(self.pages[a:b + 1])
        elif ctrl:
            self.sel ^= {pg}
            self.anchor = pg
        elif pg not in self.sel:  # klik na već izabranu stranu ne briše izbor, da bi moglo da se prevuče više
            self.sel = {pg}
            self.anchor = pg
        self._redraw()
        self._refresh()

    def _on_motion(self, e):
        if not self._press or self._press[2] is None or self._press[2] not in self.sel or self.win.busy():
            return
        if not self._dragging and abs(e.x - self._press[0]) + abs(e.y - self._press[1]) < px(8):
            return
        self._dragging = True
        self.canvas.configure(cursor="fleur")
        h = self.canvas.winfo_height()
        if e.y < px(24):
            self.canvas.yview_scroll(-1, "units")
        elif e.y > h - px(24):
            self.canvas.yview_scroll(1, "units")
        self._insert_at = self._insert_index(self.canvas.canvasx(e.x), self.canvas.canvasy(e.y))
        self._draw_marker()

    def _on_release(self, e):
        press, self._press = self._press, None
        self.canvas.configure(cursor="")
        if self._dragging and self._insert_at is not None:
            self.move_selected(self._insert_at)
        elif press and press[2] is not None and not (e.state & 0x5) and len(self.sel) > 1:
            self.sel = {press[2]}  # običan klik (bez prevlačenja) na izabranu stranu ostavlja samo nju
            self.anchor = press[2]
        self._dragging = False
        self._insert_at = None
        self._redraw()
        self._refresh()

    # ------------------------------------------------------------ izmene

    def move_selected(self, index: int):
        """Premešta izabrane strane (redom kojim su u mreži) ispred pozicije index."""
        moving = [p for p in self.pages if p in self.sel]
        if not moving:
            return
        before = sum(1 for p in self.pages[:index] if p in self.sel)
        rest = [p for p in self.pages if p not in self.sel]
        index -= before
        new = rest[:index] + moving + rest[index:]
        if new != self.pages:
            self.pages = new
            self.dirty = True

    def _select_all(self):
        self.sel = set(self.pages)
        self._redraw()
        self._refresh()
        return "break"

    def _rotate(self, angle: int):
        for p in self.sel:
            p.rot = (p.rot + angle) % 360
        if self.sel:
            self.dirty = True
            self._redraw()
            self._refresh()

    def _delete(self):
        if not self.sel or self.win.busy():
            return
        if len(self.sel) == len(self.pages):
            self.win.set_status(t("Ne mogu da obrišem sve strane."), "err")
            return
        self.pages = [p for p in self.pages if p not in self.sel]
        self.sel.clear()
        self.dirty = True
        self._redraw()
        self._refresh()

    def _reset(self):
        if self.src and not self.win.busy():
            self.pages = [_Page(i + 1) for i in range(self.doc.page_count)]
            self.sel.clear()
            self.dirty = False
            self._redraw()
            self._refresh()

    def plan(self, only_selected: bool = False) -> list[tuple[int, int]]:
        return [(p.orig, p.rot) for p in self.pages if not only_selected or p in self.sel]

    def _extract(self):
        if not self.sel or self.win.busy():
            return
        dst = self.win.ask_save(self.src.with_name(f"{self.src.stem}_{t('izdvojeno')}.pdf"))
        if dst:
            self._write(self.plan(only_selected=True), dst, reload=False)

    def _save(self):
        if not self.pages or self.win.busy():
            return
        dst = self.win.ask_save(self.src.with_name(f"{self.src.stem}_{t('izmenjeno')}.pdf"))
        if dst:
            self._write(self.plan(), dst, reload=True)

    def _write(self, plan, dst: Path, reload: bool):
        src = self.src

        def work(job: Job):
            return pt.rebuild(src, plan, dst, progress=lambda d, n: job.progress(d, n, t("Čuvam…")))

        def done(path: Path):
            msg = t("Gotovo! Sačuvano: {name}", name=path.name)
            if reload:
                self.dirty = False
                self.load(path, done_message=msg)  # mreža sada prikazuje sačuvani fajl
            else:
                self.win.set_status(msg, "ok", reveal=path)

        self.win.run(work, done, t("Čuvam…"))

    def _confirm_discard(self) -> bool:
        return not self.dirty or messagebox.askyesno(
            t("Nesačuvane izmene"), t("Izmene strana u „{name}“ nisu sačuvane. Da ih odbacim?", name=self.src.name),
            parent=self.win)

    def can_close(self) -> bool:
        return self._confirm_discard()


# ====================================================================== Smanji veličinu

class CompressTool(tk.Frame):
    HINTS = {
        "niska": "Bez gubitka kvaliteta: samo čisti i bolje pakuje sadržaj. Najmanja ušteda.",  # i18n: ne
        "srednja": "Slike se smanjuju na 150 dpi. Dobro za slanje mejlom; razlika se retko primeti.",  # i18n: ne
        "jaka": "Slike se smanjuju na 96 dpi uz jaču kompresiju. Najmanji fajl, za čitanje na ekranu.",  # i18n: ne
    }

    def __init__(self, parent, win: ToolsWindow):
        super().__init__(parent, bg=C["bg"])
        self.win = win
        self.files: dict[str, Path] = {}
        heading(self, t("Smanji veličinu"), t("Novi fajl dobija nastavak „_smanjeno“ i čuva se pored originala. "
                                               "Original se ne menja."))
        DropZone(self, win, t("Prevuci PDF-ove ovde"), self.add_files, height=72).pack(fill="x")
        card, self.tree = file_tree(self, win, [("file", t("FAJL"), 300, True), ("size", t("VELIČINA"), 100, False),
                                                 ("result", t("REZULTAT"), 240, True)], self.add_files)
        card.pack(fill="both", expand=True, pady=(px(12), 0))
        self.tree.bind("<Delete>", lambda e: self._remove())
        self.tree.bind("<Double-1>", self._reveal_row)
        self.results: dict[str, Path] = {}

        lvl = option_row(self)
        bold_label(lvl, t("Jačina:")).pack(side="left")
        self.level = win.setting("alati_compress_level", "srednja")
        if self.level not in pt.LEVELS:
            self.level = "srednja"
        Segmented(lvl, [("niska", t("Niska")), ("srednja", t("Srednja")), ("jaka", t("Jaka"))], self.level,
                  self._on_level).pack(side="left", padx=(px(10), 0))
        self.hint = tk.Label(self, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w", justify="left")
        self.hint.pack(fill="x", pady=(px(6), 0))

        go = option_row(self)
        self.btn_go = FlatButton(go, t("Smanji"), self._go, primary=True)
        self.btn_go.pack(side="right")
        FlatButton(go, t("Ukloni"), self._remove).pack(side="right", padx=(0, px(8)))
        self._on_level(self.level)
        self._refresh()

    def add_files(self, paths: list[Path]):
        known = set(self.files.values())
        for p in paths:
            p = p.resolve()
            if p in known:
                continue
            iid = self.tree.insert("", "end", values=(p.name, pt.human_size(p.stat().st_size), ""))
            self.files[iid] = p
            known.add(p)
        self._refresh()

    def _remove(self):
        if self.win.busy():
            return
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.files.pop(iid, None)
        self._refresh()

    def _reveal_row(self, _=None):
        sel = self.tree.selection()
        if sel:
            self.win.reveal(self.results.get(sel[0]) or self.files.get(sel[0]))

    def _on_level(self, level):
        self.level = level
        self.win.set_setting("alati_compress_level", level)
        self.hint.configure(text=t(self.HINTS[level]))

    def _refresh(self):
        self.btn_go.set_enabled(bool(self.files))

    def _set_result(self, iid: str, text: str, tag: str, path: Path | None = None):
        if self.tree.exists(iid):
            self.tree.set(iid, "result", text)
            self.tree.item(iid, tags=(tag,))
        if path:
            self.results[iid] = path

    def _go(self):
        if not self.files or self.win.busy():
            return
        todo = [(iid, self.files[iid]) for iid in self.tree.get_children()]
        level = self.level
        for iid, _ in todo:
            self._set_result(iid, t("Čeka"), "")

        def work(job: Job):
            saved, last = 0, None
            for n, (iid, src) in enumerate(todo, start=1):
                job.progress(n - 1, len(todo), t("Smanjujem {d} od {n}: {name}", d=n, n=len(todo), name=src.name))
                job.ui(self._set_result, iid, t("Smanjujem…"), "")
                try:
                    dst = pt.unique_path(src.with_name(f"{src.stem}_{t('smanjeno')}.pdf"))
                    old, new = pt.compress(src, dst, level)
                except pt.Cancelled:
                    raise
                except Exception as e:
                    if not isinstance(e, pt.ToolError):
                        log.exception("Smanjivanje nije uspelo: %s", src)
                    job.ui(self._set_result, iid, f"✕ {e}", "error")
                    continue
                saved += old - new
                last = dst
                if new < old:
                    text = f"✓ {pt.human_size(new)}  (−{round(100 * (old - new) / old)} %)"
                else:
                    text = t("✓ Već je optimalan, kopiran bez izmena")
                job.ui(self._set_result, iid, text, "done", dst)
            job.progress(len(todo), len(todo))
            return saved, last

        def done(res):
            saved, last = res
            self.win.set_status(t("Gotovo! Ušteđeno ukupno {size}. Dvoklik na red otvara fasciklu.",
                                  size=pt.human_size(saved)), "ok", reveal=last)

        self.win.run(work, done, t("Smanjujem…"))


# ====================================================================== samostalno pokretanje

def main(argv: list[str] | None = None):
    """`py tools_window.py [fajlovi…]` — prozor alata bez glavnog prozora (za razvoj i `--alati`)."""
    import ctypes

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    try:
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
    except Exception:
        root = tk.Tk()
    root.withdraw()
    ui.setup_display(root)
    win = open_tools(root, argv if argv is not None else sys.argv[1:])
    win.bind("<Destroy>", lambda e: e.widget is win and root.destroy())
    root.mainloop()


if __name__ == "__main__":
    main()
