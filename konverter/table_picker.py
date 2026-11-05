"""Dijalog za izbor tabela pre izvoza PDF-a u Excel.

    from table_picker import pick_tables
    izbor = pick_tables(root, pdf_excel.list_tables(pdf), title=pdf.name)
    if izbor is not None:
        selected, one_sheet = izbor

Vraća (indeksi izabranih tabela, sve u jedan list) ili None ako je korisnik odustao.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

import ui_common as ui
from i18n import t, tn
from ui_common import C, FlatButton, px

_PREVIEW_ROWS = 3
_PREVIEW_COLS = 6
_CELL_CHARS = 20


def pick_tables(parent, tables: list[dict], title: str = "", one_sheet: bool = False):
    """Sa jednom ili nijednom tabelom nema šta da se bira, pa se dijalog ne otvara."""
    if len(tables) <= 1:
        return [tb["index"] for tb in tables], one_sheet
    return TablePicker(parent, tables, title, one_sheet).show()


def _plural(n: int, one: str, few: str, many: str) -> str:
    return tn(n, one, few, many)   # oblik po pravilu jezika interfejsa (engleski: 1 row / 21 rows)


def _short(s: str) -> str:
    s = " ".join(s.split())
    return s if len(s) <= _CELL_CHARS else s[:_CELL_CHARS - 1] + "…"


class _Check(tk.Canvas):
    """Kvadratić u boji aplikacije (Tk-ov Checkbutton je na 150 % sitan)."""

    def __init__(self, master, variable: tk.BooleanVar, command=None, bg=None):
        size = px(18)
        super().__init__(master, width=size, height=size, bg=bg or C["card"], highlightthickness=0,
                         cursor="hand2", takefocus=1)
        self.var, self.command, self.size = variable, command, size
        self.bind("<Button-1>", self.toggle)
        self.bind("<space>", self.toggle)
        self.bind("<FocusIn>", lambda e: self._paint())
        self.bind("<FocusOut>", lambda e: self._paint())
        variable.trace_add("write", lambda *_: self._paint())
        self._paint()

    def toggle(self, _e=None):
        self.var.set(not self.var.get())
        if self.command:
            self.command()
        return "break"

    def _paint(self):
        s, b = self.size, max(1, px(1))
        on = bool(self.var.get())
        self.delete("all")
        outline = C["accent"] if on or self.focus_get() is self else "#9AA3B5"
        self.create_rectangle(b, b, s - b, s - b, fill=C["accent"] if on else C["card"], outline=outline, width=b)
        if on:
            self.create_line(s * 0.25, s * 0.52, s * 0.43, s * 0.70, s * 0.76, s * 0.32,
                             fill="#FFFFFF", width=max(2, px(2)), capstyle="round", joinstyle="round")


class TablePicker:
    def __init__(self, parent, tables: list[dict], title: str = "", one_sheet: bool = False):
        self.tables = tables
        self.result: tuple[list[int], bool] | None = None
        self.vars = [tk.BooleanVar(value=True) for _ in tables]
        self.one_sheet = tk.BooleanVar(value=one_sheet)

        top = self.top = tk.Toplevel(parent)
        top.withdraw()
        top.title(t("Izbor tabela"))
        top.configure(bg=C["bg"])
        top.resizable(True, True)
        if parent.winfo_viewable():
            top.transient(parent)
        top.protocol("WM_DELETE_WINDOW", self._cancel)
        top.bind("<Escape>", lambda e: self._cancel())
        top.bind("<Return>", lambda e: self._ok())
        top.bind("<MouseWheel>", self._wheel)
        self._build(title)
        self._sync()

    # ------------------------------------------------------------------ UI

    def _build(self, title: str):
        top = self.top
        wrap = tk.Frame(top, bg=C["bg"], padx=px(20), pady=px(16))
        wrap.pack(fill="both", expand=True)

        tk.Label(wrap, text=t("Pronađene tabele"), font=(ui.FONT_TITLE, 14), bg=C["bg"],
                 fg=C["text"]).pack(anchor="w")
        sub = t("Izaberi koje tabele idu u Excel.")
        if title:
            sub = f"{title}  —  {sub}"
        tk.Label(wrap, text=sub, font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w",
                 justify="left", wraplength=px(560)).pack(fill="x", pady=(px(2), px(10)))

        bar = tk.Frame(wrap, bg=C["bg"])
        bar.pack(fill="x", pady=(0, px(6)))
        for text, on in ((t("Izaberi sve"), True), (t("Poništi izbor"), False)):
            lnk = tk.Label(bar, text=text, font=(ui.FONT, 9, "underline"), bg=C["bg"], fg=C["accent"], cursor="hand2")
            lnk.pack(side="left", padx=(0, px(14)))
            lnk.bind("<Button-1>", lambda e, v=on: self._set_all(v))
        self.count = tk.Label(bar, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"])
        self.count.pack(side="right")

        # Dno se pakuje pre liste, da dugmad ostanu vidljiva kad je prozor nizak
        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(side="bottom", fill="x", pady=(px(12), 0))
        opt = tk.Frame(wrap, bg=C["bg"])
        opt.pack(side="bottom", fill="x", pady=(px(10), 0))
        chk = _Check(opt, self.one_sheet, bg=C["bg"])
        chk.pack(side="left")
        lbl = tk.Label(opt, text=t("Sve izabrane tabele u jedan list (naslov i prazan red između)"),
                       font=(ui.FONT, 10), bg=C["bg"], fg=C["text"], cursor="hand2")
        lbl.pack(side="left", padx=(px(8), 0))
        lbl.bind("<Button-1>", chk.toggle)
        self.btn_ok = FlatButton(bottom, t("Izvezi u Excel"), self._ok, primary=True)
        self.btn_ok.pack(side="right")
        FlatButton(bottom, t("Otkaži"), self._cancel).pack(side="right", padx=(0, px(8)))

        card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(card, bg=C["card"], highlightthickness=0, width=px(580))
        self.sb = ttk.Scrollbar(card, orient="vertical", command=self.canvas.yview, style="K.Vertical.TScrollbar")
        self.canvas.configure(yscrollcommand=self.sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.canvas, bg=C["card"])
        win = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: self._layout())
        self.canvas.bind("<Configure>", lambda e: (self.canvas.itemconfigure(win, width=e.width), self._layout()))

        for k, tb in enumerate(self.tables):
            if k:
                tk.Frame(self.inner, bg=C["border"], height=1).pack(fill="x")
            self._entry(k, tb)

        self.inner.update_idletasks()
        h = min(self.inner.winfo_reqheight(), px(420))
        self.canvas.configure(height=max(h, px(120)))

    def _entry(self, k: int, tb: dict):
        row = tk.Frame(self.inner, bg=C["card"], padx=px(12), pady=px(10), cursor="hand2")
        row.pack(fill="x")
        head = tk.Frame(row, bg=C["card"])
        head.pack(fill="x")
        _Check(head, self.vars[k], command=self._sync).pack(side="left", padx=(0, px(8)))
        pages = tb.get("pages") or [tb["page"]]
        where = (t("strana {p}", p=pages[0]) if len(pages) == 1
                 else t("strane {a}–{b}", a=pages[0], b=pages[-1]))
        size = (_plural(tb["rows"], "{n} red", "{n} reda", "{n} redova") + " × "
                + _plural(tb["cols"], "{n} kolona", "{n} kolone", "{n} kolona"))
        title = tk.Label(head, text=t("Tabela {n}", n=k + 1), font=(ui.FONT, 10, "bold"), bg=C["card"], fg=C["text"])
        title.pack(side="left")
        info = tk.Label(head, text=f"  ·  {where}  ·  {size}", font=(ui.FONT, 9), bg=C["card"], fg=C["muted"])
        info.pack(side="left")
        if tb.get("kind") == "text":
            tk.Label(head, text=t("bez linija"), font=(ui.FONT, 8), bg=C["accent_soft"], fg=C["accent"],
                     padx=px(6)).pack(side="left", padx=(px(8), 0))

        grid = tk.Frame(row, bg=C["border"], padx=1, pady=1)
        grid.pack(anchor="w", padx=(px(26), 0), pady=(px(6), 0))
        preview = tb.get("preview") or []
        ncols = min(tb["cols"], _PREVIEW_COLS)
        for i, cells in enumerate(preview[:_PREVIEW_ROWS]):
            for j in range(ncols):
                val = _short(cells[j]) if j < len(cells) else ""
                tk.Label(grid, text=val, font=(ui.FONT, 9, "bold" if i == 0 else "normal"), anchor="w",
                         bg="#EEF2FA" if i == 0 else C["card"], fg=C["text"], padx=px(6), pady=px(2)
                         ).grid(row=i, column=j, sticky="nsew", padx=(0, 1), pady=(0, 1))
            if tb["cols"] > _PREVIEW_COLS:
                tk.Label(grid, text="…", font=(ui.FONT, 9), bg=C["card"], fg=C["muted"], padx=px(4)
                         ).grid(row=i, column=ncols, sticky="nsew", pady=(0, 1))
        if tb["rows"] > _PREVIEW_ROWS:
            more = tb["rows"] - _PREVIEW_ROWS
            tk.Label(row, text=t("… i još {n}", n=_plural(more, "{n} red", "{n} reda", "{n} redova")),
                     font=(ui.FONT, 8), bg=C["card"], fg=C["muted"]).pack(anchor="w", padx=(px(26), 0), pady=(px(3), 0))

        def toggle(_e, v=self.vars[k]):
            v.set(not v.get())
            self._sync()
        for w in (row, head, title, info, grid, *grid.winfo_children()):
            w.bind("<Button-1>", toggle)

    def _layout(self):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        need = self._overflow()
        if need and not self.sb.winfo_manager():
            self.sb.pack(side="right", fill="y", before=self.canvas)   # pre platna: uzak prozor ga ne istiskuje
        elif not need and self.sb.winfo_manager():
            self.sb.pack_forget()

    def _overflow(self) -> bool:
        return self.inner.winfo_reqheight() > self.canvas.winfo_height() + 1

    def _wheel(self, e):
        if self._overflow():
            self.canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")

    # ------------------------------------------------------------------ stanje

    def _selected(self) -> list[int]:
        return [tb["index"] for tb, v in zip(self.tables, self.vars) if v.get()]

    def _sync(self):
        n = len(self._selected())
        self.count.configure(text=t("Izabrano: {n} od {total}", n=n, total=len(self.tables)))
        self.btn_ok.set_enabled(n > 0)

    def _set_all(self, on: bool):
        for v in self.vars:
            v.set(on)
        self._sync()

    def _ok(self):
        sel = self._selected()
        if not sel:
            return
        self.result = (sel, bool(self.one_sheet.get()))
        self.top.destroy()

    def _cancel(self):
        self.result = None
        self.top.destroy()

    def show(self):
        """Modalno: čeka da korisnik izabere ili odustane."""
        top = self.top
        top.update_idletasks()
        parent = top.master
        w, h = top.winfo_reqwidth(), top.winfo_reqheight()
        if parent.winfo_viewable():
            x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        else:
            x, y = (top.winfo_screenwidth() - w) // 2, (top.winfo_screenheight() - h) // 3
        top.geometry(f"+{max(0, x)}+{max(0, y)}")
        top.minsize(px(460), px(320))
        top.deiconify()
        top.lift()
        top.focus_force()
        top.grab_set()
        top.wait_window()
        return self.result


if __name__ == "__main__":
    # Ručna provera: py table_picker.py fajl.pdf
    import ctypes
    import sys
    from pathlib import Path

    import pdf_excel

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    root.withdraw()
    ui.setup_display(root)
    pdf = Path(sys.argv[1])
    print(pick_tables(root, pdf_excel.list_tables(pdf), title=pdf.name))
    root.destroy()
