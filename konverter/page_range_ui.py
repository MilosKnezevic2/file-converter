"""Polje „Strane:“ sa proverom uživo i izmena strana po fajlu u listi (ttk.Treeview).

    field = PagesField(opts, on_change=lambda text, ok: ...)
    editor = PagesCellEditor(tree, "pages", get=..., set=..., on_other_double=self._open_selected)
"""

from __future__ import annotations

import tkinter as tk

import page_range as pr
import ui_common as ui
from i18n import t
from ui_common import C, px


def _status(text: str, page_count: int | None, focused: bool) -> tuple[str | None, str]:
    """(greška ili None, sitan opis ispod/pored polja)."""
    err = pr.check(text, page_count)
    if err:
        return err, err
    if pr.is_all(text):
        return None, t("npr. 1-5, 8, 10-") if focused else ""
    if page_count:
        return None, t("izabrano: {k} od {n}", k=len(pr.parse_range(text, page_count)), n=page_count)
    return None, ""


class PagesField(tk.Frame):
    """Kompaktno polje „Strane: [sve]“. Prazno = sve strane; pogrešan unos dobija crveni
    okvir i poruku. on_change(text, ok) se zove posle svake izmene."""

    def __init__(self, master, value: str = "", page_count: int | None = None, on_change=None,
                 label: bool = True, width: int = 12, bg: str | None = None, msg: tk.Label | None = None,
                 on_paint=None):
        """msg: spoljna labela za poruku (npr. levo od polja, da se polje ne pomera dok se kuca);
        on_paint(greška ili None, opis): posle svake provere (npr. da se duga greška prikaže drugde)."""
        bg = bg or C["bg"]
        super().__init__(master, bg=bg)
        self.on_paint = on_paint
        self.page_count = page_count
        self.on_change = None
        self.ok = True
        self._placeholder = False
        if label:
            tk.Label(self, text=t("Strane:"), font=(ui.FONT, 10, "bold"), bg=bg, fg=C["text"]).pack(side="left")
        self.var = tk.StringVar(value=value)
        self.entry = tk.Entry(self, textvariable=self.var, width=width, font=(ui.FONT, 10), relief="flat", bd=0,
                              bg=C["card"], fg=C["text"], insertbackground=C["text"], highlightthickness=1)
        self.entry.pack(side="left", padx=(px(10) if label else 0, 0), ipady=px(5), ipadx=px(6))
        if msg is None:
            self.msg = tk.Label(self, text="", font=(ui.FONT, 9), bg=bg, fg=C["muted"], anchor="w")
            self.msg.pack(side="left", padx=(px(8), 0))
        else:
            self.msg = msg
        self.entry.bind("<FocusIn>", self._focus_in)
        self.entry.bind("<FocusOut>", self._focus_out)
        self.entry.bind("<Escape>", lambda e: self.set(""))
        self.var.trace_add("write", lambda *_: self._changed())
        self._focus_out()
        self._paint()
        self.on_change = on_change

    def get(self) -> str:
        return "" if self._placeholder else self.var.get().strip()

    def set(self, text: str):
        if self._placeholder:
            self._placeholder = False
            self.entry.configure(fg=C["text"])
        self.var.set(text or "")
        if not self._focused():
            self._focus_out()

    def set_enabled(self, on: bool):
        self.entry.configure(state="normal" if on else "disabled", disabledbackground=C["bg"],
                             disabledforeground=C["muted"])

    def set_page_count(self, n: int | None):
        self.page_count = n
        self._paint()

    def _focus_in(self, _=None):
        if self._placeholder:
            self._placeholder = False
            self.entry.configure(fg=C["text"])
            self.var.set("")
        self._paint()

    def _focus_out(self, _=None):
        if not self.var.get().strip():
            self._placeholder = True
            self.entry.configure(fg=C["muted"])
            self.var.set(t("sve"))
        self._paint()

    def _changed(self):
        if self._placeholder and self.var.get() != t("sve"):  # tekst upisan mimo tastature
            self._placeholder = False
            self.entry.configure(fg=C["text"])
        self._paint()
        if self.on_change:
            self.on_change(self.get(), self.ok)

    def _paint(self):
        focused = self._focused()
        err, note = _status(self.get(), self.page_count, focused)
        self.ok = err is None
        ring = C["err"] if err else C["border"]
        self.entry.configure(highlightbackground=ring, highlightcolor=C["err"] if err else C["accent"])
        self.msg.configure(text=note, fg=C["err"] if err else C["muted"])
        if self.on_paint:
            self.on_paint(err, note)

    def _focused(self) -> bool:
        try:
            return self.focus_get() is self.entry
        except (KeyError, tk.TclError):  # fokus je u prozoru koji Tk ne poznaje (npr. meni)
            return False


class PagesCellEditor:
    """Izmena kolone „Strane“ direktno u listi: dvoklik na ćeliju, F2 ili desni klik ->
    „Izaberi strane…“. Izmena važi za sve izabrane redove.

    get(iid) -> (tekst, broj_strana ili None), set(iid, tekst), can_edit(iid) -> bool.
    Dvoklik van kolone ide na on_other_double(event) (npr. otvaranje fajla)."""

    def __init__(self, tree, column: str, get, set, on_other_double=None, can_edit=None):
        self.tree, self.column = tree, column
        self.get, self.set = get, set
        self.can_edit = can_edit or (lambda iid: True)
        self.on_other_double = on_other_double
        self.entry: tk.Entry | None = None
        self.tip: tk.Label | None = None
        self.targets: list[str] = []
        tree.bind("<Double-1>", self._double)
        tree.bind("<Button-3>", self._menu)
        tree.bind("<F2>", lambda e: self.edit(tree.focus()))
        tree.bind("<Configure>", lambda e: self.cancel(), add="+")
        tree.bind("<MouseWheel>", lambda e: self.cancel(), add="+")

    def _col_id(self) -> str:
        cols = self.tree["displaycolumns"]
        if tuple(cols) in (("#all",), ("",)) or not cols:
            cols = self.tree["columns"]
        return f"#{list(cols).index(self.column) + 1}"

    def _double(self, event):
        iid = self.tree.identify_row(event.y)
        if iid and self.tree.identify_column(event.x) == self._col_id():
            self.edit(iid)
            return "break"
        if self.on_other_double:
            return self.on_other_double(event)

    def _menu(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        self.tree.focus(iid)
        editable = [i for i in self.tree.selection() if self.can_edit(i)]
        m = tk.Menu(self.tree, tearoff=0, font=(ui.FONT, 10))
        state = "normal" if editable else "disabled"
        m.add_command(label=t("Izaberi strane…"), state=state, command=lambda: self.edit(iid))
        m.add_command(label=t("Sve strane"), state=state, command=lambda: [self.set(i, "") for i in editable])
        try:
            m.tk_popup(event.x_root, event.y_root)
        finally:
            m.grab_release()

    def edit(self, iid: str):
        if not iid or not self.can_edit(iid):
            return
        self.cancel()
        sel = self.tree.selection()
        self.targets = [i for i in sel if self.can_edit(i)] if iid in sel else [iid]
        self.tree.see(iid)
        self.tree.update_idletasks()
        box = self.tree.bbox(iid, self.column)
        if not box:
            return
        x, y, w, h = box
        text, _ = self.get(iid)
        self.entry = tk.Entry(self.tree, font=(ui.FONT, 10), relief="flat", bd=0, bg=C["card"], fg=C["text"],
                              insertbackground=C["text"], highlightthickness=px(2))
        self.entry.insert(0, text)
        self.entry.select_range(0, "end")
        self.entry.place(x=x, y=y, width=max(w, px(110)), height=h)
        self.tip = tk.Label(self.tree, text="", font=(ui.FONT, 9), bg=C["card"], fg=C["muted"], padx=px(6),
                            pady=px(2), highlightthickness=1, highlightbackground=C["border"])
        below = y + h + px(26) < self.tree.winfo_height()
        self.tip.place(x=x, y=y + h if below else y, anchor="nw" if below else "sw")
        self.entry.bind("<Return>", lambda e: (self.commit(), "break")[1])
        self.entry.bind("<KP_Enter>", lambda e: (self.commit(), "break")[1])
        self.entry.bind("<Escape>", lambda e: (self.cancel(), "break")[1])
        self.entry.bind("<FocusOut>", lambda e: self.commit(quiet=True))
        self.entry.bind("<KeyRelease>", lambda e: self._validate())
        self.entry.focus_set()
        self._validate()

    def _error(self, text: str) -> str | None:
        for iid in self.targets:
            err = pr.check(text, self.get(iid)[1])
            if err:
                return err
        return None

    def _validate(self) -> bool:
        if not self.entry:
            return False
        text = self.entry.get()
        err = self._error(text)
        counts = {self.get(i)[1] for i in self.targets}
        _, note = _status(text, counts.pop() if len(counts) == 1 else None, True)
        ring = C["err"] if err else C["accent"]
        self.entry.configure(highlightbackground=ring, highlightcolor=ring)
        self.tip.configure(text=err or note or t("Enter potvrđuje, Esc odustaje"), fg=C["err"] if err else C["muted"])
        return err is None

    def commit(self, quiet: bool = False):
        """Enter: sačuvaj ako je ispravno. Gubitak fokusa: pogrešan unos se odbacuje."""
        if not self.entry:
            return
        if self._validate():
            text = self.entry.get().strip()
            text = "" if pr.is_all(text) else pr.normalize(text)
            for iid in self.targets:
                self.set(iid, text)
            self.cancel()
        elif quiet:
            self.cancel()

    def cancel(self):
        for w in (self.entry, self.tip):
            if w is not None:
                w.destroy()
        self.entry = self.tip = None
        if self.tree.winfo_exists():
            try:
                self.tree.focus_set()
            except tk.TclError:
                pass


if __name__ == "__main__":
    # Ručni pregled: py konverter\page_range_ui.py
    import ctypes
    from tkinter import ttk

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    ui.setup_display(root)
    root.configure(bg=C["bg"], padx=px(20), pady=px(16))
    PagesField(root, page_count=12).pack(anchor="w")
    data = {"a": ["", 12], "b": ["2-3", 4], "c": ["", None]}
    tree = ttk.Treeview(root, columns=("file", "pages"), show="headings", height=4)
    tree.heading("file", text=t("FAJL"), anchor="w")
    tree.heading("pages", text=t("STRANE"), anchor="w")
    for iid, name in (("a", "izvestaj.pdf"), ("b", "ugovor.pdf"), ("c", "tabela.xlsx")):
        tree.insert("", "end", iid=iid, values=(name, data[iid][0] or t("sve")))

    def set_pages(iid, text):
        data[iid][0] = text
        tree.set(iid, "pages", text or t("sve"))

    PagesCellEditor(tree, "pages", get=lambda i: tuple(data[i]), set=set_pages)
    tree.pack(fill="both", expand=True, pady=(px(12), 0))
    root.mainloop()
