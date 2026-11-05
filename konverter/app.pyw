"""Konverter fajlova — PDF ⇄ Word / PowerPoint / Excel.

Pokretanje: dvoklik na „Pokreni konverter.bat“ ili `pyw app.pyw`.
"""

from __future__ import annotations

import ctypes
import json
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import converter as cv  # noqa: E402
import ui_common as ui  # noqa: E402
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # bez drag & drop-a aplikacija i dalje radi preko dugmeta
    TkinterDnD = None

DIALOG_CHECK_AFTER = 8      # sekundi pre nego što proverimo da li Office čeka na neki dijalog
HARD_TIMEOUT = 15 * 60      # posle ovoliko sekundi jedan fajl se prekida

@dataclass
class Item:
    path: Path
    target: str
    iid: str = ""
    status: str = "waiting"   # waiting | working | done | error | cancelled
    result: Path | None = None
    message: str = ""


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.items: list[Item] = []
        self.events: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.session: cv.OfficeSession | None = None
        self.cancel = False
        self.started_at: float | None = None
        self.last_dialog_check = 0.0
        self.dialog_message: str | None = None
        self.last_result: Path | None = None

        s = load_settings()
        self.pdf_target = s.get("pdf_target", cv.WORD)
        self.ppt_mode = s.get("ppt_mode", cv.PPT_EDITABLE)
        self.out_mode = tk.StringVar(value=s.get("out_mode", "same"))
        self.out_dir = s.get("out_dir", str(Path.home() / "Documents"))

        root.title("Konverter fajlova")
        root.configure(bg=C["bg"])
        w, h = min(px(900), int(root.winfo_screenwidth() * 0.9)), min(px(720), int(root.winfo_screenheight() * 0.88))
        root.geometry(f"{w}x{h}+{(root.winfo_screenwidth() - w) // 2}+{max(0, (root.winfo_screenheight() - h) // 2 - px(20))}")
        root.minsize(px(720), px(560))
        self._build()
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.after(150, self._poll)

    # ------------------------------------------------------------------ UI

    def _build(self):
        r = self.root
        wrap = tk.Frame(r, bg=C["bg"], padx=px(24), pady=px(18))
        wrap.pack(fill="both", expand=True)

        head = tk.Frame(wrap, bg=C["bg"])
        head.pack(fill="x")
        tk.Label(head, text="Konverter fajlova", font=(ui.FONT_TITLE, 18), bg=C["bg"], fg=C["text"]).pack(anchor="w")
        tk.Label(head, text="PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru",
                 font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"]).pack(anchor="w", pady=(px(2), 0))

        # Zona za prevlačenje
        self.drop = tk.Canvas(wrap, height=px(124), bg=C["bg"], highlightthickness=0, cursor="hand2")
        self.drop.pack(fill="x", pady=(px(14), px(14)))
        self.drop.bind("<Configure>", lambda e: self._draw_drop(False))
        self.drop.bind("<Button-1>", lambda e: self._pick_files())
        if TkinterDnD:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<DropEnter>>", lambda e: (self._draw_drop(True), e.action)[1])
            self.drop.dnd_bind("<<DropLeave>>", lambda e: (self._draw_drop(False), e.action)[1])
            self.drop.dnd_bind("<<Drop>>", self._on_drop)

        # Opcije
        opts = tk.Frame(wrap, bg=C["bg"])
        opts.pack(fill="x")
        tk.Label(opts, text="PDF pretvori u:", font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        self.segment = Segmented(opts, [(cv.WORD, "Word"), (cv.PPT, "PowerPoint"), (cv.EXCEL, "Excel")],
                                 self.pdf_target, self._on_target_change)
        self.segment.pack(side="left", padx=(px(10), 0))
        # Samo za PowerPoint: izmenjivi elementi ili verne slike strana
        self.ppt_box = tk.Frame(opts, bg=C["bg"])
        tk.Label(self.ppt_box, text="Slajdovi:", font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left", padx=(px(22), 0))
        self.ppt_seg = Segmented(self.ppt_box, [(cv.PPT_EDITABLE, "Izmenjivi"), (cv.PPT_IMAGES, "Kao slike")],
                                 self.ppt_mode, self._on_ppt_mode_change)
        self.ppt_seg.pack(side="left", padx=(px(10), 0))
        self.hint =tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], justify="left", anchor="w")
        self.hint.pack(fill="x", pady=(px(8), 0))
        self.hint.bind("<Configure>", lambda e: self.hint.configure(wraplength=e.width))
        self._update_hint()

        # Lista fajlova
        card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True, pady=(px(12), 0))
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("K.Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                        rowheight=px(30), font=(ui.FONT, 10), borderwidth=0)
        style.configure("K.Treeview.Heading", background="#F0F2F7", foreground=C["muted"],
                        font=(ui.FONT, 8, "bold"), relief="flat", padding=(px(8), px(5)))
        style.map("K.Treeview", background=[("selected", C["accent_soft"])])
        style.map("K.Treeview.Heading", background=[("active", "#E6E9F1")])
        style.layout("K.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.configure("K.Horizontal.TProgressbar", troughcolor="#E3E7F0", background=C["accent"],
                        bordercolor="#E3E7F0", lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(6))
        style.configure("K.Vertical.TScrollbar", background="#E3E7F0", troughcolor=C["card"], bordercolor=C["card"],
                        arrowcolor=C["muted"], lightcolor="#E3E7F0", darkcolor="#E3E7F0")

        # Mala početna visina: lista dobija sav preostali prostor, a dugmad ispod ostaju vidljiva
        self.tree = ttk.Treeview(card, columns=("file", "conv", "status"), show="headings", style="K.Treeview",
                                 selectmode="extended", height=4)
        self.tree.heading("file", text="FAJL", anchor="w")
        self.tree.heading("conv", text="KONVERZIJA", anchor="w")
        self.tree.heading("status", text="STATUS", anchor="w")
        self.tree.column("file", width=px(280), anchor="w")
        self.tree.column("conv", width=px(160), anchor="w", stretch=False)
        self.tree.column("status", width=px(300), anchor="w")
        self.tree.tag_configure("done", foreground=C["ok"])
        self.tree.tag_configure("error", foreground=C["err"])
        self.tree.tag_configure("working", foreground=C["work"])
        self.tree.tag_configure("cancelled", foreground=C["muted"])
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview, style="K.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
        sb.pack(side="right", fill="y")
        self.empty = tk.Label(card, text="Još nema fajlova. Prevuci ih gore ili klikni na polje.",
                              font=(ui.FONT, 10), bg=C["card"], fg=C["muted"])
        self.empty.place(relx=0.5, rely=0.55, anchor="center")
        self.tree.bind("<Double-1>", self._open_selected)
        self.tree.bind("<Delete>", lambda e: self._remove_selected())
        self.tree.bind("<<TreeviewSelect>>", self._show_detail)
        if TkinterDnD:
            self.tree.drop_target_register(DND_FILES)
            self.tree.dnd_bind("<<Drop>>", self._on_drop)

        self.detail = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], justify="left", anchor="w")
        self.detail.pack(fill="x", pady=(px(6), 0))
        self.detail.bind("<Configure>", lambda e: self.detail.configure(wraplength=e.width))

        # Gde čuvati
        out = tk.Frame(wrap, bg=C["bg"])
        out.pack(fill="x", pady=(px(6), 0))
        tk.Label(out, text="Sačuvaj:", font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        for val, txt in (("same", "pored originala"), ("custom", "u fasciklu")):
            tk.Radiobutton(out, text=txt, value=val, variable=self.out_mode, command=self._save,
                           font=(ui.FONT, 10), bg=C["bg"], fg=C["text"], activebackground=C["bg"],
                           selectcolor=C["card"], cursor="hand2").pack(side="left", padx=(px(10), 0))
        self.out_label = tk.Label(out, text="", font=(ui.FONT, 9, "underline"), bg=C["bg"], fg=C["accent"],
                                  cursor="hand2")
        self.out_label.pack(side="left", padx=(px(4), 0))
        self.out_label.bind("<Button-1>", lambda e: self._pick_out_dir())
        self._update_out_label()

        # Dno: napredak i dugmad
        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(fill="x", pady=(px(12), 0))
        left = tk.Frame(bottom, bg=C["bg"])
        left.pack(side="left", fill="x", expand=True)
        self.status = tk.Label(left, text="Spremno.", font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"], anchor="w")
        self.status.pack(fill="x")
        self.progress = ttk.Progressbar(left, style="K.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", pady=(px(6), 0), padx=(0, px(20)))

        self.btn_go = FlatButton(bottom, "Konvertuj", self._start_or_cancel, primary=True)
        self.btn_go.pack(side="right")
        self.btn_folder = FlatButton(bottom, "Otvori fasciklu", self._open_folder)
        self.btn_folder.pack(side="right", padx=(0, px(8)))
        self.btn_clear = FlatButton(bottom, "Očisti listu", self._clear)
        self.btn_clear.pack(side="right", padx=(0, px(8)))
        self._refresh_buttons()

    def _draw_drop(self, active: bool):
        cnv = self.drop
        cnv.delete("all")
        w, h = cnv.winfo_width(), cnv.winfo_height()
        fill = C["accent_soft"] if active else C["card"]
        b = px(2)
        self._round_rect(cnv, b, b, w - b, h - b, px(14), fill=fill, outline=C["accent"] if active else "#B8C2D8",
                         dash=(6, 4), width=b)
        cy = h / 2
        if ui.ICON_FONT:
            cnv.create_text(w / 2, cy - px(28), text="", font=(ui.ICON_FONT, 18), fill=C["accent"])  # Upload
        else:
            cnv.create_text(w / 2, cy - px(28), text="↑", font=(ui.FONT, 18, "bold"), fill=C["accent"])
        cnv.create_text(w / 2, cy + px(6), text="Prevuci fajlove ovde ili klikni da ih izabereš",
                        font=(ui.FONT, 11, "bold"), fill=C["text"])
        cnv.create_text(w / 2, cy + px(30), text="PDF · Word · PowerPoint · Excel  (može i cela fascikla)",
                        font=(ui.FONT, 9), fill=C["muted"])

    @staticmethod
    def _round_rect(cnv, x1, y1, x2, y2, r, **kw):
        pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
               x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return cnv.create_polygon(pts, smooth=True, **kw)

    def _update_hint(self):
        hints = {
            cv.WORD: "Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš.",
            cv.EXCEL: "Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“).",
        }
        if self.ppt_mode == cv.PPT_EDITABLE:
            hints[cv.PPT] = ("Tekst, oblici, strelice i tabele postaju pravi PowerPoint elementi koje možeš da menjaš; "
                             "slike i prelivi ostaju slike.")
        else:
            hints[cv.PPT] = "Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati."
        if self.pdf_target == cv.PPT:
            self.ppt_box.pack(side="left")
        else:
            self.ppt_box.pack_forget()
        self.hint.configure(text=hints[self.pdf_target] + "   Word, PowerPoint i Excel fajlovi uvek idu u PDF.")

    def _update_out_label(self):
        d = self.out_dir
        short = d if len(d) < 60 else "…" + d[-57:]
        self.out_label.configure(text=short)

    # ------------------------------------------------------------------ akcije

    def _pick_files(self):
        if self._busy():
            return
        files = filedialog.askopenfilenames(
            title="Izaberi fajlove",
            filetypes=[("Podržani fajlovi", " ".join(f"*{e}" for e in sorted(cv.SUPPORTED_EXT))),
                       ("PDF", "*.pdf"), ("Word", "*.docx *.doc *.rtf *.odt"),
                       ("PowerPoint", "*.pptx *.ppt *.odp"), ("Excel", "*.xlsx *.xls *.xlsm *.csv *.ods")],
        )
        self._add_paths(files)

    def _on_drop(self, event):
        self._draw_drop(False)
        if not self._busy():
            self._add_paths(self.root.tk.splitlist(event.data))
        return event.action

    def _add_paths(self, paths):
        known = {it.path for it in self.items}
        skipped = 0
        for p in paths:
            p = Path(p)
            candidates = sorted(x for x in p.rglob("*") if x.is_file()) if p.is_dir() else [p]
            for f in candidates:
                if f.name.startswith("~$"):
                    continue  # Office-ovi privremeni fajlovi
                target = cv.target_for(f, self.pdf_target)
                if target is None:
                    skipped += not p.is_dir()
                    continue
                f = f.resolve()
                if f in known:
                    continue
                it = Item(path=f, target=target)
                it.iid = self.tree.insert("", "end", values=self._row(it))
                self.items.append(it)
                known.add(f)
        if skipped:
            self.status.configure(text=f"Preskočeno {skipped} fajl(ova) koji nisu podržani.")
        self._refresh_buttons()

    def _row(self, it: Item):
        src = cv.TARGET_LABELS[cv.kind_of(it.path)]
        conv = f"{src}  →  {cv.TARGET_LABELS[it.target]}"
        status = {
            "waiting": "Čeka",
            "working": it.message or "Konvertujem…",
            "done": f"✓ Gotovo — {it.result.name}" if it.result else "✓ Gotovo",
            "error": f"✕ {it.message}",
            "cancelled": "Otkazano",
        }[it.status]
        return (it.path.name, conv, status)

    def _update_row(self, it: Item):
        self.tree.item(it.iid, values=self._row(it), tags=(it.status,))

    def _on_target_change(self, key):
        self.pdf_target = key
        self._update_hint()
        for it in self.items:
            if cv.kind_of(it.path) == cv.PDF and it.status in ("waiting", "error", "cancelled", "done"):
                if it.target != key:
                    it.target, it.status, it.result, it.message = key, "waiting", None, ""
                self._update_row(it)
        self._save()
        self._refresh_buttons()

    def _on_ppt_mode_change(self, mode):
        self.ppt_mode = mode
        self._update_hint()
        for it in self.items:  # već konvertovani PDF → PowerPoint mogu ponovo, u novom režimu
            if it.target == cv.PPT and it.status in ("done", "error", "cancelled"):
                it.status, it.result, it.message = "waiting", None, ""
                self._update_row(it)
        self._save()
        self._refresh_buttons()

    def _pick_out_dir(self):
        d = filedialog.askdirectory(title="Gde da sačuvam konvertovane fajlove?", initialdir=self.out_dir)
        if d:
            self.out_dir = str(Path(d))
            self.out_mode.set("custom")
            self._update_out_label()
            self._save()

    def _save(self):
        save_settings({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                       "out_mode": self.out_mode.get(), "out_dir": self.out_dir})

    def _remove_selected(self):
        if self._busy():
            return
        sel = set(self.tree.selection())
        for it in [i for i in self.items if i.iid in sel]:
            self.tree.delete(it.iid)
            self.items.remove(it)
        self._refresh_buttons()

    def _clear(self):
        if self._busy():
            return
        self.tree.delete(*self.tree.get_children())
        self.items.clear()
        self.progress["value"] = 0
        self.detail.configure(text="")
        self.status.configure(text="Spremno.")
        self._refresh_buttons()

    def _selected_item(self) -> Item | None:
        sel = self.tree.selection()
        return next((i for i in self.items if sel and i.iid == sel[0]), None)

    def _show_detail(self, _=None):
        it = self._selected_item()
        if it and it.status == "error":
            self.detail.configure(text=f"{it.path.name}: {it.message}", fg=C["err"])
        elif it and it.result:
            self.detail.configure(text=f"Sačuvano: {it.result}   (dvoklik otvara fajl)", fg=C["muted"])
        else:
            self.detail.configure(text="")

    def _open_selected(self, _=None):
        it = self._selected_item()
        if it and it.result and it.result.exists():
            os.startfile(it.result)
        elif it:
            os.startfile(it.path)

    def _open_folder(self):
        it = self._selected_item()
        target = (it.result if it and it.result else None) or self.last_result
        if target and target.exists():
            subprocess.Popen(["explorer", "/select,", str(target)])
        elif self.out_mode.get() == "custom" and Path(self.out_dir).exists():
            os.startfile(self.out_dir)
        elif self.items:
            os.startfile(self.items[0].path.parent)

    def _busy(self) -> bool:
        return self.worker is not None and self.worker.is_alive()

    def _refresh_buttons(self):
        busy = self._busy()
        pending = [i for i in self.items if i.status in ("waiting", "error", "cancelled")]
        self.btn_go.set_text("Otkaži" if busy else "Konvertuj")
        self.btn_go.set_enabled(busy or bool(pending))
        self.btn_clear.set_enabled(not busy and bool(self.items))
        self.btn_folder.set_enabled(bool(self.items))
        if self.items:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.55, anchor="center")

    # ------------------------------------------------------------------ konverzija

    def _start_or_cancel(self):
        if self._busy():
            self.cancel = True
            self.status.configure(text="Otkazujem…")
            if self.session:
                self.session.kill_all()
            return
        todo = [i for i in self.items if i.status in ("waiting", "error", "cancelled")]
        if not todo:
            return
        out_dir = None
        if self.out_mode.get() == "custom":
            out_dir = Path(self.out_dir)
            if not out_dir.exists():
                messagebox.showerror("Fascikla ne postoji", f"Fascikla „{out_dir}“ ne postoji. Izaberi drugu.")
                return
        for it in todo:
            it.status, it.message, it.result = "waiting", "", None
            self._update_row(it)
        self.cancel = False
        self.progress.configure(maximum=len(todo), value=0)
        self.detail.configure(text="")
        self.worker = threading.Thread(target=self._work, args=(todo, out_dir, self.ppt_mode), daemon=True)
        self.worker.start()
        self._refresh_buttons()

    def _work(self, todo: list[Item], out_dir: Path | None, ppt_mode: str):
        post = self.events.put
        session = cv.OfficeSession().__enter__()
        self.session = session
        try:
            for n, it in enumerate(todo, start=1):
                if self.cancel:
                    post(("cancelled", it))
                    continue
                if session.killed:  # prethodni fajl je prekinut: kreni sa svežim Office-om
                    session.__exit__(None, None, None)
                    session = cv.OfficeSession().__enter__()
                    self.session = session
                self.dialog_message = None
                self.started_at = time.time()
                post(("start", it, n, len(todo)))
                try:
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)))
                    post(("done", it, dst))
                except Exception as e:
                    if self.cancel:
                        post(("cancelled", it))
                    else:
                        msg = self.dialog_message or str(e) or e.__class__.__name__
                        post(("error", it, msg))
                finally:
                    self.started_at = None
        finally:
            session.__exit__(None, None, None)
            self.session = None
            post(("finished",))

    def _watchdog(self):
        """Office ponekad otvori dijalog (licenca, prijava…) koji se ne vidi i čeka zauvek."""
        started, session = self.started_at, self.session
        if started is None or session is None or session.killed:
            return
        elapsed = time.time() - started
        if elapsed > HARD_TIMEOUT:
            self.dialog_message = "Konverzija je trajala predugo pa je prekinuta."
            session.kill_all()
        elif elapsed > DIALOG_CHECK_AFTER and time.time() - self.last_dialog_check > 2:
            self.last_dialog_check = time.time()
            try:
                dialogs = session.blocking_dialogs()
            except Exception:
                dialogs = []
            if dialogs:
                self.dialog_message = cv.explain_dialog(*dialogs[0])
                session.kill_all()

    def _poll(self):
        self._watchdog()
        try:
            while True:
                ev = self.events.get_nowait()
                kind, it = ev[0], (ev[1] if len(ev) > 1 else None)
                if kind == "start":
                    it.status, it.message = "working", "Konvertujem…"
                    self.status.configure(text=f"Konvertujem {ev[2]} od {ev[3]}: {it.path.name}")
                    self.tree.see(it.iid)
                elif kind == "page":
                    it.message = f"Strana {ev[2]} od {ev[3]}…"
                elif kind == "done":
                    it.status, it.result, it.message = "done", ev[2], ""
                    self.last_result = ev[2]
                    self.progress["value"] = float(self.progress["value"]) + 1  # step() bi se vratio na 0
                elif kind == "error":
                    it.status, it.message = "error", ev[2]
                    self.progress["value"] = float(self.progress["value"]) + 1  # step() bi se vratio na 0
                elif kind == "cancelled":
                    it.status = "cancelled"
                elif kind == "finished":
                    self._finished()
                if it is not None:
                    self._update_row(it)
        except queue.Empty:
            pass
        self.root.after(150, self._poll)

    def _finished(self):
        self.worker = None
        done = sum(i.status == "done" for i in self.items)
        errors = [i for i in self.items if i.status == "error"]
        if self.cancel:
            text = "Otkazano."
        elif errors:
            text = f"Završeno: {done} uspešno, {len(errors)} sa greškom. Klikni na red sa greškom za detalje."
            self.tree.selection_set(errors[0].iid)
        else:
            text = f"Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl."
        self.status.configure(text=text)
        self._refresh_buttons()
        self._show_detail()

    def _on_close(self):
        if self._busy():
            if not messagebox.askyesno("Konverzija u toku", "Konverzija još traje. Da prekinem i zatvorim?"):
                return
            self.cancel = True
            if self.session:
                self.session.kill_all()
        self._save()
        self.root.destroy()


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # oštar tekst na ekranima sa skaliranjem
    except Exception:
        pass
    global TkinterDnD
    try:
        root = TkinterDnD.Tk() if TkinterDnD else tk.Tk()
    except Exception:  # tkdnd se nije učitao (npr. nekompatibilan Tcl): radi bez prevlačenja
        TkinterDnD = None
        root = tk.Tk()
    setup_display(root)
    icon = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "ikona.ico"
    if icon.exists():
        try:
            root.iconbitmap(default=str(icon))
        except tk.TclError:
            pass
    app = App(root)
    args = sys.argv[1:]
    if args[:1] == ["--samotest"]:  # --samotest <log> <word|pptx|xlsx> fajlovi…: za proveru zapakovane aplikacije
        root.after(500, lambda: _self_test(root, app, Path(args[1]), args[2], args[3:]))
    elif args:  # fajlovi prevučeni na prečicu ili poslati kroz „Pošalji u“
        root.after(300, lambda: app._add_paths(args))
    root.mainloop()


def _self_test(root, app, log: Path, target: str, files: list[str]):
    app.segment.select(target)
    app._add_paths(files)
    app._start_or_cancel()

    def wait():
        if app.worker is not None:  # postaje None tek kad se obradi i poslednji događaj
            root.after(300, wait)
            return
        lines = [f"{it.path.name} -> {it.status} {it.result.name if it.result else ''} {it.message}"
                 for it in app.items]
        log.write_text("\n".join(lines + ["STATUS: " + app.status.cget("text"), "DND: " + str(bool(TkinterDnD))]),
                       encoding="utf-8")
        root.destroy()

    wait()


if __name__ == "__main__":
    main()
