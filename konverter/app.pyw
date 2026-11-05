"""Konverter fajlova — PDF ⇄ Word / PowerPoint / Excel / slike.

Pokretanje: dvoklik na „Pokreni konverter.bat“ ili `pyw app.pyw`.
Konverzija ide kroz batch_runner (Office redom u jednoj sesiji, ostalo u pomoćnim procesima).
"""

from __future__ import annotations

import ctypes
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
import applog  # noqa: E402
import batch_runner  # noqa: E402
import cli  # noqa: E402
import converter as cv  # noqa: E402
import history  # noqa: E402
import output_options as oo  # noqa: E402
import page_range as pr  # noqa: E402
import pdf_password  # noqa: E402
import single_instance  # noqa: E402
import ui_common as ui  # noqa: E402
from applog import log  # noqa: E402
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402
import i18n  # noqa: E402
from i18n import t, tn  # noqa: E402

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # bez drag & drop-a aplikacija i dalje radi preko dugmeta
    TkinterDnD = None

AUTOSTART_DELAY = 700       # ms bez novih fajlova iz Explorera pre nego što --odmah krene
RETRY = ("waiting", "error", "cancelled", "skipped")   # stanja koja „Konvertuj“ (ponovo) obrađuje


@dataclass
class Item:
    path: Path
    target: str
    iid: str = ""
    status: str = "waiting"   # waiting | working | done | error | cancelled | skipped
    result: Path | None = None
    message: str = ""
    trace: str = ""                 # traceback greške (za detalje greške)
    pages: str = ""                 # izabrane strane, "" = sve
    image_fmt: str | None = None    # PDF → slike: png | jpg (iz komandne linije)
    started: float | None = None    # početak konverzije, za trajanje u istoriji


class _PasswordPrompt:
    """ask_password za converter.convert: pita kroz dijalog u glavnom thread-u. Lozinka sa
    „Primeni na sve preostale fajlove“ važi do kraja serije (shared), nigde se ne čuva."""

    def __init__(self, app: "App", item: Item, shared: dict):
        self.app, self.item, self.shared = app, item, shared

    @property
    def known(self) -> str | None:
        return self.shared.get("password")

    def __call__(self, error: str | None) -> str | None:
        if self.app.self_test:  # samotest: nema ko da kuca (lozinka ide kroz --lozinka)
            return None
        from password_dialog import ask_from_thread

        password, apply_all = ask_from_thread(self.app.events.put, self.item.path.name, error,
                                              self.shared.get("apply_all", False),
                                              cancelled=self.app.cancel_event.is_set)
        self.shared["apply_all"] = apply_all
        if password and apply_all:
            self.shared["password"] = password
        return password


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.items: list[Item] = []
        self.events: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.cancel = False
        self.cancel_event = threading.Event()
        self.last_result: Path | None = None
        self.autostart_job = None
        self.autostart_pending = False
        self.self_test = False                 # --samotest: bez pitanja i bez upisa podešavanja
        self.test_password: str | None = None  # --lozinka u --samotest režimu
        self.out_opts = oo.OutputOptions()
        self.batch_results: list[Path] = []

        s = load_settings()
        self.pdf_target = s.get("pdf_target", cv.WORD)
        if self.pdf_target not in (cv.WORD, cv.PPT, cv.EXCEL):  # „Slike“ dobijaju svoje dugme u koraku 2
            self.pdf_target = cv.WORD
        self.ppt_mode = s.get("ppt_mode", cv.PPT_EDITABLE)
        self.out_mode = tk.StringVar(value=s.get("out_mode", "same"))
        self.out_dir = s.get("out_dir", str(Path.home() / "Documents"))

        root.title(t("Konverter fajlova"))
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
        tk.Label(head, text=t("Konverter fajlova"), font=(ui.FONT_TITLE, 18), bg=C["bg"], fg=C["text"]).pack(anchor="w")
        tk.Label(head, text=t("PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru"),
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
        tk.Label(opts, text=t("PDF pretvori u:"), font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        self.segment = Segmented(opts, [(cv.WORD, "Word"), (cv.PPT, "PowerPoint"), (cv.EXCEL, "Excel")],
                                 self.pdf_target, self._on_target_change)
        self.segment.pack(side="left", padx=(px(10), 0))
        # Samo za PowerPoint: izmenjivi elementi ili verne slike strana
        self.ppt_box = tk.Frame(opts, bg=C["bg"])
        tk.Label(self.ppt_box, text=t("Slajdovi:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left", padx=(px(22), 0))
        self.ppt_seg = Segmented(self.ppt_box, [(cv.PPT_EDITABLE, t("Izmenjivi")), (cv.PPT_IMAGES, t("Kao slike"))],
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
        self.tree.heading("file", text=t("FAJL"), anchor="w")
        self.tree.heading("conv", text=t("KONVERZIJA"), anchor="w")
        self.tree.heading("status", text=t("STATUS"), anchor="w")
        self.tree.column("file", width=px(280), anchor="w")
        self.tree.column("conv", width=px(160), anchor="w", stretch=False)
        self.tree.column("status", width=px(300), anchor="w")
        self.tree.tag_configure("done", foreground=C["ok"])
        self.tree.tag_configure("error", foreground=C["err"])
        self.tree.tag_configure("working", foreground=C["work"])
        self.tree.tag_configure("cancelled", foreground=C["muted"])
        self.tree.tag_configure("skipped", foreground=C["muted"])
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview, style="K.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
        sb.pack(side="right", fill="y")
        self.empty = tk.Label(card, text=t("Još nema fajlova. Prevuci ih gore ili klikni na polje."),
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
        tk.Label(out, text=t("Sačuvaj:"), font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        for val, txt in (("same", t("pored originala")), ("custom", t("u fasciklu"))):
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
        self.status = tk.Label(left, text=t("Spremno."), font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"], anchor="w")
        self.status.pack(fill="x")
        self.progress = ttk.Progressbar(left, style="K.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", pady=(px(6), 0), padx=(0, px(20)))

        self.btn_go = FlatButton(bottom, t("Konvertuj"), self._start_or_cancel, primary=True)
        self.btn_go.pack(side="right")
        self.btn_folder = FlatButton(bottom, t("Otvori fasciklu"), self._open_folder)
        self.btn_folder.pack(side="right", padx=(0, px(8)))
        self.btn_clear = FlatButton(bottom, t("Očisti listu"), self._clear)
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
        cnv.create_text(w / 2, cy + px(6), text=t("Prevuci fajlove ovde ili klikni da ih izabereš"),
                        font=(ui.FONT, 11, "bold"), fill=C["text"])
        cnv.create_text(w / 2, cy + px(30), text=t("PDF · Word · PowerPoint · Excel  (može i cela fascikla)"),
                        font=(ui.FONT, 9), fill=C["muted"])

    @staticmethod
    def _round_rect(cnv, x1, y1, x2, y2, r, **kw):
        pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
               x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return cnv.create_polygon(pts, smooth=True, **kw)

    def _update_hint(self):
        hints = {
            cv.WORD: t("Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš."),
            cv.EXCEL: t("Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“)."),
        }
        if self.ppt_mode == cv.PPT_EDITABLE:
            hints[cv.PPT] = t("Tekst, oblici, strelice i tabele postaju pravi PowerPoint elementi koje možeš da menjaš; "
                             "slike i prelivi ostaju slike.")
        else:
            hints[cv.PPT] = t("Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati.")
        if self.pdf_target == cv.PPT:
            self.ppt_box.pack(side="left")
        else:
            self.ppt_box.pack_forget()
        hints[cv.IMAGES] = t("Svaka strana PDF-a postaje posebna slika (ime_str-001.png …) u izabranoj rezoluciji.")
        self.hint.configure(text=hints.get(self.pdf_target, "") + "   "
                            + t("Word, PowerPoint i Excel fajlovi uvek idu u PDF."))

    def _update_out_label(self):
        d = self.out_dir
        short = d if len(d) < 60 else "…" + d[-57:]
        self.out_label.configure(text=short)

    # ------------------------------------------------------------------ akcije

    def _pick_files(self):
        if self._busy():
            return
        files = filedialog.askopenfilenames(
            title=t("Izaberi fajlove"),
            filetypes=[(t("Podržani fajlovi"), " ".join(f"*{e}" for e in sorted(cv.SUPPORTED_EXT))),
                       ("PDF", "*.pdf"), ("Word", "*.docx *.doc *.rtf *.odt"),
                       ("PowerPoint", "*.pptx *.ppt *.odp"), ("Excel", "*.xlsx *.xls *.xlsm *.csv *.ods")],
        )
        self._add_paths(files)

    def _on_drop(self, event):
        self._draw_drop(False)
        if not self._busy():
            self._add_paths(self.root.tk.splitlist(event.data))
        return event.action

    def _add_paths(self, paths, opts: cli.Options | None = None, pages: str = ""):
        """opts: cilj iz komandne linije (--u) po fajlu; pages: strane za nove stavke."""
        known = {it.path for it in self.items}
        skipped = 0
        for p in paths:
            p = Path(p)
            candidates = sorted(x for x in p.rglob("*") if x.is_file()) if p.is_dir() else [p]
            for f in candidates:
                if f.name.startswith("~$"):
                    continue  # Office-ovi privremeni fajlovi
                target = opts.target_for(f, self.pdf_target) if opts else cv.target_for(f, self.pdf_target)
                if target is None:
                    skipped += not p.is_dir()
                    continue
                f = f.resolve()
                if f in known:
                    continue
                it = Item(path=f, target=target, pages=self._normalized(pages))
                if target in cli.IMAGE_TARGETS:  # „u slike (PNG)“ iz menija → cilj „Slike“ u tom formatu
                    it.image_fmt, it.target = target, cv.IMAGES
                it.iid = self.tree.insert("", "end", values=self._row(it))
                self.items.append(it)
                known.add(f)
        if skipped:
            self.status.configure(text=tn(skipped, "Preskočen je {n} nepodržan fajl.", "Preskočena su {n} nepodržana fajla.",
                                         "Preskočeno je {n} nepodržanih fajlova."))
        self._refresh_buttons()

    @staticmethod
    def _normalized(pages: str) -> str:
        """„8,1-3“ → „1-3, 8“; neispravan tekst ostaje kakav jeste (greška stiže pri pokretanju)."""
        try:
            return pr.normalize(pages) if pages else ""
        except ValueError:
            return pages

    def _row(self, it: Item):
        label = lambda key: t(cv.TARGET_LABELS[key]) if key in cv.TARGET_LABELS else key.upper()
        conv = f"{label(cv.kind_of(it.path))}  →  {label(it.target)}"
        if it.image_fmt:
            conv += f" ({it.image_fmt.upper()})"
        status = {
            "waiting": t("Čeka"),
            "working": it.message or t("Konvertujem…"),
            "done": t("✓ Gotovo — {name}", name=it.result.name) if it.result else t("✓ Gotovo"),
            "error": f"✕ {it.message}",
            "cancelled": t("Otkazano"),
            "skipped": t("Preskočeno — {name} već postoji", name=it.message) if it.message else t("Preskočeno"),
        }[it.status]
        return (it.path.name, conv, status)

    def _update_row(self, it: Item):
        self.tree.item(it.iid, values=self._row(it), tags=(it.status,))

    def _on_target_change(self, key):
        self.pdf_target = key
        self._update_hint()
        for it in self.items:
            if cv.kind_of(it.path) == cv.PDF and it.status in RETRY + ("done",):
                if it.target != key:
                    it.target, it.status, it.result, it.message, it.image_fmt = key, "waiting", None, "", None
                self._update_row(it)
        self._save()
        self._refresh_buttons()

    def _on_ppt_mode_change(self, mode):
        self.ppt_mode = mode
        self._update_hint()
        for it in self.items:  # već konvertovani PDF → PowerPoint mogu ponovo, u novom režimu
            if it.target == cv.PPT and it.status in ("done", "error", "cancelled", "skipped"):
                it.status, it.result, it.message = "waiting", None, ""
                self._update_row(it)
        self._save()
        self._refresh_buttons()

    def _pick_out_dir(self):
        d = filedialog.askdirectory(title=t("Gde da sačuvam konvertovane fajlove?"), initialdir=self.out_dir)
        if d:
            self.out_dir = str(Path(d))
            self.out_mode.set("custom")
            self._update_out_label()
            self._save()

    def _save(self):
        if self.self_test:  # samotest ne sme da menja prava podešavanja korisnika
            return
        # Spaja sa postojećim: ostali ključevi (jezik, izlaz_*, ocr_*, istorija_*…) ostaju
        save_settings({**load_settings(), "pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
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
        self.status.configure(text=t("Spremno."))
        self._refresh_buttons()

    def _selected_item(self) -> Item | None:
        sel = self.tree.selection()
        return next((i for i in self.items if sel and i.iid == sel[0]), None)

    def _show_detail(self, _=None):
        it = self._selected_item()
        if it and it.status == "error":
            self.detail.configure(text=f"{it.path.name}: {it.message}", fg=C["err"])
        elif it and it.result:
            self.detail.configure(text=t("Sačuvano: {path}   (dvoklik otvara fajl)", path=it.result), fg=C["muted"])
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
        pending = [i for i in self.items if i.status in RETRY]
        self.btn_go.set_text(t("Otkaži") if busy else t("Konvertuj"))
        self.btn_go.set_enabled(busy or bool(pending))
        self.btn_clear.set_enabled(not busy and bool(self.items))
        self.btn_folder.set_enabled(bool(self.items))
        if self.items:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.55, anchor="center")

    # ------------------------------------------------------------------ komandna linija / druga instanca

    def open_request(self, opts: cli.Options):
        """Fajlovi iz komandne linije ili od druge instance (desni klik u Exploreru)."""
        self._add_paths([str(f) for f in opts.files], opts)
        if opts.now:
            self._schedule_autostart()

    def _schedule_autostart(self):
        # Explorer pokreće po jedan proces po fajlu: sačekaj da stignu svi pa kreni jednom
        if self.autostart_job:
            self.root.after_cancel(self.autostart_job)
        self.autostart_job = self.root.after(AUTOSTART_DELAY, self._autostart)

    def _autostart(self):
        self.autostart_job = None
        if self._busy():
            self.autostart_pending = True   # krenuće čim se završi tekuća konverzija
        else:
            self._start_or_cancel()

    def _bring_to_front(self):
        r = self.root
        r.deiconify()
        r.lift()
        r.attributes("-topmost", True)
        r.after(300, lambda: r.attributes("-topmost", False))
        r.focus_force()

    # ------------------------------------------------------------------ konverzija

    def _start_or_cancel(self, settings: dict | None = None):
        """settings: podešavanja samo za ovu seriju (samotest); inače se čitaju iz fajla."""
        if self._busy():
            self.cancel = True
            self.cancel_event.set()   # batch_runner gasi Office i pomoćne procese
            self.status.configure(text=t("Otkazujem…"))
            return
        todo = [i for i in self.items if i.status in RETRY]
        if not todo:
            return
        out_dir = None
        if self.out_mode.get() == "custom":
            out_dir = Path(self.out_dir)
            if not out_dir.exists():
                messagebox.showerror(t("Fascikla ne postoji"), t("Fascikla „{path}“ ne postoji. Izaberi drugu.", path=out_dir))
                return
        for it in todo:  # pogrešno upisane strane: greška odmah, bez pokretanja konverzije
            err = pr.check(it.pages)
            if err:
                it.status, it.message, it.result, it.trace = "error", err, None, ""
                self._update_row(it)
        todo = [i for i in todo if i.status != "error"]
        if not todo:
            self._finished()
            return
        for it in todo:
            it.status, it.message, it.result, it.trace, it.started = "waiting", "", None, "", None
            self._update_row(it)
        self.cancel = False
        self.cancel_event = threading.Event()
        self.progress.configure(maximum=len(todo), value=0)
        self.detail.configure(text="")
        s = settings if settings is not None else load_settings()
        self.out_opts = oo.OutputOptions.from_settings(s)
        self.batch_results = []
        image_opts = self._image_opts(s)
        merge = bool(s.get("slike_merge", True))
        opts = self._batch_options(s, todo, out_dir, image_opts)
        self.worker = threading.Thread(target=self._run_batch, args=(todo, opts, out_dir, image_opts, merge),
                                       daemon=True)
        self.worker.start()
        self._refresh_buttons()

    @staticmethod
    def _image_opts(s: dict) -> dict:
        import images

        fmt = s.get("slike_fmt", images.FMT_PNG)
        page = s.get("slike_page", images.PAGE_FIT)
        try:
            dpi = int(s.get("slike_dpi", 150))
        except (TypeError, ValueError):
            dpi = 150
        return {"fmt": fmt if fmt in (images.FMT_PNG, images.FMT_JPG) else images.FMT_PNG,
                "dpi": dpi if 36 <= dpi <= 1200 else 150,
                "page": page if page in (images.PAGE_FIT, images.PAGE_A4, images.PAGE_LETTER) else images.PAGE_FIT}

    def _batch_options(self, s: dict, todo: list[Item], out_dir: Path | None, image_opts: dict) -> batch_runner.Options:
        """Opcije iz podešavanja (sa podrazumevanim vrednostima) za batch_runner i converter.convert."""
        excel_mode = s.get("excel_mode", "sheets")
        kwargs = {
            "ocr_enabled": bool(s.get("ocr_ukljucen", True)),
            "ocr_lang": s.get("ocr_jezik") or None,
            "image_opts": image_opts,
            "excel_one_sheet": excel_mode == "one",
            "slide_size": s.get("powerpoint_slide_size", cv.SLIDE_SIZE_AUTO),
            "opts": self.out_opts,
            "reserved": set(),
        }
        if self.out_opts.conflict == "pitaj":  # pitanje ne može u drugi proces: ta serija ide redom
            kwargs["ask"] = oo.remembering(self._ask_conflict)
        index = {id(it): n for n, it in enumerate(todo, start=1)}
        shared: dict = {}   # lozinka sa „Primeni na sve preostale fajlove“, samo za ovu seriju

        def item_kwargs(it: Item) -> dict:
            kw = {"pages": it.pages, "n": index.get(id(it), 1)}
            if it.image_fmt:
                kw["image_opts"] = {**image_opts, "fmt": it.image_fmt}
            if self.test_password is not None:
                kw["password"] = self.test_password
            elif pdf_password.is_encrypted(it.path):  # samo šifrovani fajlovi idu u glavnu traku
                kw["ask_password"] = _PasswordPrompt(self, it, shared)
            return kw

        try:
            workers = max(0, int(s.get("brzina_procesi", 0)))
        except (TypeError, ValueError):
            workers = 0
        return batch_runner.Options(out_dir=out_dir, ppt_mode=self.ppt_mode, convert_kwargs=kwargs,
                                    item_kwargs=item_kwargs, event_kwargs={"ocr_progress": "ocr"},
                                    workers=workers, prepare=self._prepare_excel if excel_mode == "pick" else None)

    def _run_batch(self, todo: list[Item], opts: batch_runner.Options, out_dir, image_opts: dict, merge: bool):
        """Radni thread: slike se po želji spajaju u jedan PDF, ostalo ide kroz batch_runner."""
        post = self.events.put
        imgs = [i for i in todo if cv.kind_of(i.path) == cv.IMAGE] if merge else []
        if len(imgs) > 1:  # sve slike → jedan PDF, redom kao u listi
            todo = [i for i in todo if i not in imgs]
            for n, it in enumerate(imgs, start=1):
                post(("start", it, n, len(imgs)))
            try:
                dst = cv.merge_images([i.path for i in imgs], out_dir, image_opts=image_opts,
                                      progress=lambda d, total: post(("page", imgs[0], d, total)))
                for it in imgs:
                    post(("done", it, dst))
            except Exception as e:
                log.exception("Spajanje slika nije uspelo")
                for it in imgs:
                    post(("error", it, str(e) or e.__class__.__name__, ""))
        batch_runner.run(todo, opts, post, self.cancel_event)

    def _ask_conflict(self, path: Path):
        """„Fajl već postoji“ (izlaz_sukob = pitaj): dijalog u glavnom thread-u."""
        if self.self_test:
            return "broj", False
        import settings_dialog

        return settings_dialog.ask_conflict_from_thread(self.events.put, path, cancelled=self.cancel_event.is_set)

    def _prepare_excel(self, it: Item, emit) -> dict | None:
        """excel_mode = pick: pre izvoza korisnik bira tabele. None = fajl se preskače (Otkazano)."""
        if it.target != cv.EXCEL or not pr.is_all(it.pages) or self.self_test:
            return {}   # sa izabranim stranama indeksi tabela ne bi odgovarali
        import pdf_excel

        try:
            tables = pdf_excel.list_tables(it.path)
        except Exception:  # šifrovan ili oštećen PDF: pravu grešku javlja konverzija
            return {}
        if len(tables) <= 1:
            return {}
        answer, ready = {}, threading.Event()
        emit(("pick", it, tables, answer, ready))
        while not ready.wait(0.2):
            if self.cancel_event.is_set():
                return None
        if not answer.get("result"):
            return None
        return {"excel_selected": answer["result"][0], "excel_one_sheet": answer["result"][1]}

    def _poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                if ev[0] in ("password", "izlaz_sukob"):  # zahtev pozadinskog thread-a, ne stavka
                    if self.cancel:
                        ev[1].cancel()
                    else:
                        ev[1].show(self.root)   # modalni dijalog; pozadinski thread čeka odgovor
                    continue
                if ev[0] == "forwarded":  # ("forwarded", None, [single_instance.Forwarded…])
                    self._bring_to_front()
                    for opts in cli.parse_forwarded(ev[2]):
                        self.open_request(opts)
                    continue
                self._handle_event(ev)
        except queue.Empty:
            pass
        except Exception:
            log.exception("Greška u obradi događaja")
            raise
        finally:
            self.root.after(150, self._poll)

    def _handle_event(self, ev):
        kind, it = ev[0], (ev[1] if len(ev) > 1 else None)
        if kind == "start":
            it.status, it.message, it.started = "working", t("Konvertujem…"), time.time()
            self.status.configure(text=t("Konvertujem {n} od {total}: {name}", n=ev[2], total=ev[3], name=it.path.name))
            self.tree.see(it.iid)
        elif kind == "page":
            it.message = t("Strana {page} od {total}…", page=ev[2], total=ev[3])
        elif kind == "ocr":
            import ocr_ui

            it.message = ocr_ui.progress_text(ev[2], ev[3])
        elif kind == "pick":
            self._pick_tables(ev)
        elif kind == "done":
            it.status, it.result, it.message = "done", ev[2], ""
            self.last_result = ev[2]
            self.batch_results.append(ev[2])
            self.progress["value"] = float(self.progress["value"]) + 1  # step() bi se vratio na 0
            self._record(it, history.DONE, result=ev[2])
        elif kind == "error":
            it.status, it.message = "error", ev[2]
            it.trace = ev[3] if len(ev) > 3 else ""
            self.progress["value"] = float(self.progress["value"]) + 1
            self._record(it, history.ERROR, error=ev[2])
        elif kind == "skipped":
            it.status, it.message = "skipped", ev[2]
            self.progress["value"] = float(self.progress["value"]) + 1
        elif kind == "cancelled":
            it.status = "cancelled"
            if it.started:  # otkazan usred rada; oni koji nisu ni počeli se ne beleže
                self._record(it, history.CANCELLED)
        elif kind == "finished":
            self._finished()
        if it is not None:
            self._update_row(it)

    def _pick_tables(self, ev):
        _, it, tables, answer, ready = ev
        try:
            import table_picker

            excel_one_sheet = bool(load_settings().get("excel_one_sheet", False))
            answer["result"] = table_picker.pick_tables(self.root, tables, title=it.path.name,
                                                        one_sheet=excel_one_sheet)
            if answer["result"] and not self.self_test:
                save_settings({**load_settings(), "excel_one_sheet": bool(answer["result"][1])})
        finally:
            ready.set()  # radni thread ne sme da ostane da čeka

    def _record(self, it: Item, status: str, result=None, error: str | None = None):
        """Upis u istoriju konverzija (history nikad ne baca izuzetak)."""
        extra = {"strane": it.pages} if it.pages else {}
        history.record(it.path, it.target, status, result=result,
                       mode=self.ppt_mode if it.target == cv.PPT else None,
                       duration=round(time.time() - it.started, 2) if it.started else None, error=error, **extra)

    def _finished(self):
        self.worker = None
        done = sum(i.status == "done" for i in self.items)
        errors = [i for i in self.items if i.status == "error"]
        skipped = sum(i.status == "skipped" for i in self.items)
        if self.cancel:
            text = t("Otkazano.")
        elif errors:
            text = t("Završeno: {done} uspešno, {errors} sa greškom. Klikni na red sa greškom za detalje.",
                     done=done, errors=len(errors))
            self.tree.selection_set(errors[0].iid)
        else:
            text = t("Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl.", done=done)
        if skipped and not self.cancel:
            text += "  " + t("{n} preskočeno", n=skipped)
        self.status.configure(text=text)
        self._refresh_buttons()
        self._show_detail()
        if not self.cancel and self.batch_results and not self.self_test:
            try:
                oo.after_batch(self.batch_results, self.out_opts)
            except OSError:
                log.exception("Otvaranje rezultata nije uspelo")
        if self.autostart_pending:
            self.autostart_pending = False
            if not self.cancel:
                self.root.after(200, self._autostart)

    def _on_close(self):
        if self._busy():
            if not messagebox.askyesno(t("Konverzija u toku"), t("Konverzija još traje. Da prekinem i zatvorim?")):
                return
            self.cancel = True
            self.cancel_event.set()
            batch_runner.abort_all()   # odmah gasi Office i pomoćne procese ove serije
        self._save()
        single_instance.close()
        self.root.destroy()


def main():
    i18n.init()  # jezik iz podešavanja, pre prvog prozora i poruke
    applog.setup_logging()
    applog.install_excepthooks()          # greške pre nego što Tk postoji
    try:
        opts = cli.parse(sys.argv[1:])
    except cli.CliError as e:
        _cli_error(str(e))
        return
    if not opts.gui:  # --registruj-meni / --odjavi-meni (instaler): bez prozora
        sys.exit(cli.run_menu_command(opts))
    if opts.selftest is None and not single_instance.acquire_or_forward(sys.argv[1:]):
        return  # fajlovi su predati prozoru koji je već otvoren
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
    applog.install_excepthooks(root)      # + Tk callback-ovi i greške iz thread-ova
    log.info("Pokrenuto: %s", applog.system_info(root))
    icon = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "ikona.ico"
    if icon.exists():
        try:
            root.iconbitmap(default=str(icon))
        except tk.TclError:
            pass
    app = App(root)
    if opts.selftest:  # --samotest <log> <docx|pptx|xlsx|images> fajlovi…: provera zapakovane aplikacije
        st = opts.selftest
        app.self_test = True
        root.after(500, lambda: _self_test(root, app, st))
    else:
        single_instance.start_listener(lambda batch: app.events.put(("forwarded", None, batch)))
        if opts.files:  # prevučeno na prečicu, „Pošalji u“ ili desni klik u Exploreru
            root.after(300, lambda: app.open_request(opts))
    if load_settings().get("brzina_topli_proces", True):
        root.after(1500, batch_runner.warm_up)   # topao pomoćni proces: prva konverzija kreće odmah
    try:
        root.mainloop()
    finally:
        batch_runner.shutdown()
        single_instance.close()


def _cli_error(message: str):
    r = tk.Tk()
    r.withdraw()
    messagebox.showerror(t("Konverter fajlova"), message, parent=r)
    r.destroy()


def _self_test(root, app: App, st: cli.SelfTest):
    """Doda fajlove, konvertuje i upiše statuse u log (bez dijaloga i bez upisa podešavanja)."""
    app.test_password = st.password
    if st.target == cv.IMAGES:
        app.pdf_target = cv.IMAGES   # bez dugmeta u koraku 1; ne čuva se
        app._update_hint()
    else:
        app.segment.select(st.target)
    if st.mode and st.target == cv.PPT:
        app.ppt_seg.select(st.mode)
    s = load_settings()
    if st.mode and st.target == cv.EXCEL:
        s["excel_mode"] = st.mode
    s["slike_merge"] = st.merge
    app._add_paths(st.files, pages=st.pages)
    app._start_or_cancel(s)

    def wait():
        if app.worker is not None:  # postaje None tek kad se obradi i poslednji događaj
            root.after(300, wait)
            return
        lines = [f"{it.path.name} [{it.pages or 'sve'}] -> {it.status} {it.result.name if it.result else ''} "
                 f"{it.message}" for it in app.items]
        st.log.write_text("\n".join(lines + ["STATUS: " + app.status.cget("text"), "DND: " + str(bool(TkinterDnD)),
                                             f"ISTORIJA: {len(history.load())}"]), encoding="utf-8")
        root.destroy()

    wait()


if __name__ == "__main__":
    import multiprocessing

    multiprocessing.freeze_support()   # pre svega: pomoćni proces u zapakovanoj aplikaciji
    main()
