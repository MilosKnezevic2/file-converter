"""Konverter fajlova — PDF ⇄ Word / PowerPoint / Excel / slike.

Pokretanje: dvoklik na „Pokreni konverter.bat“ ili `pyw app.pyw`.
Konverzija ide kroz batch_runner (Office redom u jednoj sesiji, ostalo u pomoćnim procesima).
Ređe opcije su u prozoru „Podešavanja“; PDF alati, istorija i podešavanja su u traci gore desno.
"""

from __future__ import annotations

import ctypes
import functools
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
import account  # noqa: E402
import account_ui  # noqa: E402
import applog  # noqa: E402
import batch_runner  # noqa: E402
import cli  # noqa: E402
import converter as cv  # noqa: E402
import error_dialog  # noqa: E402
import history  # noqa: E402
import output_options as oo  # noqa: E402
import page_range as pr  # noqa: E402
import pdf_password  # noqa: E402
import preview  # noqa: E402
import settings_dialog  # noqa: E402
import settings_sections  # noqa: E402
import shortcuts  # noqa: E402
import single_instance  # noqa: E402
import theme  # noqa: E402
import ui_common as ui  # noqa: E402
import update_ui  # noqa: E402
import watch_folder as wf  # noqa: E402
import watch_ui  # noqa: E402
from applog import log  # noqa: E402
from page_range_ui import PagesCellEditor, PagesField  # noqa: E402
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402
import i18n  # noqa: E402
from i18n import t, tn  # noqa: E402

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:  # bez drag & drop-a aplikacija i dalje radi preko dugmeta
    TkinterDnD = None

AUTOSTART_DELAY = 700       # ms bez novih fajlova iz Explorera pre nego što --odmah krene
RETRY = ("waiting", "error", "cancelled", "skipped")   # stanja koja „Konvertuj“ (ponovo) obrađuje
FINISHED = ("done", "error", "cancelled", "skipped")   # posle promene opcije red ponovo čeka

# Segoe Fluent Icons / MDL2 Assets
ICON_TOOLS, ICON_HISTORY, ICON_SETTINGS, ICON_HELP = "", "", "", ""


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
    pages_custom: bool = False      # strane zadate baš za ovaj fajl (ne prate opšte polje)
    page_count: int | None = None   # poznat samo za PDF
    image_fmt: str | None = None    # PDF → slike: png | jpg (iz komandne linije ili pravila praćenja)
    started: float | None = None    # početak konverzije, za trajanje u istoriji
    out_dir: Path | None = None     # samo za praćenje fascikli: izlaz iz pravila
    watch_target: str | None = None  # cilj iz pravila praćenja; None = fajl nije iz praćenja
    quality: dict | None = None     # izveštaj kontrole kvaliteta (quality.assess)
    same_format: bool = False       # fajl je već u izabranom formatu (npr. Word u Word): preskače se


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


class _ToolButton(tk.Frame):
    """Diskretno dugme u zaglavlju: ikonica i tekst bez okvira; podloga se vidi samo pod mišem."""

    def __init__(self, master, glyph: str, text: str, command):
        super().__init__(master, bg=C["bg"], cursor="hand2")
        self.command = command
        self.icon = None
        if ui.ICON_FONT and glyph:
            self.icon = tk.Label(self, text=glyph, font=(ui.ICON_FONT, 11), bg=C["bg"], fg=C["muted"],
                                 cursor="hand2")
            self.icon.pack(side="left", padx=(px(8), 0 if text else px(8)), pady=px(6))
        if text or self.icon is None:
            self.text = tk.Label(self, text=text or "?", font=(ui.FONT, 9), bg=C["bg"], fg=C["text"], cursor="hand2")
            self.text.pack(side="left", padx=(px(6) if self.icon else px(10), px(10)), pady=px(6))
        for w in (self, *self.winfo_children()):
            w.bind("<Enter>", lambda e: self._paint(True))
            w.bind("<Leave>", lambda e: self.after_idle(self._leave))
            w.bind("<Button-1>", lambda e: self.command())

    def _leave(self):
        try:
            w = self.winfo_containing(*self.winfo_pointerxy())
        except (KeyError, tk.TclError):
            w = None
        self._paint(w is self or (w is not None and w.master is self))

    def _paint(self, hover: bool):
        bg = C["accent_soft"] if hover else C["bg"]
        for w in (self, *self.winfo_children()):
            w.configure(bg=bg)
        if self.icon is not None:
            self.icon.configure(fg=C["accent"] if hover else C["muted"])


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
        self.batch_ocr: tuple[bool, str | None] = (True, None)   # OCR uključen, jezik (za izbor tabela)
        self.tray = None                       # ikonica pored sata (--pozadina sa pystray-om)
        self.background = False
        self._quitting = False

        s = load_settings()
        self.pdf_target = s.get("pdf_target", cv.WORD)
        if self.pdf_target not in (cv.WORD, cv.PPT, cv.EXCEL, cv.IMAGES):
            self.pdf_target = cv.WORD
        self.ppt_mode = s.get("ppt_mode", cv.PPT_EDITABLE)
        if self.ppt_mode not in cv.PPT_MODES:
            self.ppt_mode = cv.PPT_EDITABLE
        self.word_mode = s.get("word_mode", cv.WORD_AUTO)
        if self.word_mode not in cv.WORD_MODES:
            self.word_mode = cv.WORD_AUTO
        self.excel_mode = s.get("excel_mode", "sheets")
        if self.excel_mode not in ("sheets", "one", "pick"):
            self.excel_mode = "sheets"
        img = self._image_opts(s)
        self.img_fmt, self.img_dpi, self.img_page = img["fmt"], img["dpi"], img["page"]
        self.img_merge = tk.BooleanVar(value=bool(s.get("slike_merge", True)))
        # „Rasporedi na papiru…“: (putanje slika redom, raspored); briše se kad se lista promeni
        self.img_layout: tuple[tuple[str, ...], object] | None = None
        self.layout_pending: tuple[list[Item], object] | None = None   # „Napravi PDF“ dok je trajala druga serija
        self.out_mode = tk.StringVar(value=s.get("out_mode", "same"))
        self.out_dir = s.get("out_dir", str(Path.home() / "Documents"))
        self.lang_choice = i18n.choice_from(s)

        # Praćenje fascikli: stanje pored podešavanja (testovi preusmeravaju oba)
        self.watcher = wf.Watcher(enqueue=lambda p, tg, od: self.events.put(("pracenje", p, tg, od)),
                                  state_file=ui.SETTINGS_FILE.parent / "pracenje.json")
        settings_sections.register()
        settings_dialog.register_section(t("Praćenje fascikli"), watch_ui.WatchSection)
        settings_dialog.register_section(t("Ažuriranje"),
                                         update_ui.section_factory(self._quit_for_update, self._update_blocker))
        if account.required() or account.signed_in():
            settings_dialog.register_section(t("Nalog"), account_ui.section_factory(self.quit_app))
        settings_sections.register_last()

        root.title(t("Konverter fajlova"))
        root.configure(bg=C["bg"])
        w, h = min(px(900), int(root.winfo_screenwidth() * 0.9)), min(px(760), int(root.winfo_screenheight() * 0.88))
        root.geometry(f"{w}x{h}+{(root.winfo_screenwidth() - w) // 2}+{max(0, (root.winfo_screenheight() - h) // 2 - px(20))}")
        root.minsize(px(780), px(620))   # najduži red (španski: „Convertir los archivos a:“ + 5 formata)
        self._build()
        self.shortcuts = self.shortcut_actions()
        shortcuts.bind_shortcuts(root, self.shortcuts)
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.after(150, self._poll)
        root.after(1000, self._apply_watch)

    # ------------------------------------------------------------------ UI

    def _build(self):
        r = self.root
        wrap = tk.Frame(r, bg=C["bg"], padx=px(24), pady=px(18))
        wrap.pack(fill="both", expand=True)

        # Zaglavlje: naslov levo, traka sa prozorima desno
        head = tk.Frame(wrap, bg=C["bg"])
        head.pack(fill="x")
        head.columnconfigure(0, weight=1)
        tk.Label(head, text=t("Konverter fajlova"), font=(ui.FONT_TITLE, 18), bg=C["bg"],
                 fg=C["text"]).grid(row=0, column=0, sticky="w")
        bar = tk.Frame(head, bg=C["bg"])
        bar.grid(row=0, column=1, sticky="e")
        self.btn_tools = _ToolButton(bar, ICON_TOOLS, t("PDF alati"), self._open_tools)
        self.btn_history = _ToolButton(bar, ICON_HISTORY, t("Istorija"), self._open_history)
        self.btn_settings = _ToolButton(bar, ICON_SETTINGS, t("Podešavanja"), self._open_settings)
        self.btn_help = _ToolButton(bar, ICON_HELP, "", self._show_shortcuts)
        for b in (self.btn_tools, self.btn_history, self.btn_settings, self.btn_help):
            b.pack(side="left", padx=(px(2), 0))
        tk.Label(head, text=t("PDF ⇄ Word · PowerPoint · Excel · slike  —  sve se radi lokalno, na tvom računaru"),
                 font=(ui.FONT, 10), bg=C["bg"], fg=C["muted"]).grid(row=1, column=0, columnspan=2, sticky="w",
                                                                     pady=(px(2), 0))

        # Zona za prevlačenje
        self.drop = tk.Canvas(wrap, height=px(112), bg=C["bg"], highlightthickness=0, cursor="hand2")
        self.drop.pack(fill="x", pady=(px(14), px(14)))
        self.drop.bind("<Configure>", lambda e: self._draw_drop(False))
        self.drop.bind("<Button-1>", lambda e: self._pick_files())
        if TkinterDnD:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<DropEnter>>", lambda e: (self._draw_drop(True), e.action)[1])
            self.drop.dnd_bind("<<DropLeave>>", lambda e: (self._draw_drop(False), e.action)[1])
            self.drop.dnd_bind("<<Drop>>", self._on_drop)

        # Cilj levo (svi fajlovi u izabrani format), strane desno (poruka polja raste ulevo)
        opts = tk.Frame(wrap, bg=C["bg"])
        opts.pack(fill="x")
        self.target_label = tk.Label(opts, text=t("Konvertuj fajl u:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                                     fg=C["text"])
        self.target_label.pack(side="left")
        self.segment = Segmented(opts, [(cv.WORD, "Word"), (cv.PPT, "PowerPoint"), (cv.EXCEL, "Excel"),
                                        (cv.PDF, "PDF"), (cv.IMAGES, t("Slike"))], self.pdf_target,
                                 self._on_target_change)
        self.segment.pack(side="left", padx=(px(10), 0))
        self.pages_msg = tk.Label(opts, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="e")
        self.pages_error: str | None = None
        self.pages_field = PagesField(opts, on_change=self._on_pages_change, width=10, msg=self.pages_msg,
                                      on_paint=self._on_pages_paint)
        self.pages_field.pack(side="right")
        self.pages_msg.pack(side="right", fill="x", expand=True, padx=(px(12), px(8)))

        # Dodatne opcije izabranog cilja (red se vidi samo kad ih cilj ima)
        self.ctx = tk.Frame(wrap, bg=C["bg"])
        self.ppt_box = self._option_box(t("Slajdovi:"))
        self.ppt_seg = Segmented(self.ppt_box, [(cv.PPT_EDITABLE, t("Izmenjivi")), (cv.PPT_EXACT, t("Verni izgled")),
                                                (cv.PPT_IMAGES, t("Kao slike"))],
                                 self.ppt_mode, self._on_ppt_mode_change)
        self.ppt_seg.pack(side="left", padx=(px(10), 0))
        self.word_box = self._option_box(t("Izgled:"))
        self.word_seg = Segmented(self.word_box, [(cv.WORD_AUTO, t("Automatski")), (cv.WORD_FLOW, t("Tok teksta")),
                                                  (cv.WORD_EXACT, t("Verni izgled"))],
                                  self.word_mode, self._on_word_mode_change)
        self.word_seg.pack(side="left", padx=(px(10), 0))
        self.excel_box = self._option_box(t("Tabele:"))
        self.excel_seg = Segmented(self.excel_box, [("sheets", t("Svaka u svoj list")), ("one", t("Sve u jedan list")),
                                                    ("pick", t("Biram koje"))],
                                   self.excel_mode, self._on_excel_mode_change)
        self.excel_seg.pack(side="left", padx=(px(10), 0))
        self.img_box = self._option_box(t("Format:"))
        self.img_fmt_seg = Segmented(self.img_box, [("png", "PNG"), ("jpg", "JPG")], self.img_fmt,
                                     lambda v: self._on_image_option("slike_fmt", v))
        self.img_fmt_seg.pack(side="left", padx=(px(10), 0))
        tk.Label(self.img_box, text=t("Rezolucija:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left", padx=(px(22), 0))
        self.img_dpi_seg = Segmented(self.img_box, [("96", "96 dpi"), ("150", "150 dpi"), ("300", "300 dpi")],  # i18n: ne
                                     str(self.img_dpi), lambda v: self._on_image_option("slike_dpi", int(v)))
        self.img_dpi_seg.pack(side="left", padx=(px(10), 0))

        # Slike → PDF: vidi se samo kad u listi ima slika
        self.img_row = tk.Frame(wrap, bg=C["bg"])
        tk.Label(self.img_row, text=t("Slike u PDF:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left")
        self.img_page_seg = Segmented(self.img_row, [("prilagodi", t("Veličina slike")), ("A4", "A4"),
                                                     ("Letter", "Letter")],  # i18n: ne
                                      self.img_page, lambda v: self._on_image_option("slike_page", v))
        self.img_page_seg.pack(side="left", padx=(px(10), 0))
        tk.Checkbutton(self.img_row, text=t("Spoji u jedan PDF"), variable=self.img_merge,
                       command=lambda: self._on_image_option("slike_merge", bool(self.img_merge.get())),
                       font=(ui.FONT, 10), bg=C["bg"], fg=C["text"], activebackground=C["bg"],
                       selectcolor=C["card"], cursor="hand2").pack(side="left", padx=(px(16), 0))
        self.img_arrange_btn = FlatButton(self.img_row, t("Rasporedi na papiru…"), self._arrange_images)

        self.hint = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], justify="left", anchor="w")
        self.hint.pack(fill="x", pady=(px(8), 0))
        self.hint.bind("<Configure>", lambda e: self.hint.configure(wraplength=e.width))
        import stamp_ui

        self.stamp_badge = stamp_ui.AfterConvertBadge(wrap, lambda: self._open_tools(tool=self._badge_tool()))
        self._refresh_badge()
        self._update_hint()

        # Traka liste: koliko fajlova, redosled i uklanjanje izabranih
        listbar = tk.Frame(wrap, bg=C["bg"])
        listbar.pack(fill="x", pady=(px(12), 0))
        self.list_count = tk.Label(listbar, text="", font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"])
        self.list_count.pack(side="left")
        self.btn_remove = FlatButton(listbar, t("Ukloni izabrane"), self._remove_selected)
        self.btn_remove.pack(side="right")
        self.btn_down = FlatButton(listbar, t("↓ Dole"), lambda: self._move_selected(1))
        self.btn_down.pack(side="right", padx=(0, px(8)))
        self.btn_up = FlatButton(listbar, t("↑ Gore"), lambda: self._move_selected(-1))
        self.btn_up.pack(side="right", padx=(0, px(8)))
        # Napomena da se redosled može menjati (pakuje se poslednja, pa se na uskom prozoru prelama)
        self.order_hint = tk.Label(listbar, text=t("Redosled menjaš prevlačenjem reda mišem ili sa Alt+↑/↓"), font=(ui.FONT, 9), bg=C["bg"],
                                   fg=C["muted"], justify="left", anchor="w")
        self.order_hint.bind("<Configure>", lambda e: self.order_hint.configure(wraplength=max(px(80), e.width)))

        # Lista fajlova
        card = tk.Frame(wrap, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
        card.pack(fill="both", expand=True, pady=(px(6), 0))
        self.card = card
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("K.Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                        rowheight=px(30), font=(ui.FONT, 10), borderwidth=0)
        style.configure("K.Treeview.Heading", background=C.get("heading", "#F0F2F7"), foreground=C["muted"],
                        font=(ui.FONT, 8, "bold"), relief="flat", padding=(px(8), px(5)))
        style.map("K.Treeview", background=[("selected", C["accent_soft"])],
                  foreground=[("selected", C["text"])])        # izabran red ostaje čitljiv
        style.map("K.Treeview.Heading", background=[("active", C.get("heading_active", "#E6E9F1"))])
        style.layout("K.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        trough = C.get("trough", "#E3E7F0")
        style.configure("K.Horizontal.TProgressbar", troughcolor=trough, background=C["accent"],
                        bordercolor=trough, lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(6))
        style.configure("K.Vertical.TScrollbar", background=trough, troughcolor=C["card"], bordercolor=C["card"],
                        arrowcolor=C["muted"], lightcolor=trough, darkcolor=trough)

        # Mala početna visina: lista dobija sav preostali prostor, a dugmad ispod ostaju vidljiva
        self.tree = ttk.Treeview(card, columns=("file", "conv", "pages", "status", "quality"), show="headings",
                                 style="K.Treeview", selectmode="extended", height=3)
        self.tree.heading("file", text=t("FAJL"), anchor="w")
        self.tree.heading("conv", text=t("KONVERZIJA"), anchor="w")
        self.tree.heading("pages", text=t("STRANE"), anchor="w")
        self.tree.heading("status", text=t("STATUS"), anchor="w")
        self.tree.heading("quality", text=t("KVALITET"), anchor="w")
        self.tree.column("file", width=px(190), minwidth=px(80), anchor="w")
        self.tree.column("conv", width=px(140), minwidth=px(90), anchor="w", stretch=False)
        self.tree.column("pages", width=px(64), minwidth=px(50), anchor="w", stretch=False)
        self.tree.column("status", width=px(220), minwidth=px(80), anchor="w")
        self.tree.column("quality", width=px(78), minwidth=px(60), anchor="w", stretch=False)
        self.tree.tag_configure("done", foreground=C["ok"])
        self.tree.tag_configure("error", foreground=C["err"])
        self.tree.tag_configure("working", foreground=C["work"])
        self.tree.tag_configure("cancelled", foreground=C["muted"])
        self.tree.tag_configure("skipped", foreground=C["muted"])
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview, style="K.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")   # pre liste: na uskom prozoru klizač ne sme da nestane
        self.tree.pack(side="left", fill="both", expand=True, padx=(1, 0), pady=1)
        self.empty = tk.Label(card, text=t("Još nema fajlova. Prevuci ih gore ili klikni na polje."),
                              font=(ui.FONT, 10), bg=C["card"], fg=C["muted"])
        self.empty.place(relx=0.5, rely=0.55, anchor="center")
        # Dvoklik na ćeliju STRANE menja strane, dvoklik bilo gde drugde otvara pregled; Enter otvara fajl
        self.pages_editor = PagesCellEditor(
            self.tree, "pages",
            get=lambda iid: (self._item_by_iid(iid).pages, self._item_by_iid(iid).page_count),
            set=self._set_item_pages,
            on_other_double=self._preview_selected,
            can_edit=self._can_edit_pages,
        )
        self.tree.bind("<Button-3>", self._row_menu)         # posle PagesCellEditor: zajednički meni reda
        self.tree.bind("<Shift-F10>", self._row_menu)
        self.tree.bind("<App>", self._row_menu)
        self.tree.bind("<Return>", self._open_from_key)
        self.tree.bind("<KP_Enter>", self._open_from_key)
        self.tree.bind("<<TreeviewSelect>>", lambda e=None: (self._show_detail(), self._refresh_list_buttons()))
        self.tree.bind("<Delete>", lambda e=None: self._remove_selected())
        self.tree.bind("<Alt-Up>", lambda e=None: (self._move_selected(-1), "break")[1])
        self.tree.bind("<Alt-Down>", lambda e=None: (self._move_selected(1), "break")[1])
        # Prevlačenje reda mišem menja redosled konverzije
        self.tree.bind("<ButtonPress-1>", self._drag_start, add="+")
        self.tree.bind("<B1-Motion>", self._drag_motion, add="+")
        self.tree.bind("<ButtonRelease-1>", self._drag_end, add="+")
        self._drag_iid: str | None = None
        if TkinterDnD:
            self.tree.drop_target_register(DND_FILES)
            self.tree.dnd_bind("<<Drop>>", self._on_drop)

        self.detail = tk.Label(wrap, text="", font=(ui.FONT, 9), bg=C["bg"], fg=C["err"], justify="left", anchor="w")
        # Detalj, „Sačuvaj“ i dno se pakuju pre liste (side=bottom), pa se na malom prozoru skuplja lista
        self.detail.pack(side="bottom", fill="x", pady=(px(6), 0), before=card)
        self.detail.bind("<Configure>", lambda e: self.detail.configure(wraplength=e.width))

        # Gde čuvati
        out = tk.Frame(wrap, bg=C["bg"])
        out.pack(side="bottom", fill="x", pady=(px(6), 0), before=self.detail)
        self.out_row = out
        tk.Label(out, text=t("Sačuvaj:"), font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        for val, txt in (("same", t("pored originala")), ("custom", t("u fasciklu"))):
            tk.Radiobutton(out, text=txt, value=val, variable=self.out_mode, command=self._save,
                           font=(ui.FONT, 10), bg=C["bg"], fg=C["text"], activebackground=C["bg"],
                           selectcolor=C["card"], cursor="hand2").pack(side="left", padx=(px(10), 0))
        self.out_label = tk.Label(out, text="", font=(ui.FONT, 9, "underline"), bg=C["bg"], fg=C["accent"],
                                  cursor="hand2", anchor="w")
        self.out_label.pack(side="left", padx=(px(4), 0), fill="x", expand=True)
        self.out_label.bind("<Button-1>", lambda e: self._pick_out_dir())
        self._update_out_label()

        # Dno: napredak i dugmad
        bottom = tk.Frame(wrap, bg=C["bg"])
        bottom.pack(side="bottom", fill="x", pady=(px(12), 0), before=out)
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
        self.btn_preview = FlatButton(bottom, t("Pregled"), self._preview_selected)
        self.btn_preview.pack(side="right", padx=(0, px(8)))
        self.bottom_bar = bottom

        # Posle serije: traka „Završeno — nova konverzija?“ (ne prekida rad kao modalni prozor)
        self.newbar = tk.Frame(wrap, bg=C["accent_soft"], padx=px(12), pady=px(8))
        self.newbar_text = tk.Label(self.newbar, text="", font=(ui.FONT, 10), bg=C["accent_soft"], fg=C["text"],
                                    anchor="w", justify="left", wraplength=px(300))
        self.btn_new = FlatButton(self.newbar, t("Nova konverzija"), self._new_conversion, primary=True)
        self.btn_new.pack(side="right")
        self.btn_keep = FlatButton(self.newbar, t("Zadrži listu"), self._hide_newbar)
        self.btn_keep.pack(side="right", padx=(0, px(8)))
        # Fascikla sa rezultatima ove serije (vidi se samo kad je bar jedan fajl uspeo)
        self.btn_out_folder = FlatButton(self.newbar, t("Otvori fasciklu"), self._open_result_folders)
        # Tekst se pakuje posle dugmadi: dugmad zadržavaju svoju širinu, tekst se prelama u ostatak
        self.newbar_text.pack(side="left", fill="x", expand=True)
        self.newbar_text.bind("<Configure>", lambda e: self.newbar_text.configure(wraplength=max(px(120), e.width)))
        self._refresh_buttons()

    def _option_box(self, label: str) -> tk.Frame:
        box = tk.Frame(self.ctx, bg=C["bg"])
        tk.Label(box, text=label, font=(ui.FONT, 10, "bold"), bg=C["bg"], fg=C["text"]).pack(side="left")
        return box

    def _draw_drop(self, active: bool):
        cnv = self.drop
        cnv.delete("all")
        cnv.configure(bg=C["bg"])
        w, h = cnv.winfo_width(), cnv.winfo_height()
        fill = C["accent_soft"] if active else C["card"]
        b = px(2)
        self._round_rect(cnv, b, b, w - b, h - b, px(14), fill=fill,
                         outline=C["accent"] if active else C.get("dash", "#B8C2D8"), dash=(6, 4), width=b)
        cy = h / 2
        if ui.ICON_FONT:
            cnv.create_text(w / 2, cy - px(26), text="", font=(ui.ICON_FONT, 18), fill=C["accent"])  # Upload
        else:
            cnv.create_text(w / 2, cy - px(26), text="↑", font=(ui.FONT, 18, "bold"), fill=C["accent"])
        cnv.create_text(w / 2, cy + px(6), text=t("Prevuci fajlove ovde ili klikni da ih izabereš"),
                        font=(ui.FONT, 11, "bold"), fill=C["text"])
        cnv.create_text(w / 2, cy + px(28), text=t("PDF · Word · PowerPoint · Excel · slike  (može i cela fascikla)"),
                        font=(ui.FONT, 9), fill=C["muted"])

    @staticmethod
    def _round_rect(cnv, x1, y1, x2, y2, r, **kw):
        pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
               x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return cnv.create_polygon(pts, smooth=True, **kw)

    def _update_hint(self):
        target = self.pdf_target
        if target == cv.PPT:
            text = {
                cv.PPT_EDITABLE: t("Tekst, oblici, spojnice, tabele i stubičasti grafikoni postaju pravi PowerPoint "
                                   "elementi koje možeš da menjaš; slike i prelivi ostaju slike."),
                cv.PPT_EXACT: t("Slajd izgleda kao original: oblici i slike su verna slika u pozadini, a sav tekst "
                                "je izmenjiv, u originalnim fontovima."),
            }.get(self.ppt_mode, t("Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati."))
        elif target == cv.EXCEL:
            text = {
                "sheets": t("Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“)."),
                "one": t("Sve tabele idu u jedan list, sa naslovom i praznim redom između. Brojevi postaju pravi brojevi."),
                "pick": t("Posle klika na „Konvertuj“ dobijaš spisak pronađenih tabela i biraš koje idu u Excel."),
            }[self.excel_mode]
        elif target == cv.IMAGES:
            text = t("Svaka strana postaje posebna slika (ime_str-001.png …) u izabranoj rezoluciji.")
        elif target == cv.PDF:
            text = t("Word, PowerPoint, Excel i slike postaju PDF (kvalitet i PDF/A su u Podešavanjima → PDF).")
        else:
            text = {
                cv.WORD_AUTO: t("Slajdovi (PowerPoint, Keynote) dobijaju verni izgled, a ostali dokumenti tok teksta "
                                "sa pasusima. Fontovi iz PDF-a se ugrađuju."),
                cv.WORD_FLOW: t("Word prepoznaje pasuse, naslove i tabele, pa tekst teče i lako se dopisuje. "
                                "Fontovi iz PDF-a se vraćaju i ugrađuju."),
                cv.WORD_EXACT: t("Svaka strana izgleda kao original: slike i oblici su u pozadini, a sav tekst je "
                                 "izmenjiv, na tačnom mestu i u originalnim fontovima."),
            }.get(self.word_mode, "")
        if self.pages_error:  # duga poruka ne staje pored polja „Strane“, pa ide ovde (crveno)
            self.hint.configure(text=t("Strane: {err}", err=self.pages_error), fg=C["err"])
        else:
            extra = "" if target == cv.PDF else "   " + t("Word, PowerPoint, Excel i slike se pretvaraju preko PDF-a.")
            self.hint.configure(text=text + extra, fg=C["muted"])
        boxes = {cv.WORD: self.word_box, cv.PPT: self.ppt_box, cv.EXCEL: self.excel_box, cv.IMAGES: self.img_box}
        for key, box in boxes.items():
            if key == target:
                box.pack(side="left")
            else:
                box.pack_forget()
        if target in boxes:
            if not self.ctx.winfo_manager():
                below = self.img_row if self.img_row.winfo_manager() else self.hint
                self.ctx.pack(fill="x", pady=(px(10), 0), before=below)
        else:
            self.ctx.pack_forget()

    @staticmethod
    def _badge_tool() -> str:
        """Kartica PDF alata za „Podesi“: prva uključena opcija posle konverzije."""
        import pdf_stamp

        steps = pdf_stamp.after_convert_steps(load_settings())
        return next((k for k in ("zig", "brojevi", "zastita") if k in steps), "zig")

    def _refresh_badge(self):
        """Oznaka „Posle konverzije u PDF: …“ (vodeni žig, brojevi, zaštita) ispod saveta."""
        self.stamp_badge.pack_forget()
        if self.stamp_badge.refresh():
            self.stamp_badge.pack(fill="x", pady=(px(4), 0), after=self.hint)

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
                       ("PowerPoint", "*.pptx *.ppt *.odp"), ("Excel", "*.xlsx *.xls *.xlsm *.csv *.ods"),
                       (t("Slike"), "*.jpg *.jpeg *.png *.bmp *.gif *.tif *.tiff *.webp *.heic *.heif")],
        )
        self._add_paths(files)

    def _pick_folder(self):
        if self._busy():
            return
        d = filedialog.askdirectory(title=t("Izaberi fasciklu sa fajlovima"))
        if d:
            self._add_paths([d])

    def _on_drop(self, event):
        self._draw_drop(False)
        if not self._busy():
            self._add_paths(self.root.tk.splitlist(event.data))
        return event.action

    def _add_paths(self, paths, opts: cli.Options | None = None, pages: str | None = None):
        """opts: cilj iz komandne linije (--u) po fajlu; pages: strane za nove stavke (inače polje „Strane“)."""
        if pages is None:
            pages = self.pages_field.get() if self.pages_field.ok else ""
        self._hide_newbar()
        was_empty = not any(not i.watch_target for i in self.items)
        count = len(self.items)
        known: dict[Path, list[Item]] = {}
        for it in self.items:
            if not it.watch_target:
                known.setdefault(it.path, []).append(it)
        skipped = 0
        for p in paths:
            p = Path(p)
            candidates = sorted(x for x in p.rglob("*") if x.is_file()) if p.is_dir() else [p]
            for f in candidates:
                if f.name.startswith("~$"):
                    continue  # Office-ovi privremeni fajlovi
                if opts:
                    target = opts.target_for(f, self.pdf_target)
                elif cv.kind_of(f) is None:
                    target = None
                else:   # svi fajlovi u izabrani format; fajl koji je već u tom formatu čeka promenu izbora
                    target = cv.target_for_choice(f, self.pdf_target) or self.pdf_target
                if target is None:
                    skipped += not p.is_dir()
                    continue
                f = f.resolve()
                if f in known and not self._requested_again(known[f], target, opts):
                    continue
                it = Item(path=f, target=target, pages="" if cv.kind_of(f) == cv.IMAGE else self._normalized(pages))
                if not opts and cv.target_for_choice(f, self.pdf_target) is None:
                    it.status, it.same_format = "skipped", True
                if target in cli.IMAGE_TARGETS:  # „u slike (PNG)“ iz menija → cilj „Slike“ u tom formatu
                    it.image_fmt, it.target = target, cv.IMAGES
                if cv.kind_of(f) == cv.PDF:
                    try:
                        it.page_count = pr.pdf_page_count(f)
                    except Exception:
                        pass  # šifrovan ili oštećen: pravu grešku javlja konverzija
                it.iid = self.tree.insert("", "end", values=self._row(it))
                self.items.append(it)
                known.setdefault(f, []).append(it)
        if len(self.items) != count:
            self.img_layout = None   # lista je promenjena: zapamćen raspored više ne važi
        if was_empty and self.items and not opts and all(i.same_format for i in self.items):
            # npr. samo Word fajlovi dok je izabran Word: najverovatnije se želi PDF
            self.segment.select(cv.PDF)
        if skipped:
            self.status.configure(text=tn(skipped, "Preskočen je {n} nepodržan fajl.", "Preskočena su {n} nepodržana fajla.",
                                         "Preskočeno je {n} nepodržanih fajlova."))
        self._update_page_count()
        self._refresh_buttons()

    def _requested_again(self, existing: list[Item], target: str, opts) -> bool:
        """Fajl je već u listi. Bez --u se ne dodaje ponovo. Sa --u (meni u Exploreru): isti cilj
        se ponovo konvertuje (gotova stavka čeka), a drugi cilj dobija novu stavku (vraća True)."""
        if opts is None or opts.target is None:
            return False
        want = (cv.IMAGES, target) if target in cli.IMAGE_TARGETS else (target, None)
        same = next((i for i in existing if (i.target, i.image_fmt) == want), None)
        if same is None:
            return True
        if same.status in FINISHED:
            self._reset(same)
        return False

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
        if it.same_format:
            status = t("Već je {fmt} — izaberi drugi format", fmt=label(it.target))
            conv = f"{label(cv.kind_of(it.path))}  →  —"
        pages = "—" if cv.kind_of(it.path) == cv.IMAGE else (it.pages or t("sve"))
        return (it.path.name, conv, pages, status, self._quality_label(it))

    @staticmethod
    def _quality_label(it: Item) -> str:
        if it.status != "done" or not it.quality:
            return ""
        import quality

        mark = {"good": "", "ok": "▲ ", "bad": "⚠ "}[quality.level(it.quality)]
        return mark + quality.label(it.quality)

    def _show_quality(self, it: Item | None = None):
        it = it or self._item_by_iid(self.tree.focus() or (self.tree.selection() or ("",))[0])
        if it is None or not it.quality or not it.result:
            return
        import quality_ui

        quality_ui.open_report(self.root, it.path, it.result, it.quality)

    def _update_row(self, it: Item):
        self.tree.item(it.iid, values=self._row(it), tags=(it.status,))

    def _reset(self, it: Item):
        it.status, it.result, it.message, it.trace = "waiting", None, "", ""
        it.quality = None
        self._update_row(it)

    def _set_setting(self, key: str, value):
        """Jedan ključ odmah u podesavanja.json (ostali ključevi ostaju)."""
        if not self.self_test:
            save_settings({**load_settings(), key: value})

    def _on_target_change(self, key):
        self.pdf_target = key
        self._update_hint()
        for it in self.items:
            if it.watch_target or it.status not in RETRY + ("done",):
                continue
            same = cv.target_for_choice(it.path, key) is None
            if it.target != key or it.image_fmt or same != it.same_format:
                it.target, it.image_fmt, it.same_format = key, None, same
                self._reset(it)
                if same:
                    it.status = "skipped"
                    self._update_row(it)
        self._save()
        self._refresh_buttons()

    def _reset_finished(self, match):
        """Posle promene opcije gotovi redovi na koje opcija utiče mogu ponovo."""
        for it in self.items:
            if match(it) and it.status in FINISHED and not it.watch_target:
                self._reset(it)
        self._refresh_buttons()

    def _on_ppt_mode_change(self, mode):
        self.ppt_mode = mode
        self._update_hint()
        self._save()
        self._reset_finished(lambda it: it.target == cv.PPT)

    def _on_word_mode_change(self, mode):
        self.word_mode = mode
        self._set_setting("word_mode", mode)
        self._update_hint()
        self._reset_finished(lambda it: it.target == cv.WORD)

    def _on_excel_mode_change(self, mode):
        self.excel_mode = mode
        self._set_setting("excel_mode", mode)
        self._update_hint()
        self._reset_finished(lambda it: it.target == cv.EXCEL)

    def _on_image_option(self, key: str, value):
        setattr(self, {"slike_fmt": "img_fmt", "slike_dpi": "img_dpi", "slike_page": "img_page"}.get(key, "_x"), value)
        self._set_setting(key, value)
        if key in ("slike_fmt", "slike_dpi"):
            self._reset_finished(lambda it: it.target == cv.IMAGES and not it.image_fmt)
        else:
            self._reset_finished(lambda it: cv.kind_of(it.path) == cv.IMAGE)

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

    # ------------------------------------------------------------------ strane

    def _can_edit_pages(self, iid: str) -> bool:
        it = self._item_by_iid(iid)
        return it is not None and not self._busy() and cv.kind_of(it.path) != cv.IMAGE

    def _set_item_pages(self, iid: str, text: str):
        it = self._item_by_iid(iid)
        if it is None:
            return
        it.pages, it.pages_custom = text, True
        if it.status != "working":
            self._reset(it)
        self._refresh_buttons()

    def _on_pages_change(self, text: str, ok: bool):
        if not ok:
            return  # zadržava se poslednja ispravna vrednost; polje već pokazuje grešku
        text = pr.normalize(text)
        for it in self.items:
            if (not it.pages_custom and not it.watch_target and it.pages != text and it.status != "working"
                    and cv.kind_of(it.path) != cv.IMAGE):
                it.pages = text
                self._reset(it)
        self._refresh_buttons()

    def _on_pages_paint(self, err: str | None, note: str):
        self.pages_msg.configure(text="" if err else note, fg=C["muted"])
        if err != self.pages_error:
            self.pages_error = err
            if hasattr(self, "hint"):
                self._update_hint()

    def _update_page_count(self):
        counts = {i.page_count for i in self.items if cv.kind_of(i.path) != cv.IMAGE}
        self.pages_field.set_page_count(counts.pop() if len(counts) == 1 else None)

    # ------------------------------------------------------------------ lista

    def _refresh_list_buttons(self):
        sel = bool(self.tree.selection()) and not self._busy()
        for b in (self.btn_remove, self.btn_up, self.btn_down):
            b.set_enabled(sel)

    def _sync_order(self):
        """self.items prati redosled redova u listi (redosled konverzije i spajanja slika)."""
        by_iid = {it.iid: it for it in self.items}
        self.items[:] = [by_iid[i] for i in self.tree.get_children() if i in by_iid]

    def _move_selected(self, delta: int):
        """Izabrani redovi idu jedno mesto gore (-1) ili dole (+1)."""
        if self._busy():
            return
        rows = list(self.tree.get_children())
        sel = [i for i in rows if i in set(self.tree.selection())]
        if not sel:
            return
        order = sel if delta < 0 else list(reversed(sel))
        for iid in order:
            idx = self.tree.index(iid)
            new = idx + delta
            if 0 <= new < len(rows) and self.tree.get_children()[new] not in sel:
                self.tree.move(iid, "", new)
        self.tree.see(sel[0])
        self._sync_order()

    def _drag_start(self, event):
        row = self.tree.identify_row(event.y)
        self._drag_iid = row if row and not self._busy() and self.tree.identify_region(event.x, event.y) == "cell" \
            else None

    def _drag_motion(self, event):
        if not self._drag_iid:
            return
        target = self.tree.identify_row(event.y)
        if target and target != self._drag_iid:
            self.tree.move(self._drag_iid, "", self.tree.index(target))
            self.tree.selection_set(self._drag_iid)

    def _drag_end(self, _event=None):
        if self._drag_iid:
            self._drag_iid = None
            self._sync_order()

    def _remove_selected(self):
        if self._busy():
            return
        sel = set(self.tree.selection())
        removed = [i for i in self.items if i.iid in sel]
        for it in removed:
            self.tree.delete(it.iid)
            self.items.remove(it)
        if removed:
            self.img_layout = None
        self._forget_watched(removed)
        self._update_page_count()
        self._refresh_buttons()
        self._show_detail()

    def _clear(self):
        if self._busy():
            return
        self._hide_newbar()
        self._forget_watched(self.items)
        self.tree.delete(*self.tree.get_children())
        self.items.clear()
        self.img_layout = None
        self.progress["value"] = 0
        self.detail.configure(text="")
        self.status.configure(text=t("Spremno."))
        self._update_page_count()
        self._refresh_buttons()

    def _forget_watched(self, items):
        # Posao iz praćenja koji nije urađen se otpisuje (inače bi se vratio pri sledećem pokretanju)
        for it in list(items):
            if it.watch_target and it.status != "done":
                self.watcher.finished(it.path, None, False, it.watch_target)

    def _item_by_iid(self, iid: str) -> Item | None:
        return next((i for i in self.items if i.iid == iid), None)

    def _selected_item(self) -> Item | None:
        sel = self.tree.selection()
        return self._item_by_iid(sel[0]) if sel else None

    def _show_detail(self, _=None):
        it = self._selected_item()
        if it and it.status == "error":
            self.detail.configure(text=t("{name}: {msg}   (desni klik: detalji greške)", name=it.path.name,
                                         msg=it.message), fg=C["err"])
        elif it and it.result:
            self.detail.configure(text=t("Sačuvano: {path}   (dvoklik: pregled, Enter: otvori fajl)", path=it.result),
                                  fg=C["muted"])
        else:
            self.detail.configure(text="")
        self.btn_preview.set_enabled(it is not None)

    def _open_from_key(self, event):
        if int(getattr(event, "state", 0) or 0) & 0x0004:  # Ctrl+Enter je „Konvertuj“ (prečica)
            return None
        self._open_selected()
        return "break"

    def _open_selected(self, _=None):
        it = self._selected_item()
        try:
            if it and it.result and it.result.exists():
                os.startfile(it.result)
            elif it:
                os.startfile(it.path)
        except OSError as e:
            self.detail.configure(text=t("Fajl ne može da se otvori: {err}", err=e), fg=C["err"])

    def _preview_selected(self, _=None):
        it = self._selected_item()
        if it is not None:
            result = it.result if it.status == "done" and it.result and it.result.exists() else None
            preview.open_preview(self.root, it.path, result)
        return "break"

    def _row_menu(self, event=None):
        """Desni klik (i Shift+F10 / taster Menu): pregled, otvaranje, strane, detalji greške."""
        if event is not None and getattr(event, "num", None) == 3:   # miš; inače tastatura
            iid, x, y = self.tree.identify_row(event.y), event.x_root, event.y_root
        else:
            iid = self.tree.focus() or (self.tree.selection() or ("",))[0]
            box = self.tree.bbox(iid) if iid else ""
            x = self.tree.winfo_rootx() + (box[0] + px(30) if box else px(30))
            y = self.tree.winfo_rooty() + (box[1] + box[3] if box else px(30))
        it = self._item_by_iid(iid) if iid else None
        if it is None:
            return "break"
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        self.tree.focus(iid)
        busy = self._busy()
        editable = [i for i in self.tree.selection() if self._can_edit_pages(i)]
        m = tk.Menu(self.tree, tearoff=0, font=(ui.FONT, 10))
        if error_dialog.add_error_items(m, it, self.root):
            m.add_separator()
        m.add_command(label=t("Pregled"), accelerator=t("Razmak"), command=self._preview_selected)
        if it.quality and it.result and it.status == "done":
            m.add_command(label=t("Kontrola kvaliteta…"), command=lambda: self._show_quality(it))
        m.add_command(label=t("Otvori fajl"), accelerator="Enter", command=self._open_selected)
        m.add_command(label=t("Prikaži u fascikli"), command=self._open_folder)
        m.add_separator()
        state = "normal" if editable else "disabled"
        m.add_command(label=t("Izaberi strane…"), accelerator="F2", state=state,
                      command=lambda: self.pages_editor.edit(iid if iid in editable else editable[0]))
        m.add_command(label=t("Sve strane"), state=state, command=lambda: [self._set_item_pages(i, "") for i in editable])
        m.add_separator()
        m.add_command(label=t("Ukloni sa liste"), accelerator="Delete", state="disabled" if busy else "normal",
                      command=self._remove_selected)
        try:
            m.tk_popup(x, y)
        finally:
            m.grab_release()
        return "break"

    def _open_folder(self):
        it = self._selected_item()
        target = (it.result if it and it.result else None) or self.last_result
        if target and target.exists():
            subprocess.Popen(["explorer", "/select,", str(target)])
        elif it and it.path.exists():
            subprocess.Popen(["explorer", "/select,", str(it.path)])
        elif self.out_mode.get() == "custom" and Path(self.out_dir).exists():
            os.startfile(self.out_dir)
        elif self.items:
            os.startfile(self.items[0].path.parent)

    def _busy(self) -> bool:
        return self.worker is not None and self.worker.is_alive()

    def _refresh_buttons(self):
        busy = self._busy()
        pending = [i for i in self.items if i.status in RETRY and not i.same_format]
        self.btn_go.set_text(t("Otkaži") if busy else t("Konvertuj"))
        self.btn_go.set_enabled(busy or bool(pending))
        self.btn_clear.set_enabled(not busy and bool(self.items))
        n = sum(1 for i in self.items if not i.watch_target)
        self.target_label.configure(text=t("Konvertuj fajlove u:") if n > 1 else t("Konvertuj fajl u:"))
        self.list_count.configure(text=tn(n, "{n} fajl", "{n} fajla", "{n} fajlova") if n else "")
        if n > 1 and not self.order_hint.winfo_manager():
            self.order_hint.pack(side="left", fill="x", expand=True, padx=(px(12), px(12)))
        elif n <= 1 and self.order_hint.winfo_manager():
            self.order_hint.pack_forget()
        self._refresh_list_buttons()
        self.btn_folder.set_enabled(bool(self.items))
        self.btn_preview.set_enabled(self._selected_item() is not None)
        self.pages_field.set_enabled(not busy)
        self._show_detail()
        if self.items:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.55, anchor="center")
        if any(cv.kind_of(i.path) == cv.IMAGE and not i.watch_target for i in self.items):
            if not self.img_row.winfo_manager():
                self.img_row.pack(fill="x", pady=(px(10), 0), before=self.hint)
        else:
            self.img_row.pack_forget()
        if self._layout_items():
            if not self.img_arrange_btn.winfo_manager():
                self.img_arrange_btn.pack(side="left", padx=(px(16), 0))
        elif self.img_arrange_btn.winfo_manager():
            self.img_arrange_btn.pack_forget()
        self.img_arrange_btn.set_enabled(not busy)

    # ------------------------------------------------------------------ prozori

    def _open_settings(self):
        settings_dialog.open_settings(self.root, on_saved=self._settings_saved)

    def _settings_saved(self, s: dict):
        self.watcher.apply_settings(s)
        if bool(s.get(wf.KEY_AUTOSTART)) != wf.is_autostart_enabled():  # registar samo kad se izbor menja
            wf.apply_autostart(s)
        log.setLevel(applog.level_from_settings(s))
        self._refresh_badge()
        choice = i18n.choice_from(s)
        if choice != self.lang_choice:
            self._on_language(choice)

    def _open_tools(self, files=None, tool: str | None = None):
        """PDF alati; bez zadatih fajlova idu izabrani (ili svi) PDF-ovi iz liste."""
        import stamp_ui
        import tools_window

        stamp_ui.register()
        if files is None and tool is None:
            sel = set(self.tree.selection())
            files = [i.path for i in self.items if cv.kind_of(i.path) == cv.PDF and (not sel or i.iid in sel)]
        win = tools_window.open_tools(self.root, files or None, tool=tool)
        if not getattr(win, "_kf_badge", False):  # posle zatvaranja osveži oznaku „Posle konverzije u PDF“
            win._kf_badge = True
            win.bind("<Destroy>", lambda e: e.widget is win and self._refresh_badge(), add="+")
        return win

    def _open_history(self):
        import history_window

        return history_window.open_history(self.root, on_reconvert=self._reconvert_from_history)

    def _reconvert_from_history(self, records: list[dict]) -> int:
        """„Konvertuj ponovo“ iz istorije: izvori idu u listu sa istim ciljem."""
        if self._busy():
            return 0
        by_path = {it.path: it for it in self.items if not it.watch_target}
        added, ppt_mode = 0, None
        for rec in records:
            src = Path(rec["source"]).resolve()
            kind = cv.kind_of(src)
            if kind is None or not src.exists():
                continue
            target = rec.get("target")
            if kind != cv.PDF:
                target = cv.PDF
            elif target not in (cv.WORD, cv.PPT, cv.EXCEL, cv.IMAGES):
                target = self.pdf_target
            if target == cv.PPT and rec.get("mode") in cv.PPT_MODES:
                ppt_mode = rec["mode"]
            it = by_path.get(src)
            if it is None:
                it = Item(path=src, target=target, pages=self._normalized(rec.get("strane") or ""))
                it.pages_custom = bool(it.pages)
                if kind == cv.PDF:
                    try:
                        it.page_count = pr.pdf_page_count(src)
                    except Exception:
                        pass
                it.iid = self.tree.insert("", "end", values=self._row(it))
                self.items.append(it)
                by_path[src] = it
                self.img_layout = None
            else:
                it.target = target
                self._reset(it)
            added += 1
        if ppt_mode and ppt_mode != self.ppt_mode:
            self.ppt_seg.select(ppt_mode)  # režim slajdova je zajednički za celu listu
        if added:
            self.status.configure(text=t("Iz istorije dodato u listu: {n}. Klikni „Konvertuj“.", n=added))
            self._update_page_count()
            self._refresh_buttons()
            self.show_window()
        return added

    def _show_shortcuts(self):
        return shortcuts.show_shortcuts(self.root, available=set(self.shortcuts) | {"help"})

    def shortcut_actions(self) -> dict:
        def target(key):
            return lambda: None if self._busy() else self.segment.select(key)

        return {
            "add_files": self._pick_files,
            "add_folder": self._pick_folder,
            "convert": lambda: None if self._busy() else self._start_or_cancel(),
            "cancel": lambda: self._start_or_cancel() if self._busy() else None,
            "remove": self._remove_selected,
            "select_all": lambda: self.tree.selection_set(self.tree.get_children()),
            "preview": self._preview_selected,
            "target_word": target(cv.WORD),
            "target_ppt": target(cv.PPT),
            "target_excel": target(cv.EXCEL),
            "target_images": target(cv.IMAGES),
            "history": self._open_history,
            "tools": self._open_tools,
            "settings": self._open_settings,
            "help": self._show_shortcuts,
        }

    # ------------------------------------------------------------------ jezik

    def _on_language(self, choice: str):
        """Jezik se menja ponovnim pokretanjem prozora (tekstovi se prevode pri pravljenju)."""
        if self._busy():
            i18n.save_choice(choice)
            self.lang_choice = choice
            messagebox.showinfo(t("Konverzija u toku"), t("Novi jezik važi od sledećeg pokretanja aplikacije."),
                                parent=self.root)
            return
        self.lang_choice = choice
        self._save()
        i18n.save_choice(choice)
        if i18n.resolve(choice) != i18n.language():
            self._restart()

    def _restart(self):
        """Novi jezik važi od sledećeg pokretanja: pokreni aplikaciju ponovo sa istom listom fajlova."""
        files = [str(it.path) for it in self.items if it.status != "done" and not it.watch_target]
        cmd = i18n.relaunch_command(__file__, files)
        if len(subprocess.list2cmdline(cmd)) > 30000:  # granica dužine komandne linije u Windowsu
            cmd = i18n.relaunch_command(__file__)
        self._shutdown()
        subprocess.Popen(cmd, close_fds=True)

    # ------------------------------------------------------------------ komandna linija / druga instanca

    def open_request(self, opts: cli.Options):
        """Fajlovi iz komandne linije ili od druge instance (desni klik u Exploreru)."""
        if opts.tools:
            self._open_tools(files=[str(f) for f in opts.files] or None)
            return
        if opts.preview and opts.files:
            preview.open_preview(self.root, opts.files[0], opts.files[1] if len(opts.files) > 1 else None)
            return
        if opts.files:
            self._add_paths([str(f) for f in opts.files], opts)
        if opts.history:
            self._open_history()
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

    def show_window(self):
        self.root.deiconify()
        self.root.lift()
        self.root.focus_force()

    # ------------------------------------------------------------------ praćenje fascikli

    def _apply_watch(self):
        if not self.self_test:
            try:
                self.watcher.apply_settings(load_settings())
            except Exception:
                log.exception("Praćenje fascikli nije pokrenuto")

    def _add_watched(self, path: Path, target: str, out_dir: Path | None):
        watch_target, fmt = target, None
        if target == wf.PNG:  # PDF → slike u PNG formatu
            target, fmt = cv.IMAGES, "png"
        path = Path(path)
        out = Path(out_dir) if out_dir else None
        if any(i.path == path and i.watch_target == watch_target and i.out_dir == out
               and i.status in ("waiting", "working") for i in self.items):
            # dva pravila sa istim ciljem i izlazom: jedna konverzija je dovoljna za oba
            self.watcher.finished(path, None, True, watch_target)
            return
        it = Item(path=path, target=target, image_fmt=fmt, out_dir=Path(out_dir) if out_dir else None,
                  watch_target=watch_target)
        it.iid = self.tree.insert("", "end", values=self._row(it))
        self.items.append(it)
        self._refresh_buttons()
        self.status.configure(text=t("Praćenje: dodat {f}", f=it.path.name))
        if not self._busy():
            self.root.after(300, self._start_watched)

    def _start_watched(self):
        if not self._busy():
            self._start([i for i in self.items if i.watch_target and i.status == "waiting"])

    def toggle_watch(self):
        if self.watcher.running:
            self.watcher.stop()
        else:
            self.watcher.apply_settings(load_settings())

    # ------------------------------------------------------------------ konverzija

    def _start_or_cancel(self, settings: dict | None = None):
        """settings: podešavanja samo za ovu seriju (samotest); inače se čitaju iz fajla."""
        if self._busy():
            self.cancel = True
            self.cancel_event.set()   # batch_runner gasi Office i pomoćne procese
            self.status.configure(text=t("Otkazujem…"))
            return
        self._start([i for i in self.items if i.status in RETRY and not i.same_format], settings)

    def _layout_items(self) -> list[Item]:
        """Slike iz liste koje se konvertuju u PDF (bez praćenja fascikli), redom kao u listi."""
        return [i for i in self.items
                if cv.kind_of(i.path) == cv.IMAGE and i.target == cv.PDF and not i.watch_target]

    def _arrange_images(self):
        """„Rasporedi na papiru…“: prozor sa rasporedom, pa „Napravi PDF“ konvertuje samo te slike."""
        if self.worker is not None:
            return
        todo = self._layout_items()
        if not todo:
            return
        import images
        import layout_dialog

        cursor = self.root.cget("cursor")
        self.root.configure(cursor="watch")      # mnogo velikih slika: čitanje zaglavlja traje
        self.root.update_idletasks()
        try:
            sources = images.probe([i.path for i in todo])
        except cv.ConversionError as e:
            sources = None
            error = str(e)
        finally:
            self.root.configure(cursor=cursor)
        if sources is None:
            messagebox.showerror(t("Rasporedi na papiru"), error, parent=self.root)
            return
        key = tuple(str(i.path) for i in todo)
        saved = self.img_layout[1] if self.img_layout and self.img_layout[0] == key else None
        layout = layout_dialog.arrange(self.root, sources, saved=saved)
        if layout is None:
            return
        # Prozor je modalan, ali događaji i dalje stižu (praćenje fascikli, fajlovi iz Explorera):
        # lista je mogla da se promeni, a mogla je i da krene druga konverzija.
        if not self._same_items(todo):
            self.status.configure(text=t("Lista fajlova se promenila dok je prozor bio otvoren. "
                                         "Otvori „Rasporedi na papiru…“ ponovo."))
            return
        self.img_layout = (key, layout)
        if self.worker is not None:
            self.layout_pending = (todo, layout)
            self.status.configure(text=t("PDF po rasporedu pravi se čim se završi konverzija koja je u toku."))
            return
        self._start(todo, layout=layout)

    def _same_items(self, todo: list[Item]) -> bool:
        return [id(i) for i in self._layout_items()] == [id(i) for i in todo]

    def _start_pending_layout(self, todo: list[Item], layout):
        """Odložen „Napravi PDF“ posle serije koja je tada trajala; ne važi ako se lista u međuvremenu promenila."""
        if not self._same_items(todo) or not self.img_layout or self.img_layout[1] is not layout:
            return
        if self.worker is not None:   # u međuvremenu je krenula druga serija: opet posle nje
            self.layout_pending = (todo, layout)
            return
        self._start(todo, layout=layout)

    def _start(self, todo: list[Item], settings: dict | None = None, layout=None):
        """layout: raspored na papiru (paper_layout.PaperLayout); tada su u todo samo slike i idu u jedan PDF."""
        if not todo:
            return
        self._hide_newbar()
        out_dir = None
        if self.out_mode.get() == "custom" and any(i.watch_target is None for i in todo):
            out_dir = Path(self.out_dir)
            if not out_dir.exists():
                messagebox.showerror(t("Fascikla ne postoji"), t("Fascikla „{path}“ ne postoji. Izaberi drugu.", path=out_dir))
                return
        bad = set()
        for it in todo:  # pogrešno upisane strane: greška odmah, bez pokretanja konverzije
            err = pr.check(it.pages, it.page_count)
            if err:
                it.status, it.message, it.result, it.trace = "error", err, None, ""
                self._update_row(it)
                bad.add(id(it))
        todo = [i for i in todo if id(i) not in bad]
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
        post = self._post_step(s)
        opts = self._batch_options(s, todo, out_dir, image_opts, post)
        self.worker = threading.Thread(target=self._run_batch, args=(todo, opts, out_dir, image_opts, merge, post,
                                                                     layout), daemon=True)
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
                "dpi": dpi if dpi in (96, 150, 300) else 150,
                "page": page if page in (images.PAGE_FIT, images.PAGE_A4, images.PAGE_LETTER) else images.PAGE_FIT}

    @staticmethod
    def _post_step(s: dict):
        """Vodeni žig / brojevi strana / zaštita posle konverzije u PDF (#16), ako je nešto uključeno."""
        import pdf_stamp

        if not pdf_stamp.after_convert_steps(s):
            return None
        keys = {k: v for k, v in s.items() if k.startswith("zig_")}   # samo ono što treba pomoćnom procesu
        return functools.partial(pdf_stamp.after_convert_post, settings=keys)

    def _batch_options(self, s: dict, todo: list[Item], out_dir: Path | None, image_opts: dict,
                       post=None) -> batch_runner.Options:
        """Opcije iz podešavanja (sa podrazumevanim vrednostima) za batch_runner i converter.convert."""
        excel_mode = s.get("excel_mode", "sheets")
        self.batch_ocr = (bool(s.get("ocr_ukljucen", True)), s.get("ocr_jezik") or None)
        kwargs = {
            "ocr_enabled": bool(s.get("ocr_ukljucen", True)),
            "ocr_lang": s.get("ocr_jezik") or None,
            "image_opts": image_opts,
            "excel_one_sheet": excel_mode == "one",
            "slide_size": s.get("powerpoint_slide_size", cv.SLIDE_SIZE_AUTO),
            "pptx_fonts": bool(s.get("powerpoint_originalni_fontovi", True)),
            # i u convert_kwargs, da batch_runner zna da PowerPoint ide kroz Office
            "quality_check": bool(s.get("kontrola_kvaliteta", True)),
            "word_mode": s.get("word_mode", cv.WORD_AUTO) if s.get("word_mode") in cv.WORD_MODES else cv.WORD_AUTO,
            "pptx_refine": bool(s.get("powerpoint_provera_polozaja", True)),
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
            if it.watch_target:  # praćenje: izlaz iz pravila, bez pitanja (radi u pozadini)
                kw["out_dir"] = it.out_dir or it.path.parent
                kw["ask"] = None
            if self.test_password is not None:
                kw["password"] = self.test_password
            elif pdf_password.is_encrypted(it.path):  # samo šifrovani fajlovi idu u glavnu traku
                kw["ask_password"] = _PasswordPrompt(self, it, shared)
            return kw

        try:
            workers = max(0, int(s.get("brzina_procesi", 0)))
        except (TypeError, ValueError):
            workers = 0
        quality_on = bool(kwargs.pop("quality_check", True))
        return batch_runner.Options(out_dir=out_dir, ppt_mode=self.ppt_mode, convert_kwargs=kwargs, quality=quality_on,
                                    item_kwargs=item_kwargs, event_kwargs={"ocr_progress": "ocr"}, post=post,
                                    workers=workers, prepare=self._prepare_excel if excel_mode == "pick" else None)

    def _run_batch(self, todo: list[Item], opts: batch_runner.Options, out_dir, image_opts: dict, merge: bool,
                   post=None, layout=None):
        """Radni thread: slike se po želji spajaju u jedan PDF, ostalo ide kroz batch_runner.
        Sa rasporedom na papiru slike uvek idu u jedan PDF (i jedna slika, i bez „Spoji u jedan PDF“)."""
        emit = self.events.put
        if layout is not None:
            merge, image_opts = True, {**image_opts, "layout": layout}
        imgs = [i for i in todo if cv.kind_of(i.path) == cv.IMAGE and not i.watch_target] if merge else []
        if len(imgs) > 1 or (imgs and layout is not None):  # sve slike → jedan PDF, redom kao u listi
            todo = [i for i in todo if i not in imgs]
            for n, it in enumerate(imgs, start=1):
                emit(("start", it, n, len(imgs)))
            progress = lambda d, total: emit(("page", imgs[0], d, total))
            try:
                kw = opts.convert_kwargs
                dst = cv.merge_images([i.path for i in imgs], out_dir, image_opts=image_opts, progress=progress,
                                      opts=kw.get("opts"), ask=kw.get("ask"), reserved=kw.get("reserved"))
                if post:
                    dst = post(dst, progress=progress) or dst
                for it in imgs:
                    emit(("done", it, dst))
            except oo.Skipped as e:
                for it in imgs:
                    emit(("skipped", it, str(e)))
            except Exception as e:
                log.exception("Spajanje slika nije uspelo")
                import traceback

                for it in imgs:
                    emit(("error", it, str(e) or e.__class__.__name__, traceback.format_exc()))
        batch_runner.run(todo, opts, emit, self.cancel_event)

    def _ask_conflict(self, path: Path):
        """„Fajl već postoji“ (izlaz_sukob = pitaj): dijalog u glavnom thread-u."""
        if self.self_test:
            return "broj", False
        return settings_dialog.ask_conflict_from_thread(self.events.put, path, cancelled=self.cancel_event.is_set)

    def _prepare_excel(self, it: Item, emit) -> dict | None:
        """excel_mode = pick: pre izvoza korisnik bira tabele. None = fajl se preskače (Otkazano)."""
        if it.target != cv.EXCEL or not pr.is_all(it.pages) or self.self_test or it.watch_target:
            return {}   # sa izabranim stranama indeksi tabela ne bi odgovarali
        import contextlib

        import pdf_excel

        try:
            with contextlib.ExitStack() as stack:
                pdf = it.path
                if self.batch_ocr[0]:  # isti PDF kao pri izvozu (sken dobija tekst), inače izbor ne odgovara
                    import ocr

                    pdf = stack.enter_context(ocr.for_target(pdf, cv.EXCEL, lang=self.batch_ocr[1],
                                                             progress=lambda d, n: emit(("ocr", it, d, n))))
                tables = pdf_excel.list_tables(pdf)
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
                    batch = cli.parse_forwarded(ev[2])
                    if not all(o.background and not o.files for o in batch):  # --pozadina: ostaje skriven
                        self._bring_to_front()
                    for opts in batch:
                        self.open_request(opts)
                    continue
                if ev[0] == "pracenje":  # ("pracenje", putanja, cilj, izlaz) iz thread-a praćenja
                    self._add_watched(ev[1], ev[2], ev[3])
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
        elif kind == "quality":
            it.quality = ev[2]
        elif kind == "done":
            it.status, it.result, it.message = "done", ev[2], ""
            self.last_result = ev[2]
            if not it.watch_target:  # „otvori rezultat/fasciklu“ važi za ručne konverzije
                self.batch_results.append(ev[2])
            self.progress["value"] = float(self.progress["value"]) + 1  # step() bi se vratio na 0
            self._record(it, history.DONE, result=ev[2])
            if it.watch_target:
                self.watcher.finished(it.path, ev[2], True, it.watch_target)
                if self.tray:
                    self.tray.notify(t("Konvertovano: {f}", f=Path(ev[2]).name), t("Praćenje fascikli"))
        elif kind == "error":
            it.status, it.message = "error", ev[2]
            it.trace = ev[3] if len(ev) > 3 else ""
            self.progress["value"] = float(self.progress["value"]) + 1
            self._record(it, history.ERROR, error=ev[2])
            if it.watch_target:
                self.watcher.finished(it.path, None, False, it.watch_target)
        elif kind == "skipped":
            it.status, it.message = "skipped", ev[2]
            self.progress["value"] = float(self.progress["value"]) + 1
            if it.watch_target:
                self.watcher.finished(it.path, None, False, it.watch_target, kind="preskocen")
        elif kind == "cancelled":
            it.status = "cancelled"
            if it.started:  # otkazan usred rada; oni koji nisu ni počeli se ne beleže
                self._record(it, history.CANCELLED)
            if it.watch_target:
                self.watcher.finished(it.path, None, False, it.watch_target, kind="otkazan")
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
            if answer["result"]:
                self._set_setting("excel_one_sheet", bool(answer["result"][1]))
        finally:
            ready.set()  # radni thread ne sme da ostane da čeka

    def _record(self, it: Item, status: str, result=None, error: str | None = None):
        """Upis u istoriju konverzija (history nikad ne baca izuzetak)."""
        extra = {"strane": it.pages} if it.pages else {}
        if it.watch_target:
            extra["pracenje"] = True
        if it.quality and status == history.DONE:
            extra["kvalitet"] = it.quality.get("score")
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
            text = t("Gotovo! Konvertovano: {done}. Dvoklik na red otvara pregled.", done=done)
        if skipped and not self.cancel:
            text += "  " + t("{n} preskočeno", n=skipped)
        self.status.configure(text=text)
        self._refresh_buttons()
        self._show_detail()
        if not self.cancel and self.batch_results and not self.self_test and not self.background:
            try:
                oo.after_batch(self.batch_results, self.out_opts)
            except OSError:
                log.exception("Otvaranje rezultata nije uspelo")
        pending, self.layout_pending = self.layout_pending, None
        if pending and not self.cancel:   # „Napravi PDF“ iz rasporeda, kliknut dok je serija trajala
            self.root.after(200, lambda: self._start_pending_layout(*pending))
        if self.autostart_pending:
            self.autostart_pending = False
            if not self.cancel:
                self.root.after(200, self._autostart)
        if any(i.watch_target and i.status == "waiting" for i in self.items):
            self.root.after(500, self._start_watched)   # stigli iz praćenja dok je serija trajala
        elif (not self.cancel and not self.self_test and not self.background and not self.autostart_pending
              and not pending):
            self.root.after(400, lambda: self._ask_new_conversion(done, len(errors)))

    def _ask_new_conversion(self, done: int, errors: int):
        """Kraj serije: da li je korisnik završio? „Nova konverzija“ čisti celu listu."""
        if self._busy() or not self.items:
            return
        if errors:
            text = t("Konverzija je završena: {done} uspešno, {errors} sa greškom.", done=done, errors=errors)
        else:
            text = t("Konverzija je završena: {done} uspešno.", done=done)
        self.newbar_text.configure(text=text + "  " + t("Da li si završio i želiš novu konverziju? Lista će biti očišćena."))
        if self._result_folders() and not self.btn_out_folder.winfo_manager():
            self.btn_out_folder.pack(side="right", padx=(0, px(8)), after=self.btn_keep)
        elif not self._result_folders() and self.btn_out_folder.winfo_manager():
            self.btn_out_folder.pack_forget()
        if not self.newbar.winfo_manager():
            self.newbar.pack(side="bottom", fill="x", pady=(px(10), 0), after=self.bottom_bar)

    def _result_folders(self, limit: int = 5) -> list[tuple[Path, Path]]:
        """(fascikla, fajl koji se označi) za rezultate poslednje serije; jedna stavka po fascikli."""
        out: dict[str, tuple[Path, Path]] = {}
        for r in reversed(self.batch_results or ([self.last_result] if self.last_result else [])):
            if r and r.exists():
                out.setdefault(str(r.parent).lower(), (r.parent, r))
        return list(out.values())[:limit]

    def _open_result_folders(self):
        """Otvori fasciklu (ili fascikle) gde su sačuvani rezultati, sa označenim fajlom."""
        folders = self._result_folders()
        if not folders:
            self._open_folder()
            return
        for _, target in folders:
            subprocess.Popen(["explorer", "/select,", str(target)])

    def _hide_newbar(self):
        if self.newbar.winfo_manager():
            self.newbar.pack_forget()

    def _new_conversion(self):
        self._hide_newbar()
        self._clear()

    # ------------------------------------------------------------------ ažuriranje i zatvaranje

    def _update_blocker(self) -> str | None:
        """Za update_ui: ažuriranje zatvara aplikaciju, pa ne sme usred konverzije."""
        return t("Sačekaj da se konverzija završi, pa pokušaj ponovo.") if self._busy() else None

    def _quit_for_update(self):
        self._shutdown()

    def quit_app(self):
        self._quitting = True
        self._on_close()

    def _on_close(self):
        if self.tray and not self._quitting and self.watcher.running:
            self.root.withdraw()   # u pozadini: X samo sakriva prozor, praćenje radi dalje
            return
        if self._busy():
            if not messagebox.askyesno(t("Konverzija u toku"), t("Konverzija još traje. Da prekinem i zatvorim?")):
                return
            self.cancel = True
            self.cancel_event.set()
            batch_runner.abort_all()   # odmah gasi Office i pomoćne procese ove serije
        self._shutdown()

    def _shutdown(self):
        self._save()
        try:
            self.watcher.stop()
        except Exception:
            log.exception("Praćenje fascikli nije zaustavljeno")
        if self.tray:
            self.tray.stop()
            self.tray = None
        preview.close_all()
        try:
            import quality

            quality.cleanup()
        except Exception:
            pass
        single_instance.close()   # i pre ponovnog pokretanja (jezik): novi proces ne sme da prosledi ovom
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
    standalone = opts.selftest is not None or opts.test_error is not None
    if not standalone and not single_instance.acquire_or_forward(sys.argv[1:]):
        return  # fajlovi su predati prozoru koji je već otvoren
    if not standalone:
        try:  # posle pada: vrednost u registru, skriveni Office i privremene kopije
            cv.recover_after_crash()
        except Exception:
            log.exception("Oporavak posle prethodnog pokretanja nije uspeo")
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
    if opts.background:
        root.withdraw()   # bez treptaja prozora pri pokretanju sa Windowsom
    setup_display(root)
    applog.install_excepthooks(root)      # + Tk callback-ovi i greške iz thread-ova
    log.info("Pokrenuto: %s", applog.system_info(root))
    icon = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "ikona.ico"
    if icon.exists():
        try:
            root.iconbitmap(default=str(icon))
        except tk.TclError:
            pass
    if not standalone and account.required():
        if not account.signed_in():
            # zvanična aplikacija bez prijave ne radi: prvo e-mail, pa glavni prozor
            root.withdraw()
            theme.apply_theme(root, theme.load_mode())
            if not account_ui.sign_in(root):
                log.info("Prijava otkazana; aplikacija se zatvara")
                root.destroy()
                single_instance.close()
                return
            if not opts.background:
                root.deiconify()
        account.start_heartbeat()
    app = App(root)
    theme.apply_theme(root, theme.load_mode())
    theme.add_listener(lambda eff: app._draw_drop(False))
    if opts.selftest:  # --samotest <log> <docx|pptx|xlsx|images> fajlovi…: provera zapakovane aplikacije
        st = opts.selftest
        app.self_test = True
        root.after(500, lambda: _self_test(root, app, st))
    else:
        if not standalone:
            single_instance.start_listener(lambda batch: app.events.put(("forwarded", None, batch)))
        if opts.test_error:
            root.after(800, lambda: error_dialog.raise_test_error(root, opts.test_error))
        elif opts.files or opts.history or opts.tools:  # prevučeno na prečicu, „Pošalji u“, meni u Exploreru
            root.after(300, lambda: app.open_request(opts))
        if opts.background:
            app.background = True
            app.tray = watch_ui.start_tray(root, on_open=app.show_window, on_quit=app.quit_app,
                                           on_toggle=app.toggle_watch, is_paused=lambda: not app.watcher.running,
                                           icon_path=icon if icon.exists() else None)
            if app.tray is None:
                root.iconify()   # bez pystray-a: minimizovan prozor
        update_ui.start_auto_check(root, quit_app=app._quit_for_update, can_install=app._update_blocker)
        root.after(1200, lambda: update_ui.report_failed_install(root))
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
