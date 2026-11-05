"""Prozor „Kontrola kvaliteta“: ocena konverzije, strane sa problemom i mapa razlika.

    quality_ui.open_report(root, src, result, report)

Levo: spisak strana (ocena, napomena), strane sa problemom su prve. Desno: za izabranu
stranu original, rezultat i mapa razlika (crveno = razlikuje se).
"""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import ttk

import quality
import ui_common as ui
from i18n import t
from ui_common import C, FlatButton, px

_open: dict[str, "QualityWindow"] = {}


def open_report(root, src, result, report: dict):
    key = str(result)
    win = _open.get(key)
    if win is not None and win.top.winfo_exists():
        win.top.deiconify()
        win.top.lift()
        return win
    win = QualityWindow(root, Path(src), Path(result), report)
    _open[key] = win
    return win


class QualityWindow:
    def __init__(self, root, src: Path, result: Path, report: dict):
        self.src, self.result, self.report = src, result, report
        self.top = tk.Toplevel(root)
        self.top.title(t("Kontrola kvaliteta — {name}", name=result.name))
        self.top.configure(bg=C["bg"])
        self.top.minsize(px(720), px(460))
        self.top.geometry(f"{px(1180)}x{px(640)}")
        self._photos = []
        self._job = 0
        self._build()
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.protocol("WM_DELETE_WINDOW", self._close)

    def _close(self):
        _open.pop(str(self.result), None)
        self.top.destroy()

    def _build(self):
        rep = self.report
        head = tk.Frame(self.top, bg=C["bg"])
        head.pack(fill="x", padx=px(16), pady=(px(14), px(6)))
        lvl = quality.level(rep)
        color = {"good": C["ok"], "ok": C["work"], "bad": C["err"]}.get(lvl, C["text"])
        tk.Label(head, text=f"{rep['score']} %", font=(ui.FONT_TITLE, 22, "bold"), bg=C["bg"], fg=color).pack(side="left")
        info = tk.Frame(head, bg=C["bg"])
        info.pack(side="left", padx=px(14))
        tk.Label(info, text=quality.summary(rep), font=(ui.FONT, 10), bg=C["bg"], fg=C["text"], anchor="w").pack(fill="x")
        flagged = quality.flagged(rep)
        note = (t("Sve strane su u redu.") if not flagged
                else t("Strana sa napomenom: {n}. Izaberi stranu da vidiš razlike.", n=len(flagged)))
        if rep.get("layout") == "flow":
            note += "  " + t("(Tok teksta: raspored se ne poredi, samo da li je sav tekst prenet.)")
        tk.Label(info, text=note, font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"], anchor="w").pack(fill="x")
        FlatButton(head, t("Otvori rezultat"), self._open_result).pack(side="right")

        body = tk.Frame(self.top, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=px(16), pady=(0, px(14)))
        left = tk.Frame(body, bg=C["card"])
        left.pack(side="left", fill="y")
        self.tree = ttk.Treeview(left, columns=("page", "score", "note"), show="headings", height=18,
                                 selectmode="browse")
        for col, text, w in (("page", t("STRANA"), 60), ("score", t("OCENA"), 60), ("note", t("NAPOMENA"), 300)):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=px(w), anchor="w", stretch=col == "note")
        sb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="y")
        self.tree.tag_configure("bad", foreground=C["err"])
        self.tree.tag_configure("ok", foreground=C["work"])
        pages = sorted(rep.get("pages", []), key=lambda p: (not p.get("issues"), p["page"]))
        for p in pages:
            score = p.get("score", 100)
            tag = "bad" if score < quality.OK else "ok" if p.get("issues") else ""
            label = str(p["page"]) if p["page"] else t("ceo dokument")
            self.tree.insert("", "end", iid=f"p{p['page']}", values=(label, f"{score} %",
                                                                     " · ".join(p.get("issues") or [t("u redu")])),
                             tags=(tag,))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._show())

        self.canvas = tk.Canvas(body, bg=C["bg"], highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True, padx=(px(12), 0))
        self.canvas.bind("<Configure>", lambda e: self._show())
        first = self.tree.get_children()
        if first:
            self.tree.selection_set(first[0])

    def _open_result(self):
        import os

        try:
            os.startfile(str(self.result))
        except OSError:
            pass

    def _show(self):
        sel = self.tree.selection()
        rendered = self.report.get("rendered")
        if not sel or not rendered:
            self.canvas.delete("all")
            if not rendered:
                self.canvas.create_text(px(20), px(20), anchor="nw", fill=C["muted"], font=(ui.FONT, 10),
                                        text=t("Za ovaj cilj nema poređenja izgleda."))
            return
        page = int(sel[0][1:])
        if page <= 0:
            return
        width = max(px(160), (self.canvas.winfo_width() - px(24)) // 3)
        self._job += 1
        job = self._job
        self.canvas.delete("all")
        self.canvas.create_text(px(10), px(10), anchor="nw", fill=C["muted"], font=(ui.FONT, 10),
                                text=t("Pripremam stranu {n}…", n=page))

        def work():
            try:
                imgs = quality.diff_images(self.src, rendered, page, width=width)
            except Exception:
                imgs = None
            self.top.after(0, lambda: self._draw(job, imgs))

        threading.Thread(target=work, daemon=True).start()

    def _draw(self, job, imgs):
        if job != self._job or not self.top.winfo_exists():
            return
        from PIL import ImageTk

        self.canvas.delete("all")
        if not imgs:
            self.canvas.create_text(px(10), px(10), anchor="nw", fill=C["muted"], font=(ui.FONT, 10),
                                    text=t("Strana ne postoji u rezultatu."))
            return
        self._photos = [ImageTk.PhotoImage(im) for im in imgs]
        x = 0
        for title, ph in zip((t("Original"), t("Rezultat"), t("Razlike")), self._photos):
            self.canvas.create_text(x, 0, anchor="nw", text=title, fill=C["text"], font=(ui.FONT, 10, "bold"))
            self.canvas.create_image(x, px(22), anchor="nw", image=ph)
            x += ph.width() + px(12)
