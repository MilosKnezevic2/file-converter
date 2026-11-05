"""Red sa opcijama za OCR u glavnom prozoru: uključeno/isključeno i jezik prepoznavanja.

    s = load_settings()
    row = OcrOptions(parent, s, on_change=lambda: save_settings({**load_settings(), **row.settings()}))
    row.pack(fill="x")
    if row.active: ... row.lang ...          # lang=None: jezik iz Windows profila
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

import ui_common as ui
from i18n import t
from ui_common import C, Segmented, px

KEY_ENABLED = "ocr_ukljucen"   # bool, podrazumevano True
KEY_LANG = "ocr_jezik"         # oznaka jezika (npr. „sr-Latn-RS“) ili "" = jezik sistema


def languages() -> list[tuple[str, str]]:
    """Instalirani OCR jezici, ili [] kad Windows OCR nije dostupan (bez izuzetka)."""
    try:
        import ocr

        return ocr.languages()
    except Exception:
        return []


def progress_text(page: int, total: int) -> str:
    return t("Prepoznajem tekst (OCR): strana {n} od {total}…", n=page, total=total)


class OcrOptions(tk.Frame):
    def __init__(self, master, settings: dict, on_change=None, langs: list[tuple[str, str]] | None = None):
        super().__init__(master, bg=C["bg"])
        self.on_change = on_change
        self.langs = languages() if langs is None else langs
        self.enabled = bool(settings.get(KEY_ENABLED, True))   # želja korisnika; vidi active
        lang = settings.get(KEY_LANG) or ""
        self.lang: str | None = lang if any(tag == lang for tag, _ in self.langs) else None

        tk.Label(self, text=t("Skenirani PDF:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left")
        if not self.langs:
            tk.Label(self, text=t("Windows OCR nije dostupan, pa se skenirane strane ne pretvaraju u tekst."),
                     font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"]).pack(side="left", padx=(px(10), 0))
            return
        self.seg = Segmented(self, [("on", t("Prepoznaj tekst (OCR)")), ("off", t("Ostavi kao sliku"))],
                             "on" if self.enabled else "off", self._on_toggle)  # i18n: ne
        self.seg.pack(side="left", padx=(px(10), 0))

        self.lang_box = tk.Frame(self, bg=C["bg"])
        tk.Label(self.lang_box, text=t("Jezik:"), font=(ui.FONT, 10), bg=C["bg"],
                 fg=C["text"]).pack(side="left", padx=(px(16), px(6)))
        self._choices = [(None, t("Jezik sistema"))] + [(tag, name) for tag, name in self.langs]
        self.combo = ttk.Combobox(self.lang_box, state="readonly", font=(ui.FONT, 10),
                                  values=[name for _, name in self._choices],
                                  width=max(len(name) for _, name in self._choices) + 1)
        self.combo.current(next(i for i, (tag, _) in enumerate(self._choices) if tag == self.lang))
        self.combo.bind("<<ComboboxSelected>>", self._on_lang)
        self.combo.pack(side="left")
        self._show_lang()

    @property
    def active(self) -> bool:
        """OCR je uključen i Windows OCR postoji."""
        return self.enabled and bool(self.langs)

    def settings(self) -> dict:
        return {KEY_ENABLED: self.enabled, KEY_LANG: self.lang or ""}

    def _show_lang(self):
        if self.enabled:
            self.lang_box.pack(side="left")
        else:
            self.lang_box.pack_forget()

    def _on_toggle(self, key):
        self.enabled = key == "on"
        self._show_lang()
        if self.on_change:
            self.on_change()

    def _on_lang(self, _=None):
        self.lang = self._choices[self.combo.current()][0]
        if self.on_change:
            self.on_change()
