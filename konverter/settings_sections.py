"""Sekcije prozora „Podešavanja“ koje dodaje glavna aplikacija: Konverzija, OCR, Izgled i Dnevnik.

    settings_sections.register()     # pre settings_dialog.open_settings

Izlaz, PDF i Posle konverzije su u settings_dialog, Praćenje fascikli u watch_ui, Ažuriranje u
update_ui. Svaka sekcija upisuje samo svoje ključeve (collect), tek na „Sačuvaj“.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

import applog
import i18n
import settings_dialog
import theme
import ui_common as ui
from i18n import t
from ui_common import C, FlatButton, Segmented, px

WRAP = 430
SLIDE_SIZES = ("auto", "first", "16:9", "4:3", "A4")
WORKERS = ("0", "1", "2", "4")


def _label(parent, text, bold=False, muted=False, **kw):
    return tk.Label(parent, text=text, font=(ui.FONT, 9 if muted else 10, "bold" if bold else "normal"),
                    bg=C["card"], fg=C["muted"] if muted else C["text"], anchor="w", justify="left", **kw)


def _note(parent, text="", **kw):
    return _label(parent, text, muted=True, wraplength=px(WRAP), **kw)


def _check(parent, text, var):
    return tk.Checkbutton(parent, text=text, variable=var, font=(ui.FONT, 10), bg=C["card"], fg=C["text"],
                          activebackground=C["card"], selectcolor=C["card"], cursor="hand2", anchor="w",
                          justify="left", wraplength=px(WRAP))


class ConversionSection(tk.Frame):
    """Ređe opcije konverzije: veličina slajda (PDF → PowerPoint) i brzina."""

    def __init__(self, master, settings: dict):
        super().__init__(master, bg=C["card"])
        size = settings.get("powerpoint_slide_size", "auto")
        _label(self, t("Veličina slajda"), bold=True).pack(fill="x")
        _note(self, t("PDF → PowerPoint, izmenjivi slajdovi.")).pack(fill="x")
        self.size = Segmented(self, [("auto", t("Automatski")), ("first", t("Kao prva strana")), ("16:9", "16:9"),
                                     ("4:3", "4:3"), ("A4", "A4")],
                              size if size in SLIDE_SIZES else "auto", lambda k: self._size_hint())  # i18n: ne
        self.size.pack(anchor="w", pady=(px(6), 0))
        self.size_note = _note(self)
        self.size_note.pack(fill="x", pady=(px(4), 0))
        self._size_hint()

        self.orig_fonts = tk.BooleanVar(value=bool(settings.get("powerpoint_originalni_fontovi", True)))
        _check(self, t("Originalni fontovi iz PDF-a"), self.orig_fonts).pack(fill="x", pady=(px(12), 0))
        _note(self, t("Fontovi ugrađeni u PDF ugrađuju se i u PowerPoint i Word, pa tekst izgleda kao u originalu "
                      "i na računaru koji te fontove nema. U PDF-u su samo slova koja se u dokumentu pojavljuju: "
                      "novo slovo koga nema PowerPoint piše drugim fontom.")).pack(fill="x", pady=(px(4), 0))
        self.quality = tk.BooleanVar(value=bool(settings.get("kontrola_kvaliteta", True)))
        _check(self, t("Kontrola kvaliteta posle konverzije"), self.quality).pack(fill="x", pady=(px(10), 0))
        _note(self, t("PDF → Word, PowerPoint i Excel: rezultat se uporedi sa originalom (tekst, položaj, izgled). "
                      "Ocena je u koloni KVALITET; desni klik → „Kontrola kvaliteta…“ prikazuje razlike po stranama.")
              ).pack(fill="x", pady=(px(4), 0))
        self.refine = tk.BooleanVar(value=bool(settings.get("powerpoint_provera_polozaja", True)))
        _check(self, t("Proveri položaj teksta kroz Office"), self.refine).pack(fill="x", pady=(px(10), 0))
        _note(self, t("PDF → PowerPoint i PDF → Word (verni izgled): posle konverzije PowerPoint ili Word iscrta "
                      "dokument, a svaki red teksta se pomeri tačno na mesto iz PDF-a. Sporije, ali najverniji "
                      "raspored.")).pack(
            fill="x", pady=(px(4), 0))

        try:
            workers = str(max(0, int(settings.get("brzina_procesi", 0))))
        except (TypeError, ValueError):
            workers = "0"
        _label(self, t("Istovremene konverzije"), bold=True).pack(fill="x", pady=(px(18), 0))
        self.workers = Segmented(self, [("0", t("Automatski")), ("1", "1"), ("2", "2"), ("4", "4")],
                                 workers if workers in WORKERS else "0", lambda k: None)
        self.workers.pack(anchor="w", pady=(px(6), 0))
        _note(self, t("PDF u PowerPoint, Excel i slike radi se u više procesa odjednom. "
                      "Word i Office → PDF uvek idu jedan po jedan.")).pack(fill="x", pady=(px(4), 0))
        self.warm = tk.BooleanVar(value=bool(settings.get("brzina_topli_proces", True)))
        _check(self, t("Drži pomoćni proces spreman (prva konverzija kreće odmah, oko 80 MB memorije)"),
               self.warm).pack(fill="x", pady=(px(10), 0))

    def _size_hint(self):
        notes = {"auto": t("Najčešća veličina strane u PDF-u."),
                 "first": t("Veličina prve strane; strane druge veličine se umanje i centriraju.")}
        self.size_note.configure(text=notes.get(self.size.value,
                                                t("Stalna veličina; strane se umanje i centriraju.")))

    def collect(self, settings: dict):
        settings["powerpoint_slide_size"] = self.size.value
        settings["powerpoint_originalni_fontovi"] = bool(self.orig_fonts.get())
        settings["powerpoint_provera_polozaja"] = bool(self.refine.get())
        settings["kontrola_kvaliteta"] = bool(self.quality.get())
        settings["brzina_procesi"] = int(self.workers.value)
        settings["brzina_topli_proces"] = bool(self.warm.get())


class OcrSection(tk.Frame):
    """Prepoznavanje teksta u skeniranim PDF-ovima (Windows OCR)."""

    def __init__(self, master, settings: dict, langs: list[tuple[str, str]] | None = None):
        super().__init__(master, bg=C["card"])
        import ocr_ui

        self.langs = ocr_ui.languages() if langs is None else langs
        _note(self, t("Skenirani PDF (strana je samo slika) pre konverzije prolazi kroz prepoznavanje teksta "
                      "ugrađeno u Windows, pa Word, Excel i PowerPoint dobijaju pravi tekst. Sve se radi "
                      "lokalno.")).pack(fill="x")
        if not self.langs:
            _note(self, t("Windows OCR nije dostupan, pa se skenirane strane ne pretvaraju u tekst.")).pack(
                fill="x", pady=(px(12), 0))
            return
        enabled = bool(settings.get(ocr_ui.KEY_ENABLED, True))
        _label(self, t("Skenirani PDF:"), bold=True).pack(fill="x", pady=(px(14), 0))
        self.seg = Segmented(self, [("on", t("Prepoznaj tekst (OCR)")), ("off", t("Ostavi kao sliku"))],
                             "on" if enabled else "off", lambda k: self._show_lang())  # i18n: ne
        self.seg.pack(anchor="w", pady=(px(6), 0))

        self.lang_box = tk.Frame(self, bg=C["card"])
        _label(self.lang_box, t("Jezik:"), bold=True).pack(fill="x", pady=(px(14), 0))
        lang = settings.get(ocr_ui.KEY_LANG) or ""
        self.choices = [("", t("Jezik sistema"))] + list(self.langs)
        self.combo = ttk.Combobox(self.lang_box, state="readonly", font=(ui.FONT, 10),
                                  values=[name for _, name in self.choices],
                                  width=max(len(name) for _, name in self.choices) + 2)
        self.combo.current(next((i for i, (tag, _) in enumerate(self.choices) if tag == lang), 0))
        self.combo.pack(anchor="w", pady=(px(6), 0))
        _note(self.lang_box, t("Ako jezika nema na spisku, dodaj ga u Windowsu: Settings → Time & language → "
                               "Language (opcija „Optical character recognition“).")).pack(fill="x", pady=(px(6), 0))
        self._show_lang()

    def _show_lang(self):
        if self.seg.value == "on":
            self.lang_box.pack(fill="x")
        else:
            self.lang_box.pack_forget()

    def collect(self, settings: dict):
        if not self.langs:  # bez Windows OCR-a želja korisnika ostaje kakva je bila
            return
        import ocr_ui

        settings[ocr_ui.KEY_ENABLED] = self.seg.value == "on"
        settings[ocr_ui.KEY_LANG] = self.choices[max(0, self.combo.current())][0]


class AppearanceSection(tk.Frame):
    """Tema (odmah se vidi; „Otkaži“ vraća staru) i jezik (važi posle ponovnog otvaranja prozora)."""

    def __init__(self, master, settings: dict):
        super().__init__(master, bg=C["card"])
        self.saved = False
        self.orig_mode = settings.get(theme.SETTINGS_KEY, theme.current_mode())
        if self.orig_mode not in theme.MODES:
            self.orig_mode = theme.SISTEM
        _label(self, t("Tema"), bold=True).pack(fill="x")
        self.theme = Segmented(self, theme.mode_options(), self.orig_mode, self._preview)
        self.theme.pack(anchor="w", pady=(px(6), 0))
        _note(self, t("„Kao sistem“ prati svetli ili tamni režim Windowsa.")).pack(fill="x", pady=(px(4), 0))

        self.lang = None
        if not i18n.LOCKED:                  # jezik je zaključan (engleski za sve): nema izbora
            _label(self, t("Jezik"), bold=True).pack(fill="x", pady=(px(18), 0))
            self.lang = Segmented(self, i18n.choice_labels(), i18n.choice_from(settings),
                                  lambda k: self._lang_note())
            self.lang.pack(anchor="w", pady=(px(6), 0))
            self.lang_note = _note(self)
            self.lang_note.pack(fill="x", pady=(px(4), 0))
            self._lang_note()
        self.bind("<Destroy>", self._on_destroy, add="+")

    def _preview(self, mode):
        theme.apply_theme(self, mode)

    def _lang_note(self):
        change = i18n.resolve(self.lang.value) != i18n.language()
        self.lang_note.configure(text=t("Posle čuvanja prozor se ponovo otvara na izabranom jeziku, sa istom "
                                        "listom fajlova.") if change else
                                 t("„Kao sistem“ bira jezik Windowsa (srpski, španski ili nemački), "
                                   "inače engleski."))

    def _on_destroy(self, event):
        if event.widget is not self or self.saved or theme.current_mode() == self.orig_mode:
            return
        root, mode = self._root(), self.orig_mode   # „Otkaži“: vrati temu koja je bila
        root.after_idle(lambda: theme.apply_theme(root, mode))

    def collect(self, settings: dict):
        self.saved = True
        settings[theme.SETTINGS_KEY] = self.theme.value
        if self.lang is not None:
            settings[i18n.SETTING_KEY] = self.lang.value


class LogSection(tk.Frame):
    """Nivo dnevnika i fascikla sa dnevnikom."""

    def __init__(self, master, settings: dict):
        super().__init__(master, bg=C["card"])
        _note(self, t("Dnevnik beleži šta aplikacija radi i greške, da bi se problem lakše pronašao. "
                      "Ostaje samo na ovom računaru.")).pack(fill="x")
        level = str(settings.get(applog.LEVEL_KEY, "INFO")).upper()
        self.initial = "DEBUG" if level == "DEBUG" else "INFO"
        _label(self, t("Nivo zapisa"), bold=True).pack(fill="x", pady=(px(14), 0))
        self.level = Segmented(self, [("INFO", t("Uobičajen")), ("DEBUG", t("Detaljan"))], self.initial,
                               lambda k: None)
        self.level.pack(anchor="w", pady=(px(6), 0))
        _note(self, t("Detaljan zapis pomaže pri traženju greške, ali dnevnik brže raste.")).pack(
            fill="x", pady=(px(4), 0))
        path = applog.log_file() or (applog.log_dir() / "konverter.log")
        _label(self, t("Fajl dnevnika"), bold=True).pack(fill="x", pady=(px(18), 0))
        _note(self, str(path)).pack(fill="x", pady=(px(2), 0))
        FlatButton(self, t("Otvori fasciklu dnevnika"), applog.open_log_folder).pack(anchor="w", pady=(px(10), 0))

    def collect(self, settings: dict):
        if self.level.value != self.initial:  # ručno upisan WARNING/ERROR ostaje dok se ne promeni ovde
            settings[applog.LEVEL_KEY] = self.level.value


def register():
    """Sekcije aplikacije, redom posle Izlaz/PDF/Posle konverzije."""
    settings_dialog.register_section(t("Konverzija"), ConversionSection)
    settings_dialog.register_section(t("OCR"), OcrSection)
    settings_dialog.register_section(t("Izgled"), AppearanceSection)


def register_last():
    """Dnevnik ide na kraj (posle Praćenja fascikli i Ažuriranja)."""
    settings_dialog.register_section(t("Dnevnik"), LogSection)
