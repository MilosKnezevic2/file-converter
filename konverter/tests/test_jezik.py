"""Test funkcije #14 (engleski jezik): py -I -X utf8 konverter\\tests\\test_jezik.py

Proverava i18n.py (t, tn, izbor jezika, čuvanje izbora), katalog i18n_en.py,
tools\\i18n_check.py i spisak izmena iz integracione beleške 14-jezik.md: izmene se
primenjuju na KOPIJU app.pyw / converter.py / pdf_pptx.py u %TEMP%\\kf_jezik, kopija se
proverava alatom i pokreće u skrivenom Tk prozoru na engleskom i srpskom.
"""

from __future__ import annotations

import ast
import contextlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SRC = HERE.parent
TOOLS = SRC.parent / "tools"
sys.path.insert(0, str(SRC))
sys.path.insert(0, str(TOOLS))

import i18n  # noqa: E402
import i18n_check  # noqa: E402
import ui_common  # noqa: E402

WORK = Path(os.environ.get("TEMP", tempfile.gettempdir())) / "kf_jezik"

# (fajl, stari tekst, novi tekst, koliko puta se stari tekst javlja) — isti spisak je u 14-jezik.md
REPLACEMENTS: list[tuple[str, str, str, int]] = [
    # ---------------------------------------------------------------- app.pyw
    ("app.pyw",
     "from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402\n",
     "from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402\n"
     "import i18n  # noqa: E402\n"
     "from i18n import t, tn  # noqa: E402\n", 1),
    ("app.pyw", 'root.title("Konverter fajlova")', 'root.title(t("Konverter fajlova"))', 1),
    ("app.pyw", '        head.pack(fill="x")\n', '        head.pack(fill="x")\n        self._build_language(head)\n', 1),
    ("app.pyw", 'tk.Label(head, text="Konverter fajlova",', 'tk.Label(head, text=t("Konverter fajlova"),', 1),
    ("app.pyw", 'text="PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru",',
     'text=t("PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru"),', 1),
    ("app.pyw", 'text="PDF pretvori u:"', 'text=t("PDF pretvori u:")', 1),
    ("app.pyw", 'text="Slajdovi:"', 'text=t("Slajdovi:")', 1),
    ("app.pyw", '[(cv.PPT_EDITABLE, "Izmenjivi"), (cv.PPT_IMAGES, "Kao slike")]',
     '[(cv.PPT_EDITABLE, t("Izmenjivi")), (cv.PPT_IMAGES, t("Kao slike"))]', 1),
    ("app.pyw", 'text="FAJL"', 'text=t("FAJL")', 1),
    ("app.pyw", 'text="KONVERZIJA"', 'text=t("KONVERZIJA")', 1),
    ("app.pyw", 'text="STATUS"', 'text=t("STATUS")', 1),
    ("app.pyw", 'text="Još nema fajlova. Prevuci ih gore ili klikni na polje."',
     'text=t("Još nema fajlova. Prevuci ih gore ili klikni na polje.")', 1),
    ("app.pyw", 'text="Sačuvaj:"', 'text=t("Sačuvaj:")', 1),
    ("app.pyw", '(("same", "pored originala"), ("custom", "u fasciklu"))',
     '(("same", t("pored originala")), ("custom", t("u fasciklu")))', 1),
    ("app.pyw", 'text="Spremno."', 'text=t("Spremno.")', 2),
    ("app.pyw", 'FlatButton(bottom, "Konvertuj",', 'FlatButton(bottom, t("Konvertuj"),', 1),
    ("app.pyw", 'FlatButton(bottom, "Otvori fasciklu",', 'FlatButton(bottom, t("Otvori fasciklu"),', 1),
    ("app.pyw", 'FlatButton(bottom, "Očisti listu",', 'FlatButton(bottom, t("Očisti listu"),', 1),
    ("app.pyw", 'text="Prevuci fajlove ovde ili klikni da ih izabereš",',
     'text=t("Prevuci fajlove ovde ili klikni da ih izabereš"),', 1),
    ("app.pyw", 'text="PDF · Word · PowerPoint · Excel  (može i cela fascikla)",',
     'text=t("PDF · Word · PowerPoint · Excel  (može i cela fascikla)"),', 1),
    ("app.pyw", 'cv.WORD: "Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš.",',
     'cv.WORD: t("Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš."),', 1),
    ("app.pyw", 'cv.EXCEL: "Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“).",',
     'cv.EXCEL: t("Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“)."),', 1),
    ("app.pyw", 'hints[cv.PPT] = ("Tekst, oblici,', 'hints[cv.PPT] = t("Tekst, oblici,', 1),
    ("app.pyw", 'hints[cv.PPT] = "Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati."',
     'hints[cv.PPT] = t("Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati.")', 1),
    ("app.pyw", 'hints[self.pdf_target] + "   Word, PowerPoint i Excel fajlovi uvek idu u PDF."',
     'hints[self.pdf_target] + "   " + t("Word, PowerPoint i Excel fajlovi uvek idu u PDF.")', 1),
    ("app.pyw", 'title="Izaberi fajlove",', 'title=t("Izaberi fajlove"),', 1),
    ("app.pyw", '("Podržani fajlovi", ', '(t("Podržani fajlovi"), ', 1),
    ("app.pyw", 'self.status.configure(text=f"Preskočeno {skipped} fajl(ova) koji nisu podržani.")',
     'self.status.configure(text=tn(skipped, "Preskočen je {n} nepodržan fajl.", "Preskočena su {n} nepodržana fajla.",\n'
     '                                         "Preskočeno je {n} nepodržanih fajlova."))', 1),
    ("app.pyw", '"waiting": "Čeka",', '"waiting": t("Čeka"),', 1),
    ("app.pyw", '"working": it.message or "Konvertujem…",', '"working": it.message or t("Konvertujem…"),', 1),
    ("app.pyw", '"done": f"✓ Gotovo — {it.result.name}" if it.result else "✓ Gotovo",',
     '"done": t("✓ Gotovo — {name}", name=it.result.name) if it.result else t("✓ Gotovo"),', 1),
    ("app.pyw", '"cancelled": "Otkazano",', '"cancelled": t("Otkazano"),', 1),
    ("app.pyw", 'title="Gde da sačuvam konvertovane fajlove?"', 'title=t("Gde da sačuvam konvertovane fajlove?")', 1),
    ("app.pyw",
     '        save_settings({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,\n',
     '        save_settings({**load_settings(), "pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,\n', 1),
    ("app.pyw", 'text=f"Sačuvano: {it.result}   (dvoklik otvara fajl)"',
     'text=t("Sačuvano: {path}   (dvoklik otvara fajl)", path=it.result)', 1),
    ("app.pyw", 'self.btn_go.set_text("Otkaži" if busy else "Konvertuj")',
     'self.btn_go.set_text(t("Otkaži") if busy else t("Konvertuj"))', 1),
    ("app.pyw", 'self.status.configure(text="Otkazujem…")', 'self.status.configure(text=t("Otkazujem…"))', 1),
    ("app.pyw", 'messagebox.showerror("Fascikla ne postoji", f"Fascikla „{out_dir}“ ne postoji. Izaberi drugu.")',
     'messagebox.showerror(t("Fascikla ne postoji"), t("Fascikla „{path}“ ne postoji. Izaberi drugu.", path=out_dir))', 1),
    ("app.pyw", 'self.dialog_message = "Konverzija je trajala predugo pa je prekinuta."',
     'self.dialog_message = t("Konverzija je trajala predugo pa je prekinuta.")', 1),
    ("app.pyw", 'it.status, it.message = "working", "Konvertujem…"', 'it.status, it.message = "working", t("Konvertujem…")', 1),
    ("app.pyw", 'self.status.configure(text=f"Konvertujem {ev[2]} od {ev[3]}: {it.path.name}")',
     'self.status.configure(text=t("Konvertujem {n} od {total}: {name}", n=ev[2], total=ev[3], name=it.path.name))', 1),
    ("app.pyw", 'it.message = f"Strana {ev[2]} od {ev[3]}…"',
     'it.message = t("Strana {page} od {total}…", page=ev[2], total=ev[3])', 1),
    ("app.pyw", 'text = "Otkazano."', 'text = t("Otkazano.")', 1),
    ("app.pyw", 'text = f"Završeno: {done} uspešno, {len(errors)} sa greškom. Klikni na red sa greškom za detalje."',
     'text = t("Završeno: {done} uspešno, {errors} sa greškom. Klikni na red sa greškom za detalje.",\n'
     '                     done=done, errors=len(errors))', 1),
    ("app.pyw", 'text = f"Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl."',
     'text = t("Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl.", done=done)', 1),
    ("app.pyw", 'messagebox.askyesno("Konverzija u toku", "Konverzija još traje. Da prekinem i zatvorim?")',
     'messagebox.askyesno(t("Konverzija u toku"), t("Konverzija još traje. Da prekinem i zatvorim?"))', 1),
    ("app.pyw", "    def _draw_drop(self, active: bool):\n",
     '''    # ------------------------------------------------------------------ jezik

    def _build_language(self, parent):
        box = tk.Frame(parent, bg=C["bg"])
        box.pack(side="right", anchor="n", pady=(px(4), 0))
        tk.Label(box, text=t("Jezik:"), font=(ui.FONT, 9), bg=C["bg"], fg=C["muted"]).pack(side="left", padx=(0, px(8)))
        self.lang_choice = i18n.choice_from(load_settings())
        self.lang_seg = Segmented(box, i18n.choice_labels(), self.lang_choice, self._on_language)
        self.lang_seg.pack(side="left")

    def _on_language(self, choice):
        if self._busy():
            self.lang_seg.value = self.lang_choice
            self.lang_seg._paint()
            messagebox.showinfo(t("Konverzija u toku"), t("Jezik ne može da se promeni dok traje konverzija."))
            return
        self.lang_choice = choice
        self._save()
        i18n.save_choice(choice)
        if i18n.resolve(choice) != i18n.language():
            self._restart()

    def _restart(self):
        """Novi jezik važi od sledećeg pokretanja: pokreni aplikaciju ponovo sa istom listom fajlova."""
        files = [str(it.path) for it in self.items if it.status != "done"]
        cmd = i18n.relaunch_command(__file__, files)
        if len(subprocess.list2cmdline(cmd)) > 30000:  # granica dužine komandne linije u Windowsu
            cmd = i18n.relaunch_command(__file__)
        if "single_instance" in sys.modules:  # beleška 05: pusti mutex, inače bi novi proces poslao fajlove ovom
            sys.modules["single_instance"].close()
        self.root.destroy()
        subprocess.Popen(cmd, close_fds=True)

    def _draw_drop(self, active: bool):
''', 1),
    ("app.pyw", "def main():\n    try:\n",
     "def main():\n    i18n.init()  # jezik iz podešavanja, pre prvog prozora i poruke\n    try:\n", 1),

    # ---------------------------------------------------------------- converter.py
    ("converter.py", "from pathlib import Path\n", "from pathlib import Path\n\nfrom i18n import t\n", 1),
    ("converter.py",
     '        return (f"{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} "\n'
     '                f"jednom ručno, klikni „Accept“ i pokušaj ponovo.")',
     '        return t("{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} "\n'
     '                 "jednom ručno, klikni „Accept“ i pokušaj ponovo.", app=app)', 1),
    ("converter.py",
     'return f"{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo."',
     'return t("{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo.", app=app)', 1),
    ("converter.py",
     '    return (f"{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u "\n'
     '            f"{app}-u da vidiš o čemu se radi.")',
     '    return t("{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u "\n'
     '             "{app}-u da vidiš o čemu se radi.", app=app, title=title)', 1),
    ("converter.py", 'raise ConversionError(f"Ne mogu da pokrenem {name}: {_com_message(e)}") from e',
     'raise ConversionError(t("Ne mogu da pokrenem {app}: {error}", app=name, error=_com_message(e))) from e', 1),
    ("converter.py", 'raise ConversionError("Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. "',
     'raise ConversionError(t("Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. "', 1),
    ("converter.py", '"Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.") from e',
     '"Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.")) from e', 1),
    ("converter.py", 'raise ConversionError("PDF nema nijednu stranu.")', 'raise ConversionError(t("PDF nema nijednu stranu."))', 1),
    ("converter.py", 'raise ConversionError("PDF je zaštićen lozinkom.") from e',
     'raise ConversionError(t("PDF je zaštićen lozinkom.")) from e', 2),
    ("converter.py", 'raise ConversionError(f"Ne mogu da otvorim PDF: {e}") from e',
     'raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=e)) from e', 1),
    ("converter.py", 'raise ConversionError(f"Ne mogu da otvorim PDF: {msg}") from e',
     'raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=msg)) from e', 1),
    ("converter.py", 'ws = wb.create_sheet(f"Strana {page_no} - T{per_page[page_no]}"[:31])',
     'ws = wb.create_sheet(t("Strana {p} - T{n}", p=page_no, n=per_page[page_no])[:31])', 1),
    ("converter.py", 'ws = wb.create_sheet(f"Strana {page_no}" + (" - tekst" if tables else ""))',
     'ws = wb.create_sheet(t("Strana {p} - tekst", p=page_no) if tables else t("Strana {p}", p=page_no))', 1),
    ("converter.py", '"PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel."',
     't("PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel.")', 1),
    ("converter.py", 'raise ConversionError("Fajl ne postoji.")', 'raise ConversionError(t("Fajl ne postoji."))', 1),
    ("converter.py", 'raise ConversionError(f"Format {src.suffix} nije podržan.")',
     'raise ConversionError(t("Format {ext} nije podržan.", ext=src.suffix))', 1),
    ("converter.py", 'raise ConversionError(f"Konverzija {TARGET_LABELS[kind]} → {TARGET_LABELS[target]} nije podržana.")',
     'raise ConversionError(t("Konverzija {src} → {dst} nije podržana.", src=TARGET_LABELS[kind],\n'
     '                                 dst=TARGET_LABELS[target]))', 1),
    ("converter.py", 'raise ConversionError("Konverzija nije napravila izlazni fajl.")',
     'raise ConversionError(t("Konverzija nije napravila izlazni fajl."))', 1),
    ("converter.py", 'print("Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]")',
     'print(t("Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]"))', 1),
    ("converter.py", 'print("GREŠKA", f, "-", err)', 'print(t("GREŠKA"), f, "-", err)', 1),

    # ---------------------------------------------------------------- pdf_pptx.py
    ("pdf_pptx.py", "import pdf_pptx_shapes as shapes_mod\n", "import pdf_pptx_shapes as shapes_mod\nfrom i18n import t\n", 1),
    ("pdf_pptx.py", 'raise RuntimeError("PDF je zaštićen lozinkom.")', 'raise RuntimeError(t("PDF je zaštićen lozinkom."))', 1),
    ("pdf_pptx.py", 'raise RuntimeError("PDF nema nijednu stranu.")', 'raise RuntimeError(t("PDF nema nijednu stranu."))', 1),
]

INTEGRATED = ("app.pyw", "converter.py", "pdf_pptx.py", "ui_common.py")


def apply_replacements(folder: Path) -> list[str]:
    """Primeni REPLACEMENTS na fajlove u folder; vraća spisak problema (prazno = sve u redu).
    Fajl koji već koristi t() (integrisan) sme da nema stari tekst: ta stavka je već primenjena."""
    problems = []
    texts = {name: (folder / name).read_text(encoding="utf-8") for name in {r[0] for r in REPLACEMENTS}}
    for name, old, new, count in REPLACEMENTS:
        found = texts[name].count(old)
        integrated = re.search(r"^from i18n import t\b", texts[name], re.M)
        if integrated and (found == 0 or new.startswith(old) or new.endswith(old)):
            continue  # zamena ili umetanje uz „sidro“ je već urađeno (sidro u integrisanom fajlu ostaje)
        if found != count:
            problems.append(f"{name}: očekivano {count}×, nađeno {found}×: {old[:70]!r}")
            continue
        texts[name] = texts[name].replace(old, new)
    for name, text in texts.items():
        (folder / name).write_text(text, encoding="utf-8")
    return problems


# ---------------------------------------------------------------- testovi

def test_t_and_tn():
    i18n.set_language("sr")
    assert i18n.language() == "sr"
    assert i18n.t("Konvertuj") == "Konvertuj"
    assert i18n.t("Konvertujem {n} od {total}: {name}", n=2, total=5, name="a.pdf") == "Konvertujem 2 od 5: a.pdf"
    i18n.set_language("en")
    assert i18n.language() == "en"
    assert i18n.t("Konvertuj") == "Convert"
    assert i18n.t("Konvertujem {n} od {total}: {name}", n=2, total=5, name="a.pdf") == "Converting 2 of 5: a.pdf"
    assert i18n.t("Ovo nema prevod {x}", x=1) == "Ovo nema prevod 1"           # bez prevoda ostaje srpski
    # Pokvaren prevod (pogrešan placeholder) ne obara aplikaciju: vraća se srpski tekst
    cat = i18n._catalog("en")
    cat["Test {a}"] = "Broken {b}"
    try:
        assert i18n.t("Test {a}", a=7) == "Test 7"
    finally:
        del cat["Test {a}"]

    sr = ("{n} fajl", "{n} fajla", "{n} fajlova")
    i18n.set_language("sr")
    got = {n: i18n.tn(n, *sr) for n in (0, 1, 2, 4, 5, 11, 12, 14, 21, 22, 25, 101, 111, 112, 1001)}
    assert got == {0: "0 fajlova", 1: "1 fajl", 2: "2 fajla", 4: "4 fajla", 5: "5 fajlova", 11: "11 fajlova",
                   12: "12 fajlova", 14: "14 fajlova", 21: "21 fajl", 22: "22 fajla", 25: "25 fajlova",
                   101: "101 fajl", 111: "111 fajlova", 112: "112 fajlova", 1001: "1001 fajl"}, got
    key = ("Preskočen je {n} nepodržan fajl.", "Preskočena su {n} nepodržana fajla.",
           "Preskočeno je {n} nepodržanih fajlova.")
    assert i18n.tn(3, *key) == "Preskočena su 3 nepodržana fajla."
    i18n.set_language("en")
    assert i18n.tn(1, *key) == "Skipped 1 unsupported file."
    assert i18n.tn(21, *key) == "Skipped 21 unsupported files."
    assert i18n.tn(0, *key) == "Skipped 0 unsupported files."
    assert i18n.tn(5, *sr) == "5 files"                                     # „{n} fajl“ ima prevod
    raw = ("{n} stvarčica", "{n} stvarčice", "{n} stvarčica")
    assert i18n.tn(5, *raw) == "5 stvarčica"                                # bez prevoda: srpski oblik
    assert i18n.t(key[0], n=1) == "Skipped 1 unsupported file."             # tn-ključ preko t(): jednina
    assert [i18n.plural_form(n, "en") for n in (0, 1, 2)] == [1, 0, 1]
    i18n.set_language("sr")


def test_language_choice():
    sr_ids = (0x081A, 0x241A, 0x0C1A, 0x281A, 0x041A, 0x101A, 0x141A, 0x201A, 0x2C1A, 0x301A)  # sr, hr, bs, sr-ME
    en_ids = (0x0409, 0x0809, 0x040C, 0x0424, 0x042F, 0x0419, 0x0000)
    assert all(i18n.language_for_langid(x) == "sr" for x in sr_ids)
    assert all(i18n.language_for_langid(x) == "en" for x in en_ids)
    assert all(i18n.language_for_langid(x) == "es" for x in (0x0C0A, 0x080A, 0x040A))   # es-ES, es-MX
    assert all(i18n.language_for_langid(x) == "de" for x in (0x0407, 0x0C07, 0x0807))   # de-DE, de-AT, de-CH
    system = i18n.system_language()
    assert system in ("sr", "en", "es", "de")
    assert [c for c, _ in i18n.choice_labels()] == ["en", "sr", "es", "de", "sistem"]

    old_env = os.environ.pop(i18n.ENV_KEY, None)
    try:
        assert i18n.LOCKED is None
        assert i18n.init({}) == "en"                                   # podrazumevano: engleski
        for code in ("en", "sr", "es", "de"):
            assert i18n.init({"jezik": code}) == code and i18n.language() == code
        assert i18n.init({"jezik": "sistem"}) == system
        assert i18n.init({"jezik": "fr"}) == "en" and i18n.choice_from({"jezik": "fr"}) == "en"
        os.environ[i18n.ENV_KEY] = "en"
        assert i18n.init({"jezik": "sr"}) == "en"                     # testovi biraju jezik okruženjem
        os.environ.pop(i18n.ENV_KEY)
        locked, i18n.LOCKED = i18n.LOCKED, "en"                     # zaključan jezik (ako se ikad uključi)
        assert i18n.init({"jezik": "de"}) == "en"
        i18n.LOCKED = locked
    finally:
        i18n.LOCKED = None
        os.environ.pop(i18n.ENV_KEY, None)
        if old_env is not None:
            os.environ[i18n.ENV_KEY] = old_env
    i18n.set_language("sistem")
    assert i18n.language() == system
    i18n.set_language("sr")

    i18n.set_language("en")
    assert i18n.choice_labels() == [("en", "English"), ("sr", "Srpski"), ("es", "Español"), ("de", "Deutsch"),
                                    ("sistem", "Same as system")]
    i18n.set_language("sr")
    assert i18n.choice_labels()[-1] == ("sistem", "Kao sistem")
    i18n.set_language("de")
    assert i18n.choice_labels()[-1][1] != "Kao sistem"                  # nemački prevod postoji
    i18n.set_language("sr")

    # Čuvanje izbora ne briše ostala podešavanja (privremeni fajl umesto pravog)
    orig = ui_common.SETTINGS_FILE
    ui_common.SETTINGS_FILE = WORK / "podesavanja.json"
    try:
        ui_common.save_settings({"pdf_target": "xlsx", "out_mode": "same"})
        i18n.save_choice("en")
        s = ui_common.load_settings()
        assert s == {"pdf_target": "xlsx", "out_mode": "same", "jezik": "en"}, s
        i18n.save_choice("glupost")
        assert ui_common.load_settings()["jezik"] == "en"          # neispravan izbor: podrazumevani engleski
        assert i18n.init() in ("sr", "en")
    finally:
        ui_common.SETTINGS_FILE = orig
    i18n.set_language("sr")


def test_relaunch_command():
    script = SRC / "app.pyw"
    cmd = i18n.relaunch_command(script, [Path("C:/a b/x.pdf"), "y.docx"])
    assert Path(cmd[0]).name.lower() in ("pythonw.exe", "python.exe"), cmd
    assert cmd[1:] == [str(script), str(Path("C:/a b/x.pdf")), "y.docx"], cmd
    sys.frozen = True
    try:
        assert i18n.relaunch_command(script, ["a.pdf"]) == [sys.executable, "a.pdf"]
    finally:
        del sys.frozen


def test_catalog():
    path = SRC / "i18n_en.py"
    tree = ast.parse(path.read_text(encoding="utf-8"))
    d = next(n.value for n in ast.walk(tree) if isinstance(n, ast.AnnAssign) and isinstance(n.value, ast.Dict))
    keys = [k.value for k in d.keys]
    dupes = {k for k in keys if keys.count(k) > 1}
    assert not dupes, dupes
    from i18n_en import MESSAGES

    assert len(MESSAGES) > 300
    for key, val in MESSAGES.items():
        forms = [val] if isinstance(val, str) else list(val)
        assert isinstance(val, str) or (isinstance(val, tuple) and len(val) == 2), key
        assert all(isinstance(f, str) and f.strip() for f in forms), key
        want = i18n_check.placeholders(key)
        for f in forms:
            got = i18n_check.placeholders(f)
            assert got <= want | {"n"} and (not isinstance(val, str) or got == want), (key, f)
            assert not i18n_check.SERBIAN.search(f), (key, f)        # prevod nije ostao na srpskom
    # Svaki prevod mora da se formatira istim argumentima kao srpski ključ
    i18n.set_language("en")
    for key in MESSAGES:
        args = {p: 1 for p in i18n_check.placeholders(key)}
        if args:
            i18n.t(key, **args)
    i18n.set_language("sr")


def test_checker_on_sample():
    """Alat nalazi ključ bez prevoda, f-string u t(), loš placeholder i neumotan tekst."""
    root = WORK / "uzorak"
    root.mkdir(parents=True, exist_ok=True)
    (root / "i18n_en.py").write_text(
        'MESSAGES = {"Zdravo": "Hello", "Broj {n}": "Number {x}", "{n} fajl": ("{n} file", "{n} files")}\n',
        encoding="utf-8")
    (root / "modul.py").write_text('''"""Docstring sa slovima čćšđž se ne prijavljuje."""
import re
import tkinter as tk
from tkinter import messagebox
from i18n import t, tn
from applog import log

PATTERN = re.compile(r"štamp|čeka")
STATUS = {"waiting": "x"}


def ui(root, n, name):
    tk.Label(root, text=t("Zdravo"))
    tk.Label(root, text=t("Nema prevoda"))
    tk.Label(root, text=t("Broj {n}", n=n))
    tk.Label(root, text=tn(n, "{n} fajl", "{n} fajla", "{n} fajlova"))
    tk.Label(root, text=t(f"Loše {name}"))
    tk.Label(root, text="Gotovo")
    tk.Label(root, text="Ovo je neprevedeno")
    tk.Label(root, text="Namerno", font=("Segoe UI", 10, "bold"))  # i18n: ne
    messagebox.showerror("Greška", f"Ne mogu da otvorim {name}")
    log.info("Konvertujem %s – ovo je dnevnik", name)
    if STATUS.get("waiting") == "Čeka":
        pass
    for key, txt in (("same", "pored originala"),):
        pass
    raise ValueError("Neispravan opseg")


if __name__ == "__main__":
    print("GREŠKA")
''', encoding="utf-8")
    r = i18n_check.check(root)
    assert set(r["missing"]) == {"Nema prevoda"}, r["missing"]
    assert [f.text for f in r["mismatch"]] == ["Broj {n}"], r["mismatch"]
    assert len(r["dynamic"]) == 1 and "Loše {name}" in r["dynamic"][0].hint, r["dynamic"]
    texts = sorted(f.text for f in r["untranslated"])
    assert texts == sorted(["Gotovo", "Ovo je neprevedeno", "Greška", "Ne mogu da otvorim {}", "Neispravan opseg"]), texts
    hint = next(f.hint for f in r["untranslated"] if f.text == "Ne mogu da otvorim {}")
    assert hint == 't("Ne mogu da otvorim {name}", name=name)', hint
    with contextlib.redirect_stdout(io.StringIO()) as out:
        assert i18n_check.main(["--putanja", str(root), "--spisak"]) == 1
    assert '"Nema prevoda": "",' in out.getvalue(), out.getvalue()
    (root / "modul.py").write_text('from i18n import t\nX = t("Zdravo")\n', encoding="utf-8")
    with contextlib.redirect_stdout(io.StringIO()) as out:
        assert i18n_check.main(["--putanja", str(root), "--visak"]) == 0
    assert "'Broj {n}'" in out.getvalue()


DRIVER = r'''
import json, sys, importlib.util, importlib.machinery, tkinter as tk
from pathlib import Path
src, lang = Path(sys.argv[1]), sys.argv[2]
sys.path.insert(0, str(src))
import i18n, ui_common
i18n.set_language(lang)
ui_common.SETTINGS_FILE = src / "podesavanja.json"
loader = importlib.machinery.SourceFileLoader("app_kopija", str(src / "app.pyw"))
spec = importlib.util.spec_from_loader("app_kopija", loader)
app_mod = importlib.util.module_from_spec(spec)
sys.modules['app_kopija'] = app_mod
loader.exec_module(app_mod)
app_mod.TkinterDnD = None
import converter as cv, pdf_pptx
root = tk.Tk()
root.withdraw()
ui_common.setup_display(root)
a = app_mod.App(root)
out = {"title": root.title(), "go": a.btn_go.cget("text"), "status": a.status.cget("text"),
       "heading": a.tree.heading("file")["text"], "empty": a.empty.cget("text"), "hint": a.hint.cget("text"),
       "lang": [lbl for _, lbl in i18n.choice_labels()], "lang_value": a.lang_choice}
a._add_paths([str(src / "nepoznat.xyz")])
out["skipped"] = a.status.cget("text")
a._add_paths([str(src / "a.pdf")])
out["row"] = list(a.tree.item(a.items[0].iid)["values"])
a.items[0].status, a.items[0].message = "error", "x"
a._refresh_buttons()
out["go2"] = a.btn_go.cget("text")
restarts = []
a._restart = lambda: restarts.append(i18n.language())
a._on_language(lang)          # izbor jezika je u Podešavanja → Izgled; čuvanje zove App._on_language
out["restart_same"] = len(restarts)
a._on_language("sr" if lang == "en" else "en")
out["restart_other"] = len(restarts)
out["settings"] = json.loads((src / "podesavanja.json").read_text(encoding="utf-8"))
out["explain"] = cv.explain_dialog("Word", "Microsoft Office Activation Wizard")
for args in ((src / "nema.pdf", "docx"), (src / "x.txt", "pdf")):
    try:
        cv.convert(None, *args)
    except cv.ConversionError as e:
        out.setdefault("errors", []).append(str(e))
try:
    pdf_pptx.convert(src / "zakljucan.pdf", src / "z.pptx")
except RuntimeError as e:
    out["pptx_error"] = str(e)
root.destroy()
print("JSON" + json.dumps(out, ensure_ascii=False))
'''


def test_integration_copy():
    copy = WORK / "kopija"
    if copy.exists():
        shutil.rmtree(copy)
    copy.mkdir(parents=True)
    for path in list(SRC.glob("*.py")) + list(SRC.glob("*.pyw")):  # app.pyw i converter.py uvoze ostale module
        shutil.copy2(path, copy / path.name)
    problems = apply_replacements(copy)
    assert not problems, "Beleška 14-jezik.md ne odgovara trenutnom kodu:\n" + "\n".join(problems)
    for name in ("app.pyw", "converter.py", "pdf_pptx.py"):
        compile((copy / name).read_text(encoding="utf-8"), name, "exec")

    r = i18n_check.check(copy)
    in_scope = lambda rel: rel in INTEGRATED
    missing = [k for k, where in r["missing"].items() if any(in_scope(w[0]) for w in where)]
    assert not missing, missing[:10]
    assert not r["mismatch"], [(f.file, f.text, f.hint) for f in r["mismatch"]]
    left = [f for f in r["untranslated"] if in_scope(f.file)
            and not f.text.startswith("greška pri prepoznavanju grafikona")]  # samo za dnevnik (vidi belešku)
    assert not left, [(f.file, f.line, f.text) for f in left]
    used = {k for _, k, _, rel in r["keys"] if in_scope(rel)}
    assert len(used) >= 60, len(used)

    # Probni fajlovi za skriveni prozor: prazan „PDF“ za listu i PDF zaključan lozinkom
    (copy / "a.pdf").write_bytes(b"%PDF-1.4\n")
    (copy / "x.txt").write_text("x", encoding="utf-8")
    import pymupdf

    doc = pymupdf.open()
    doc.new_page()
    doc.save(str(copy / "zakljucan.pdf"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="tajna", owner_pw="tajna2")
    doc.close()

    results = {}
    for lang in ("en", "sr"):
        (copy / "podesavanja.json").write_text(json.dumps({"pdf_target": "xlsx", "jezik": lang}), encoding="utf-8")
        p = subprocess.run([sys.executable, "-I", "-X", "utf8", "-c", DRIVER, str(copy), lang],
                           capture_output=True, text=True, encoding="utf-8", timeout=120)
        line = next((ln for ln in p.stdout.splitlines() if ln.startswith("JSON")), None)
        assert line, p.stdout + p.stderr
        results[lang] = json.loads(line[4:])

    en, sr = results["en"], results["sr"]
    assert en["title"] == "File Converter" and sr["title"] == "Konverter fajlova", (en["title"], sr["title"])
    assert (en["go"], en["status"], en["heading"]) == ("Convert", "Ready.", "FILE"), en
    assert (sr["go"], sr["status"], sr["heading"]) == ("Konvertuj", "Spremno.", "FAJL"), sr
    assert en["empty"].startswith("No files yet") and en["hint"].endswith("are converted through PDF."), en
    assert en["hint"].startswith("Each table goes to its own sheet"), en["hint"]          # pdf_target = xlsx
    assert en["lang"] == ["English", "Srpski", "Español", "Deutsch", "Same as system"] and en["lang_value"] == "en", en
    assert sr["lang"] == ["English", "Srpski", "Español", "Deutsch", "Kao sistem"] and sr["lang_value"] == "sr", sr
    assert en["skipped"] == "Skipped 1 unsupported file." and sr["skipped"] == "Preskočen je 1 nepodržan fajl."
    # poslednja kolona je KVALITET (prazna dok konverzija nije gotova)
    assert en["row"][1:4] == ["PDF  →  Excel", "all", "Waiting"] and sr["row"][3] == "Čeka", (en["row"], sr["row"])
    assert en["go2"] == "Convert"
    assert en["restart_same"] == 0 and en["restart_other"] == 1, en                     # isti jezik: bez restarta
    assert sr["restart_same"] == 0 and sr["restart_other"] == 1, sr
    assert en["settings"]["jezik"] == "sr" and en["settings"]["pdf_target"] == "xlsx", en["settings"]
    assert sr["settings"]["jezik"] == "en" and "out_dir" in sr["settings"], sr["settings"]
    assert en["explain"].startswith("Word needs you to sign in"), en["explain"]
    assert sr["explain"].startswith("Word traži prijavu"), sr["explain"]
    assert en["errors"] == ["The file does not exist.", "The .txt format is not supported."], en["errors"]
    assert sr["errors"] == ["Fajl ne postoji.", "Format .txt nije podržan."], sr["errors"]
    assert en["pptx_error"] == "The PDF is password-protected." and sr["pptx_error"] == "PDF je zaštićen lozinkom."


def test_real_tree():
    """Alat radi na pravom kodu; ključevi iz postojećih modula imaju prevod u vreme pisanja testa."""
    r = i18n_check.check(SRC)
    assert not r["errors"], r["errors"]
    assert not r["mismatch"], [(f.file, f.line, f.text, f.hint) for f in r["mismatch"]]
    if r["missing"]:  # drugi moduli se menjaju paralelno: samo obaveštenje, dopunjuje integracija
        print(f"  napomena: ključeva bez prevoda u ostalim modulima: {len(r['missing'])}")


def main():
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        for fn in (test_t_and_tn, test_language_choice, test_relaunch_command, test_catalog,
                   test_checker_on_sample, test_integration_copy, test_real_tree):
            fn()
            print(f"  {fn.__name__}: ok")
    finally:
        shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
