# 14 — Engleski jezik

Novi i izmenjeni fajlovi (gotovi, ne treba ih menjati):

| Fajl | Šta radi |
|---|---|
| `konverter/i18n.py` | `t(text, **fmt)`, `tn(n, jednina, 2–4, 5+, **fmt)`, `set_language(code)`, `language()`, `init(settings=None)`, `save_choice(choice)`, `choice_from(settings)`, `choice_labels()`, `resolve(choice)`, `system_language()`, `language_for_langid(id)`, `plural_form(n, code)`, `relaunch_command(script, args)`; konstante `SETTING_KEY`, `ENV_KEY`, `SYSTEM/SR/EN`, `CHOICES`, `LANGUAGES` |
| `konverter/i18n_en.py` | `MESSAGES = {srpski tekst: engleski}`; za `tn()` vrednost je par `(jednina, množina)`. Pokriva app.pyw, converter.py, pdf_pptx.py i sve `t()` ključeve koji su postojali u ostalim modulima u trenutku pisanja (cli, history_window, images, ocr, ocr_ui, output_options, page_range(_ui), password_dialog, pdf_excel, pdf_password, pdf_tools, preview, settings_dialog, shell_integration, shortcuts, table_picker, theme, tools_window, batch_runner, update_ui, updater) |
| `tools/i18n_check.py` | provera prevoda i neumotanih tekstova (vidi dole) |
| `konverter/tests/test_jezik.py` | `py -I -X utf8 konverter\tests\test_jezik.py` → „OK“ |

Nove zavisnosti: **nema**. CLI argumenti: **nema** (namerno — `cli.py` iz beleške 05 odbija nepoznate argumente).
Nov ključ podešavanja: **`"jezik"`** = `"sistem"` (podrazumevano) | `"sr"` | `"en"` u `%APPDATA%\Konverter\podesavanja.json`.
Promenljiva okruženja `KONVERTER_JEZIK=sr|en` ima prednost nad podešavanjem (za testove i proveru zapakovane aplikacije).

## Kako radi

- Ključ je tačan srpski tekst; bez prevoda `t()` vraća srpski. Pokvaren prevod (pogrešan `{placeholder}`) ne obara
  aplikaciju — vraća se formatiran srpski tekst.
- `"sistem"` = `GetUserDefaultUILanguage()`: primarni jezik `0x1A` (srpski latinica/ćirilica, hrvatski, bosanski,
  crnogorski `sr-ME`) → `sr`, sve ostalo → `en`.
- Množina: `tn(n, "{n} fajl", "{n} fajla", "{n} fajlova")` — srpski bira oblik po pravilu 1/21/101 · 2–4/22–24 · ostalo
  (11–14 su „fajlova“); engleski po `n == 1`. U katalogu je ključ srpska jednina, a vrednost `("{n} file", "{n} files")`.
  `{n}` je uvek dostupno u formatu.
- Dok se ne pozove `i18n.init()`, jezik je `sr` (ponašanje kao do sada). Zato `t()` ne sme da se zove pri **uvozu**
  modula (konstante na nivou modula) — takav tekst bi ostao srpski; prevoditi u trenutku prikaza (kao `shortcuts.py`).
- Katalog se učitava lenjo, običnim `import i18n_en` unutar `i18n.py`, pa ga PyInstaller sam nalazi
  (za svaki slučaj može `--hidden-import i18n_en`).
- Tekstovi se prevode **u trenutku pravljenja** (labela, poruka greške), pa se jezik menja **ponovnim pokretanjem
  prozora**: `_on_language` sačuva izbor (`i18n.save_choice`, ostali ključevi ostaju), pa ako se stvarni jezik menja,
  `_restart()` pokrene novi proces (`i18n.relaunch_command(__file__, fajlovi)` — u zapakovanoj aplikaciji
  `[sys.executable, fajlovi…]`, inače `pythonw app.pyw fajlovi…`) sa svim fajlovima iz liste koji još nisu gotovi, pusti
  mutex jedne instance (beleška 05) i zatvori prozor. Izbor „Kao sistem“ kad je sistem već na tom jeziku ne restartuje.
  Dok traje konverzija promena se odbija porukom. Prepravljanje prozora „u mestu“ namerno nije rađeno: `_poll`,
  prečice na `root`-u (beleška o prečicama), slušalac jedne instance i drugi prozori drže reference na stari `App`.

## Izmene u `app.pyw`

Izbor jezika je segment **„Jezik: Kao sistem | Srpski | English“** desno u zaglavlju (metode `_build_language`,
`_on_language`, `_restart`; izmena 47). Ako integracija ima prozor „Podešavanja“ (`settings_dialog.py`), isti red može
da ide tamo: opcije `i18n.choice_labels()`, trenutna vrednost `i18n.choice_from(load_settings())`, a na promenu
pozvati `App._on_language(choice)`.

**Obavezno** (izmena 34): `_save()` mora da spaja sa postojećim podešavanjima (`{**load_settings(), …}`), inače prvi
`_save()` obriše `"jezik"` (i ključeve drugih funkcija). Ako je druga integracija već prepravila `_save`, samo proveri
da se `"jezik"` ne gubi.

`main()` (izmena 48): `i18n.init()` mora biti **prvi red** — pre `cli.parse`/`single_instance` iz beleške 05, da i
poruke o grešci komandne linije i prvi prozor budu na izabranom jeziku.

## Izmene u `converter.py`, `pdf_pptx.py`, `ui_common.py`

- `converter.py`: uvoz `from i18n import t` i sve poruke grešaka, `explain_dialog`, imena listova u Excelu
  („Strana 3 - T1“ → „Page 3 - T1“) i poruke iz `__main__`.
- `pdf_pptx.py`: uvoz `from i18n import t` na vrhu (lokalni uvoz u funkciji za grafikone može da ostane) i dve poruke.
  Napomene o grafikonima (`self.notes.append(f"greška pri prepoznavanju grafikona ({e})")`, `pdf_pptx_shapes.py`)
  idu samo u dnevnik (`log.info`) — ostaju srpske; ako ih neka funkcija pokaže korisniku, umotati u `t()`, a
  inače dodati komentar `# i18n: ne` da ih alat ne prijavljuje.
- `ui_common.py`: **nema** tekstova za korisnika (`FlatButton`/`Segmented` dobijaju već prevedeni tekst) — bez izmena.

## Ostali moduli (sitne preporuke)

- `table_picker.py`: `_plural(n, one, few, many)` zameniti sa `from i18n import tn` i `tn(n, one, few, many)`.
  Sadašnji `_plural` bira oblik po srpskom pravilu pa na engleskom daje „21 row“; u katalogu su i pojedinačni
  oblici kao rezerva.
- Ključevi koji nisu literal (`t(sc.label)`, `t(group)` u `shortcuts.py`, `t(self.HINTS[level])` u `tools_window.py`,
  `_KIND_LABELS`) imaju prevode u katalogu; alat ih navodi kao „proveri ručno“.
- Meni u Exploreru (beleška 05) piše tekstove u registar u trenutku registracije, na tada aktivnom jeziku. Posle
  promene jezika meni ostaje na starom jeziku dok se ponovo ne registruje (instaler/„--registruj-meni“). Ako treba
  odmah: u `_on_language` posle `save_choice`, ako je `shell_integration.is_registered()`, posle restarta pozvati
  `register()` — nije urađeno jer bi diralo registar mimo instalera.

## Alat `tools\i18n_check.py` (pokrenuti na kraju integracije)

```
py -I -X utf8 tools\i18n_check.py            # izveštaj, izlazni kod 1 ako ima nalaza
py -I -X utf8 tools\i18n_check.py --spisak   # + nedostajući ključevi kao redovi za i18n_en.py
py -I -X utf8 tools\i18n_check.py --visak    # + prevodi koje kod više ne koristi (informacija)
py -I -X utf8 tools\i18n_check.py --samo-prevodi
```

Skenira `konverter\*.py|*.pyw` (bez `tests\`, `integration\`) i prijavljuje: (1) `t("…")`/`tn(n, "…", …)` ključeve bez
prevoda, (2) prevode čiji se `{placeholder}`-i ne slažu sa ključem, (3) `t(f"…")` i ključeve koji nisu literal
(samo upozorenje), (4) verovatne tekstove bez `t()`: literali sa č ć š đ ž ili rečenicom u `text=`, `title=`,
`messagebox.*`, `filedialog.*`, `FlatButton`, `Segmented`, `create_text`, `.title()`, `.set_text()`, `raise …Error(…)`
i dodelama `text = …`, `msg = …`, `self.message = …`. Za f-string predlaže gotov poziv, npr.
`t("Konvertujem {n} od {total}: {name}", n=…, total=…, name=…)`. Preskače docstring-ove, `log.*`, `re.*`, ključeve
rečnika, poređenja, `(ključ, tekst)` parove, blok `if __name__ == "__main__":` i redove sa `# i18n: ne`.
Postupak: integrisati sve, pokrenuti sa `--spisak`, prevesti nove redove u `i18n_en.py`, umotati prijavljene
tekstove u `t()` ili ih označiti `# i18n: ne`, ponavljati do „nalaza: 0“.

Stanje u trenutku pisanja: posle izmena iz ove beleške `app.pyw`, `converter.py`, `pdf_pptx.py` i `ui_common.py`
nemaju nalaza; svi `t()` ključevi u ostalim modulima imaju prevod. Preostali nalazi „bez t()“ su u modulima drugih
funkcija (npr. `shortcuts.py` oznake — prevode se pri prikazu, `pdf_pptx_shapes.py` — samo dnevnik,
`tools_window.HINTS` — prevodi se pri prikazu); njih rešava integracija tih funkcija.

## Kako se testira

- Automatski: `py -I -X utf8 konverter\tests\test_jezik.py` — `t`/`tn`, srpska i engleska množina, izbor jezika
  (LANGID tabela, podešavanje, `KONVERTER_JEZIK`), čuvanje izbora bez brisanja ostalih ključeva, komanda za restart,
  katalog (bez duplikata, isti placeholder-i, bez srpskih slova u prevodima), alat na uzorku, i **ceo spisak izmena
  ispod primenjen na kopiju** `app.pyw`/`converter.py`/`pdf_pptx.py` u `%TEMP%\kf_jezik`: kopija se kompajlira, alat ne
  nalazi ništa, a skriveni `App` na engleskom i srpskom ima prave tekstove (naslov, dugmad, kolone, savet, „Skipped 1
  unsupported file.“, status reda, poruke `convert()`, `explain_dialog`, zaključan PDF u `pdf_pptx`), promena jezika
  restartuje samo kad se jezik stvarno menja. Ako test javi „Beleška 14-jezik.md ne odgovara trenutnom kodu“, neko je
  promenio stari tekst — prilagoditi tu stavku.
- U gotovoj aplikaciji: kliknuti **English** u zaglavlju → prozor se zatvori i otvori na engleskom sa istom listom
  fajlova; „Kao sistem“ na srpskom Windowsu vraća srpski. Brza provera bez klikanja:
  `set KONVERTER_JEZIK=en` pa `"Konverter fajlova.exe" --samotest log.txt docx fajl.pdf` → u logu su engleski
  statusi („STATUS: Done! Converted: 1. …“).

## Poznata ograničenja

- Poruke koje vraća sam Office (`_com_message`) i Windows OCR su na jeziku Office-a/Windowsa.
- Imena polja u šablonu imena (`{ime}`, `{brojac}`, `{vreme}`, `{datum}`, `{format}`, `{ext}`) ostaju srpska i
  u engleskom interfejsu (to su ključevi koje korisnik kuca).
- Nastavci imena fajlova i imena listova prate jezik interfejsa (`_smanjeno` → `_compressed`, „Strana 1“ → „Page 1“).
- Datumi u istoriji su u formatu `dd.mm.yyyy.` i na engleskom.
- Promena jezika zahteva ponovno pokretanje prozora (oko sekund); položaj prozora se ne pamti.

## Tačan spisak izmena (stari tekst → novi)

Isti spisak je `REPLACEMENTS` u `konverter/tests/test_jezik.py`; svaka stavka se javlja tačno jednom (ili koliko piše
×N). Najlakše: zameniti redom ovde ili skriptom iz testa (`apply_replacements(folder)`).

### `app.pyw`

1. staro:

```python
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402
```

   novo:

```python
from ui_common import C, FlatButton, Segmented, load_settings, px, save_settings, setup_display  # noqa: E402
import i18n  # noqa: E402
from i18n import t, tn  # noqa: E402
```

2. `root.title("Konverter fajlova")`  
   → `root.title(t("Konverter fajlova"))`
3. staro:

```python
        head.pack(fill="x")
```

   novo:

```python
        head.pack(fill="x")
        self._build_language(head)
```

4. `tk.Label(head, text="Konverter fajlova",`  
   → `tk.Label(head, text=t("Konverter fajlova"),`
5. staro:

```python
text="PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru",
```

   novo:

```python
text=t("PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru"),
```

6. `text="PDF pretvori u:"`  
   → `text=t("PDF pretvori u:")`
7. `text="Slajdovi:"`  
   → `text=t("Slajdovi:")`
8. `[(cv.PPT_EDITABLE, "Izmenjivi"), (cv.PPT_IMAGES, "Kao slike")]`  
   → `[(cv.PPT_EDITABLE, t("Izmenjivi")), (cv.PPT_IMAGES, t("Kao slike"))]`
9. `text="FAJL"`  
   → `text=t("FAJL")`
10. `text="KONVERZIJA"`  
   → `text=t("KONVERZIJA")`
11. `text="STATUS"`  
   → `text=t("STATUS")`
12. `text="Još nema fajlova. Prevuci ih gore ili klikni na polje."`  
   → `text=t("Još nema fajlova. Prevuci ih gore ili klikni na polje.")`
13. `text="Sačuvaj:"`  
   → `text=t("Sačuvaj:")`
14. `(("same", "pored originala"), ("custom", "u fasciklu"))`  
   → `(("same", t("pored originala")), ("custom", t("u fasciklu")))`
15. (×2) `text="Spremno."`  
   → `text=t("Spremno.")`
16. `FlatButton(bottom, "Konvertuj",`  
   → `FlatButton(bottom, t("Konvertuj"),`
17. `FlatButton(bottom, "Otvori fasciklu",`  
   → `FlatButton(bottom, t("Otvori fasciklu"),`
18. `FlatButton(bottom, "Očisti listu",`  
   → `FlatButton(bottom, t("Očisti listu"),`
19. `text="Prevuci fajlove ovde ili klikni da ih izabereš",`  
   → `text=t("Prevuci fajlove ovde ili klikni da ih izabereš"),`
20. `text="PDF · Word · PowerPoint · Excel  (može i cela fascikla)",`  
   → `text=t("PDF · Word · PowerPoint · Excel  (može i cela fascikla)"),`
21. staro:

```python
cv.WORD: "Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš.",
```

   novo:

```python
cv.WORD: t("Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš."),
```

22. staro:

```python
cv.EXCEL: "Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“).",
```

   novo:

```python
cv.EXCEL: t("Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“)."),
```

23. `hints[cv.PPT] = ("Tekst, oblici,`  
   → `hints[cv.PPT] = t("Tekst, oblici,`
24. staro:

```python
hints[cv.PPT] = "Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati."
```

   novo:

```python
hints[cv.PPT] = t("Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati.")
```

25. staro:

```python
hints[self.pdf_target] + "   Word, PowerPoint i Excel fajlovi uvek idu u PDF."
```

   novo:

```python
hints[self.pdf_target] + "   " + t("Word, PowerPoint i Excel fajlovi uvek idu u PDF.")
```

26. `title="Izaberi fajlove",`  
   → `title=t("Izaberi fajlove"),`
27. `("Podržani fajlovi", `  
   → `(t("Podržani fajlovi"), `
28. staro:

```python
self.status.configure(text=f"Preskočeno {skipped} fajl(ova) koji nisu podržani.")
```

   novo:

```python
self.status.configure(text=tn(skipped, "Preskočen je {n} nepodržan fajl.", "Preskočena su {n} nepodržana fajla.",
                                         "Preskočeno je {n} nepodržanih fajlova."))
```

29. `"waiting": "Čeka",`  
   → `"waiting": t("Čeka"),`
30. `"working": it.message or "Konvertujem…",`  
   → `"working": it.message or t("Konvertujem…"),`
31. staro:

```python
"done": f"✓ Gotovo — {it.result.name}" if it.result else "✓ Gotovo",
```

   novo:

```python
"done": t("✓ Gotovo — {name}", name=it.result.name) if it.result else t("✓ Gotovo"),
```

32. `"cancelled": "Otkazano",`  
   → `"cancelled": t("Otkazano"),`
33. `title="Gde da sačuvam konvertovane fajlove?"`  
   → `title=t("Gde da sačuvam konvertovane fajlove?")`
34. staro:

```python
        save_settings({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
```

   novo:

```python
        save_settings({**load_settings(), "pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
```

35. `text=f"Sačuvano: {it.result}   (dvoklik otvara fajl)"`  
   → `text=t("Sačuvano: {path}   (dvoklik otvara fajl)", path=it.result)`
36. `self.btn_go.set_text("Otkaži" if busy else "Konvertuj")`  
   → `self.btn_go.set_text(t("Otkaži") if busy else t("Konvertuj"))`
37. `self.status.configure(text="Otkazujem…")`  
   → `self.status.configure(text=t("Otkazujem…"))`
38. staro:

```python
messagebox.showerror("Fascikla ne postoji", f"Fascikla „{out_dir}“ ne postoji. Izaberi drugu.")
```

   novo:

```python
messagebox.showerror(t("Fascikla ne postoji"), t("Fascikla „{path}“ ne postoji. Izaberi drugu.", path=out_dir))
```

39. `self.dialog_message = "Konverzija je trajala predugo pa je prekinuta."`  
   → `self.dialog_message = t("Konverzija je trajala predugo pa je prekinuta.")`
40. `it.status, it.message = "working", "Konvertujem…"`  
   → `it.status, it.message = "working", t("Konvertujem…")`
41. staro:

```python
self.status.configure(text=f"Konvertujem {ev[2]} od {ev[3]}: {it.path.name}")
```

   novo:

```python
self.status.configure(text=t("Konvertujem {n} od {total}: {name}", n=ev[2], total=ev[3], name=it.path.name))
```

42. `it.message = f"Strana {ev[2]} od {ev[3]}…"`  
   → `it.message = t("Strana {page} od {total}…", page=ev[2], total=ev[3])`
43. `text = "Otkazano."`  
   → `text = t("Otkazano.")`
44. staro:

```python
text = f"Završeno: {done} uspešno, {len(errors)} sa greškom. Klikni na red sa greškom za detalje."
```

   novo:

```python
text = t("Završeno: {done} uspešno, {errors} sa greškom. Klikni na red sa greškom za detalje.",
                     done=done, errors=len(errors))
```

45. `text = f"Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl."`  
   → `text = t("Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl.", done=done)`
46. staro:

```python
messagebox.askyesno("Konverzija u toku", "Konverzija još traje. Da prekinem i zatvorim?")
```

   novo:

```python
messagebox.askyesno(t("Konverzija u toku"), t("Konverzija još traje. Da prekinem i zatvorim?"))
```

47. staro:

```python
    def _draw_drop(self, active: bool):
```

   novo:

```python
    # ------------------------------------------------------------------ jezik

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
```

48. staro:

```python
def main():
    try:
```

   novo:

```python
def main():
    i18n.init()  # jezik iz podešavanja, pre prvog prozora i poruke
    try:
```


### `converter.py`

1. staro:

```python
from pathlib import Path
```

   novo:

```python
from pathlib import Path

from i18n import t
```

2. staro:

```python
        return (f"{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} "
                f"jednom ručno, klikni „Accept“ i pokušaj ponovo.")
```

   novo:

```python
        return t("{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} "
                 "jednom ručno, klikni „Accept“ i pokušaj ponovo.", app=app)
```

3. staro:

```python
return f"{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo."
```

   novo:

```python
return t("{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo.", app=app)
```

4. staro:

```python
    return (f"{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u "
            f"{app}-u da vidiš o čemu se radi.")
```

   novo:

```python
    return t("{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u "
             "{app}-u da vidiš o čemu se radi.", app=app, title=title)
```

5. staro:

```python
raise ConversionError(f"Ne mogu da pokrenem {name}: {_com_message(e)}") from e
```

   novo:

```python
raise ConversionError(t("Ne mogu da pokrenem {app}: {error}", app=name, error=_com_message(e))) from e
```

6. staro:

```python
raise ConversionError("Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. "
```

   novo:

```python
raise ConversionError(t("Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. "
```

7. staro:

```python
"Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.") from e
```

   novo:

```python
"Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.")) from e
```

8. `raise ConversionError("PDF nema nijednu stranu.")`  
   → `raise ConversionError(t("PDF nema nijednu stranu."))`
9. (×2) `raise ConversionError("PDF je zaštićen lozinkom.") from e`  
   → `raise ConversionError(t("PDF je zaštićen lozinkom.")) from e`
10. `raise ConversionError(f"Ne mogu da otvorim PDF: {e}") from e`  
   → `raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=e)) from e`
11. `raise ConversionError(f"Ne mogu da otvorim PDF: {msg}") from e`  
   → `raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=msg)) from e`
12. `ws = wb.create_sheet(f"Strana {page_no} - T{per_page[page_no]}"[:31])`  
   → `ws = wb.create_sheet(t("Strana {p} - T{n}", p=page_no, n=per_page[page_no])[:31])`
13. staro:

```python
ws = wb.create_sheet(f"Strana {page_no}" + (" - tekst" if tables else ""))
```

   novo:

```python
ws = wb.create_sheet(t("Strana {p} - tekst", p=page_no) if tables else t("Strana {p}", p=page_no))
```

14. staro:

```python
"PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel."
```

   novo:

```python
t("PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel.")
```

15. `raise ConversionError("Fajl ne postoji.")`  
   → `raise ConversionError(t("Fajl ne postoji."))`
16. `raise ConversionError(f"Format {src.suffix} nije podržan.")`  
   → `raise ConversionError(t("Format {ext} nije podržan.", ext=src.suffix))`
17. staro:

```python
raise ConversionError(f"Konverzija {TARGET_LABELS[kind]} → {TARGET_LABELS[target]} nije podržana.")
```

   novo:

```python
raise ConversionError(t("Konverzija {src} → {dst} nije podržana.", src=TARGET_LABELS[kind],
                                 dst=TARGET_LABELS[target]))
```

18. `raise ConversionError("Konverzija nije napravila izlazni fajl.")`  
   → `raise ConversionError(t("Konverzija nije napravila izlazni fajl."))`
19. `print("Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]")`  
   → `print(t("Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]"))`
20. `print("GREŠKA", f, "-", err)`  
   → `print(t("GREŠKA"), f, "-", err)`

### `pdf_pptx.py`

1. staro:

```python
import pdf_pptx_shapes as shapes_mod
```

   novo:

```python
import pdf_pptx_shapes as shapes_mod
from i18n import t
```

2. `raise RuntimeError("PDF je zaštićen lozinkom.")`  
   → `raise RuntimeError(t("PDF je zaštićen lozinkom."))`
3. `raise RuntimeError("PDF nema nijednu stranu.")`  
   → `raise RuntimeError(t("PDF nema nijednu stranu."))`
