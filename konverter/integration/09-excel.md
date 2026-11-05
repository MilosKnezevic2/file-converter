# 09 — Bolji PDF → Excel

Novi fajlovi (gotovi, testirani):

| Fajl | Šta radi |
|---|---|
| `konverter/pdf_excel.py` | Nova PDF → Excel mašina (PyMuPDF + openpyxl). `list_tables(pdf, progress=None)`, `export(pdf, dst, selected=None, one_sheet=False, progress=None)`, `pdf_to_excel(src, dst, progress=None)` (isti potpis kao stara `converter.pdf_to_excel`). |
| `konverter/table_picker.py` | Modalni dijalog „Pronađene tabele“: kvadratić + pregled prvih redova za svaku tabelu, „Izaberi sve / Poništi izbor“, opcija „Sve izabrane tabele u jedan list“. `pick_tables(parent, tables, title="", one_sheet=False) -> (indeksi, one_sheet) | None`. |
| `konverter/tests/test_excel.py` | Samostalni test (`py -I -X utf8 konverter\tests\test_excel.py`). Sa `KF_WORD=1` pravi i PDF iz Worda preko `OfficeSession`. Sa `KF_SLIKA=<putanja.png>` slika samo prozor dijaloga. |

Šta je novo u odnosu na staru `converter.pdf_to_excel`:

- **Tabele sa linijama**: PyMuPDF `find_tables()` (strategija „lines“, `use_layout=False`). Zaglavlje koje PyMuPDF nađe iznad linija uzima se samo ako se poklapa sa kolonama.
- **Tabele bez linija**: reči se grupišu u redove, red se deli u segmente na širokim razmacima (> 0,55 visine slova), a uzastopni redovi sa 2+ segmenta čine kandidata. Kolone su x-opsezi između kojih je razmak u *svim* redovima. Kandidat se odbacuje ako: ima < 3 reda sa 2+ ćelije, < 50 % popunjenih ćelija, ćelije su dugačke rečenice bez brojeva (pasus, novinski prelom u dve kolone), ili je jedna kolona sama od oznaka nabrajanja („•“, „1.“, „a)“) bez brojeva u tabeli. Uzak red unutar tabele (prelomljena ćelija) spaja se sa ćelijom iznad.
- **Tabela preko više strana**: poslednja tabela na strani i prva na sledećoj spajaju se ako imaju isti broj kolona, kolone se preklapaju po x, prva se završava u donjih 40 % strane, druga počinje u gornjih 40 %, i između njih nema teksta osim zaglavlja/podnožja strane (gornjih/donjih 8 %). Ponovljeno zaglavlje se preskače. List se zove „Strane 2-4 - T1“.
- **Sve tabele u jedan list** (`one_sheet=True`): list „Tabele“, pre svake tabele naslov „Tabela N — strana P“ (podebljano), između tabela prazan red. Naslovi ne utiču na širinu kolona.
- **Brojevi**: kao ranije (`converter._to_number`, `_detect_decimal`; vodeće nule ostaju tekst, prvi red tabele je zaglavlje i ne pretvara se), a dodatno: format ćelije čuva izgled (`#,##0.00` za „1.234,56“, `0.0%` za „12,5%“ → 0,125).
- **Nema tabela**: kao ranije, tekst svake strane ide u list „Strana N“, podeljen u kolone na širokim razmacima. **Promena**: ako PDF ima bar jednu tabelu, strane bez tabela se više NE dodaju kao „Strana N - tekst“ listovi (to su uglavnom naslovne strane i pasusi).
- Rezultat analize se pamti (ključ: putanja + vreme izmene + veličina, poslednja 4 PDF-a), pa `export()` posle `list_tables()` ne čita PDF ponovo.
- PDF sa OCR slojem (nevidljiv tekst) radi: PyMuPDF čita i nevidljivi tekst.

---

## 1. converter.py

### 1a. Stara `pdf_to_excel` → tanak omotač (ili obriši i pozovi direktno)

Zameni celu funkciju `pdf_to_excel` (od `def pdf_to_excel(` do kraja) **i** funkciju `_autofit` ovim
(regex-e `_NUM_*`, `_detect_decimal` i `_to_number` OBAVEZNO ostavi — `pdf_excel.py` ih uvozi, kao i `_long` i `ConversionError`):

```python
def pdf_to_excel(src: Path, dst: Path, progress=None, selected=None, one_sheet: bool = False):
    """Tabele (sa linijama i bez njih) u listove; vidi pdf_excel.py."""
    import pdf_excel

    pdf_excel.export(src, dst, selected=selected, one_sheet=one_sheet, progress=progress)
```

U docstring-u modula (red 5) „pdfplumber“ zameni sa „PyMuPDF“.

### 1b. `convert()` dobija dva nova argumenta

```python
def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE,
            excel_selected: list[int] | None = None, excel_one_sheet: bool = False) -> Path:
```

i grana za Excel:

```python
        elif target == EXCEL:
            pdf_to_excel(src, dst, progress=progress, selected=excel_selected, one_sheet=excel_one_sheet)
```

`excel_selected` su indeksi iz `pdf_excel.list_tables()` (None = sve tabele). Prazan izbor diže `ConversionError("Nije izabrana nijedna tabela.")`.

---

## 2. app.pyw

Novi ključevi podešavanja:

| Ključ | Vrednosti | Podrazumevano |
|---|---|---|
| `excel_mode` | `"sheets"` (svaka tabela u svoj list) · `"one"` (sve u jedan list) · `"pick"` (pitaj koje tabele) | `"sheets"` |
| `excel_one_sheet` | `true/false` — pamti kvadratić „u jedan list“ iz dijaloga | `false` |

### 2a. Uvoz (pored `import converter as cv`)

```python
import table_picker  # noqa: E402
```

(`pdf_excel` se uvozi tek u `_work`, kao `pdf_pptx` u converter-u.)

### 2b. `__init__`, posle `self.ppt_mode = ...`

```python
        self.excel_mode = s.get("excel_mode", "sheets")
        self.excel_one_sheet = bool(s.get("excel_one_sheet", False))
```

### 2c. `_build`, odmah posle `self.ppt_seg.pack(...)` (pre pravljenja `self.hint`)

Izmereno: u istom redu sa „PDF pretvori u:“ ne staje na najmanjoj širini prozora (traži 545 px, ima 482 px na 150 %), pa je to poseban red ispod, vidljiv samo za Excel:

```python
        # Samo za Excel (poseban red, jer pored izbora formata ne staje na najmanjoj širini prozora)
        self.excel_box = tk.Frame(wrap, bg=C["bg"])
        tk.Label(self.excel_box, text="Tabele:", font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left")
        self.excel_seg = Segmented(self.excel_box, [("sheets", "Svaka u svoj list"), ("one", "Sve u jedan list"),
                                                    ("pick", "Biram koje")],
                                   self.excel_mode, self._on_excel_mode_change)
        self.excel_seg.pack(side="left", padx=(px(10), 0))
```

(Ako je u međuvremenu uveden `i18n.t`, tekstove obavij sa `t(...)`.)

### 2d. `_update_hint` — tekst za Excel i prikaz kutije

Zameni red sa `cv.EXCEL: ...` u `hints` i dodaj prikaz `excel_box` pored `ppt_box` logike:

```python
        excel_hints = {
            "sheets": "Tabele (i one bez linija) idu svaka u svoj list; tabela preko više strana postaje jedna.",
            "one": "Sve tabele idu u jedan list, sa naslovom i praznim redom između.",
            "pick": "Pre izvoza dobijaš spisak pronađenih tabela i biraš koje idu u Excel.",
        }
        hints[cv.EXCEL] = excel_hints[self.excel_mode] + " Brojevi postaju pravi brojevi („1.234,56“ i „1,234.56“)."
        ...
        if self.pdf_target == cv.EXCEL:
            self.excel_box.pack(fill="x", pady=(px(10), 0), before=self.hint)
        else:
            self.excel_box.pack_forget()
```

### 2e. Nova metoda (pored `_on_ppt_mode_change`)

```python
    def _on_excel_mode_change(self, mode):
        self.excel_mode = mode
        self._update_hint()
        for it in self.items:  # već izvezeni PDF → Excel mogu ponovo, u novom režimu
            if it.target == cv.EXCEL and it.status in ("done", "error", "cancelled"):
                it.status, it.result, it.message = "waiting", None, ""
                self._update_row(it)
        self._save()
        self._refresh_buttons()
```

### 2f. `_save` — dodaj ključeve

```python
        save_settings({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                       "excel_mode": self.excel_mode, "excel_one_sheet": self.excel_one_sheet,
                       "out_mode": self.out_mode.get(), "out_dir": self.out_dir})
```

Napomena: `_save` trenutno prepisuje ceo JSON. Pošto više funkcija dodaje svoje ključeve, bolje je
`data = load_settings(); data.update({...}); save_settings(data)`.

### 2g. `_start_or_cancel` — prosledi režim u radni thread

```python
        self.worker = threading.Thread(target=self._work, args=(todo, out_dir, self.ppt_mode, self.excel_mode),
                                       daemon=True)
```

### 2h. `_work` — izbor tabela pre konverzije

Potpis: `def _work(self, todo, out_dir, ppt_mode, excel_mode):`. Unutar `try:` za jedan fajl, **umesto** postojećeg poziva `cv.convert(...)`:

```python
                try:
                    excel = {}
                    if it.target == cv.EXCEL:
                        excel = {"excel_one_sheet": excel_mode == "one"}
                        if excel_mode == "pick":
                            import pdf_excel

                            tables = pdf_excel.list_tables(
                                it.path, progress=lambda d, total, it=it: post(("page", it, d, total)))
                            if len(tables) > 1:
                                answer, ready = {}, threading.Event()
                                post(("pick", it, tables, answer, ready))
                                ready.wait()
                                self.started_at = time.time()  # vreme dok korisnik bira ne ulazi u HARD_TIMEOUT
                                if answer.get("result") is None:
                                    post(("cancelled", it))
                                    continue
                                excel = {"excel_selected": answer["result"][0],
                                         "excel_one_sheet": answer["result"][1]}
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)), **excel)
                    post(("done", it, dst))
```

(`continue` unutar `try/finally` je u redu: `finally` i dalje vraća `started_at` na None.)

### 2i. `_poll` — nova grana (pored `elif kind == "page":`)

```python
                elif kind == "pick":
                    _, _, tables, answer, ready = ev
                    try:
                        if getattr(self, "self_test", False):  # --samotest: bez pitanja, sve tabele
                            answer["result"] = ([tb["index"] for tb in tables], self.excel_one_sheet)
                        else:
                            answer["result"] = table_picker.pick_tables(self.root, tables, title=it.path.name,
                                                                        one_sheet=self.excel_one_sheet)
                        if answer["result"]:
                            self.excel_one_sheet = answer["result"][1]
                            self._save()
                    finally:
                        ready.set()  # radni thread ne sme da ostane da čeka
```

`pick_tables` ne otvara dijalog kad je pronađena samo jedna tabela (vraća nju). Dijalog je modalan (`grab_set` + `wait_window`), pa za to vreme ne može da se klikne „Otkaži“ u glavnom prozoru; „Otkaži“ u dijalogu označava taj fajl kao „Otkazano“, a ostali fajlovi se nastavljaju.

### 2j. `--samotest` (opciono)

Da bi se sva tri režima mogla proveriti u zapakovanoj aplikaciji, cilj može da nosi režim: `xlsx`, `xlsx:one`, `xlsx:pick`. U `_self_test` na početku:

```python
    app.self_test = True
    if ":" in target:
        target, mode = target.split(":", 1)
        app.excel_seg.select(mode)
```

---

## 3. Build / zavisnosti

- Nema novih paketa. Koristi se već instalirani `pymupdf` 1.28 (ARM64) i `openpyxl`.
- `pdfplumber` posle ove izmene više ne koristi niko od modula za konverziju (proveri `grep -r pdfplumber konverter` — `ocr.py` ga pominje samo u docstring-u). Ako ga ništa drugo ne uvozi, može da se izbaci iz `requirements.txt` i iz PyInstaller-a (manji instaler). Ja ga nisam dirao.
- PyInstaller: `pdf_excel` i `table_picker` su obični moduli pored `app.pyw` i uvoze se naredbom `import`, pa ih analiza sama pronalazi; ništa ne treba dodavati u `--hidden-import`.
- `pdf_excel` postavlja `PYMUPDF_SUGGEST_LAYOUT_ANALYZER=0` (setdefault), da PyMuPDF ne štampa preporuku za `pymupdf_layout`.

## 4. Novi tekstovi za prevod (ključevi za `i18n`)

`Nije izabrana nijedna tabela.` · `PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel.` · `Fajl ne postoji.` · `Ne mogu da otvorim PDF: {e}` · `PDF je zaštićen lozinkom.` · `PDF nema nijednu stranu.` · `strana {p}` · `strane {a}–{b}` · `Strana {p} - T{n}` · `Strane {a}-{b} - T{n}` · `Strana {p}` · `Tabele` · `Tabela {n} — {gde}` · `Izbor tabela` · `Pronađene tabele` · `Izaberi koje tabele idu u Excel.` · `Izaberi sve` · `Poništi izbor` · `Sve izabrane tabele u jedan list (naslov i prazan red između)` · `Izvezi u Excel` · `Otkaži` · `Tabela {n}` · `bez linija` · `{n} red` / `{n} reda` / `{n} redova` · `{n} kolona` / `{n} kolone` · `… i još {n}` · `Izabrano: {n} od {total}`

(Tekstovi u isečcima za `app.pyw` iznad su napisani kao ostatak `app.pyw` — bez `t()`; obavij ih ako `app.pyw` pređe na `t()`.)

## 5. CLI (za ručnu proveru, bez GUI-ja)

```
py -X utf8 konverter\pdf_excel.py fajl.pdf --lista              # spisak tabela sa pregledom
py -X utf8 konverter\pdf_excel.py fajl.pdf                      # svaka tabela u svoj list
py -X utf8 konverter\pdf_excel.py fajl.pdf --jedan-list --tabele 1,3
py -X utf8 konverter\table_picker.py fajl.pdf                   # samo dijalog, ispiše izbor
```

## 6. Kako se testira u gotovoj aplikaciji

1. `py -I -X utf8 konverter\tests\test_excel.py` → „OK“ (sa `KF_WORD=1` i deo sa Wordom).
2. U aplikaciji izaberi „Excel“ → ispod se pojavljuje red „Tabele: Svaka u svoj list | Sve u jedan list | Biram koje“.
3. Prevuci PDF iz Worda koji ima tabelu sa linijama, tabelu bez okvira i dugačku tabelu sa ponovljenim zaglavljem (npr. napravi ga kao u `test_word()`):
   - „Svaka u svoj list“ → listovi „Strana 1 - T1“, „Strana 1 - T2“…, dugačka tabela je jedan list „Strane 2-3 - T1“ bez ponovljenog zaglavlja; brojevi su desno poravnati i sabiraju se.
   - „Sve u jedan list“ → jedan list „Tabele“ sa naslovima „Tabela N — strana P“ i praznim redom između.
   - „Biram koje“ → posle „Konvertuj“ otvara se dijalog sa pregledom; odčekiraj jednu tabelu → nje nema u fajlu; „Otkaži“ → red dobija status „Otkazano“.
4. PDF sa samo tekstom (npr. izvezen pasus iz Worda) → nema lažnih tabela, dobija se list „Strana 1“ sa tekstom (kao ranije).
5. Samotest zapakovane aplikacije: `"Konverter fajlova.exe" --samotest log.txt xlsx:one fajl.pdf` (posle 2j).

Isečci 1–2j su primenjeni na *kopiju* `app.pyw`/`converter.py` (u %TEMP%, ne u repozitorijumu) i provereni:
`--samotest` za `xlsx`, `xlsx:one`, `xlsx:pick` (svi fajlovi „done“), skriptovani prolaz kroz pravi dijalog
(izbor jedne od dve tabele → u fajlu je samo ona; „Otkaži“ → status „Otkazano“, ostali fajlovi se nastavljaju)
i mera širine reda „Tabele:“ na najmanjoj veličini prozora (619 px od raspoloživih 1008 px).

## 7. Ograničenja (iskreno)

- Tabela bez linija čije zaglavlje ima ćeliju preko više kolona: kolone se računaju i bez prvog reda, ali spojene ćelije usred tabele mogu da spoje dve kolone u jednu.
- Tabele bez linija sa vrlo malim razmakom između kolona (< ~0,6 visine slova) vide se kao jedna kolona → odbacuju se kao tekst.
- Dva nabrajanja ili spisak „ključ: vrednost“ sa 4+ reda mogu biti prepoznati kao tabela (to je i dalje tabelaran sadržaj); obično nabrajanje sa „•“/„1.“ se odbacuje.
- Spajanje preko strana gleda samo poslednju tabelu jedne strane i prvu sledeće; ako između njih stoji naslov van zone zaglavlja/podnožja, tabele ostaju odvojene (namerno).
- Rotirane strane i višekolonski prelom strane (tabela u jednoj od dve kolone teksta) nisu posebno obrađeni.
- Skeniran PDF bez OCR sloja i dalje daje grešku „PDF ne sadrži tekst…“.
