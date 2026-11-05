# 11 — Podešavanja izlaza

Novi moduli (bez novih zavisnosti):

| Fajl | Šta je u njemu |
|---|---|
| `konverter/output_options.py` | `OutputOptions` (dataclass), ime izlaza po šablonu, odredište kad fajl postoji, kvalitet/PDF-A za Office → PDF, PDF/A naknadna obrada za Excel, radnje posle konverzije |
| `konverter/settings_dialog.py` | Dijalog „Podešavanja“ (sekcije Izlaz, PDF, Posle konverzije + API za sekcije drugih funkcija) i dijalog „Fajl već postoji“ (sa mostom za pozadinski thread) |
| `konverter/tests/test_izlaz.py` | `py -I -X utf8 konverter\tests\test_izlaz.py` (≈1 min, sa Office-om); `--bez-office` preskače COM deo |

## API

```python
import output_options as oo
opts = oo.OutputOptions.from_settings(load_settings())    # nepoznate/loše vrednosti → podrazumevane
oo.render_name(src, target, opts, n=3) -> "Izveštaj_PDF.pdf"   # target = "pdf"/"docx"/…, n = redni broj u seriji
oo.resolve_destination(folder, name, opts, ask=None, reserved=None) -> Path | None   # None = preskoči
oo.work_path(dst) / oo.finalize(work, dst)               # bezbedno prepisivanje
oo.apply_pdf_options("Word"|"PowerPoint"|"Excel", opts) -> dict   # argumenti za ExportAsFixedFormat
oo.pdf_exporter(cv.WORD|cv.PPT|cv.EXCEL, opts) -> fn(session, src, dst)  # za _via_temp_copy
oo.make_pdfa(pdf_path) -> bool                           # PDF/A-2b naknadno (Excel)
oo.pdfa_info(pdf_path) -> ("3", "A") | None              # pdfaid oznaka iz XMP-a
oo.after_file(src, dst, opts)                            # „zadrži datum“ (pozadinski thread je OK)
oo.after_batch(results, opts)                            # otvori fajl(ove)/fasciklu (glavni thread)
oo.Skipped                                               # izuzetak: preskočeno jer izlaz postoji
oo.remembering(asker) -> ask                             # „Primeni na sve“ za resolve_destination
```

### Šablon imena

Polja: `{ime}` ime originala bez ekstenzije · `{format}` cilj (`PDF`, `Word`, `PowerPoint`, `Excel`; za druge ciljeve
`converter.TARGET_LABELS`) · `{ext}` ekstenzija originala (`docx`) · `{datum}` (podrazumevano `%Y-%m-%d`, može
`{datum:%d.%m.%Y}`) · `{vreme}` (`%H-%M`, može `{vreme:%H%M%S}`) · `{brojac}` redni broj u seriji (`{brojac:03}` → `007`).
Datum/vreme su trenutak konverzije, ne datum originala.

- `validate_template()` odbija: prazan šablon, nepoznato polje, nezatvorene `{ }`, podešavanja posle `:` za
  `ime/format/ext`, i šablon bez `{ime}`, `{brojac}` ili `{vreme}` (svi fajlovi bi dobili isto ime).
- Zabranjeni znakovi `<>:"/\|?*` i kontrolni znakovi → `_`; razmaci/tačke na kraju se skidaju; rezervisana
  imena (`CON`, `NUL`, `COM1`…) dobijaju `_` ispred; ime bez ekstenzije najviše 180 znakova (limit je 255, ostaje
  mesta za „ (12)“). Prazan rezultat → ime originala.
- Neispravan šablon u JSON-u (ručno izmenjen) se ne ruši: koristi se `{ime}`.

### Kad izlaz već postoji (`conflict`)

| Vrednost | Ponašanje |
|---|---|
| `broj` (podrazumevano) | `ime (1).pdf`, `ime (2).pdf`… kao dosadašnji `unique_path` |
| `prepisi` | ista putanja; konverzija piše u `~kfXXXXXXXX.pdf` pored, pa `os.replace` tek posle uspeha (greška ne briše stari fajl) |
| `preskoci` | `resolve_destination` vraća `None` → `convert` diže `oo.Skipped` |
| `pitaj` | `ask(path)` → `'broj'|'prepisi'|'preskoci'` (ili `None` = zatvoren dijalog = preskoči). Bez `ask`: `broj` |

`reserved` (jedan `set` po seriji): putanje koje je ova serija već dala nikad se ne prepisuju (npr. `a.docx` i `a.xlsx`
sa šablonom `{ime}` i „Prepiši“ → `a.pdf` i `a (1).pdf`). Fascikla sa istim imenom → uvek broj.

### PDF opcije — isprobano preko Office COM-a (Microsoft 365, ARM64)

| | Kvalitet „Za štampu“ / „Manja veličina“ | PDF/A |
|---|---|---|
| Word | `ExportAsFixedFormat(OptimizeFor=0/1)` | `UseISO19005_1=True` → XMP `pdfaid:part=3, conformance=A` (M365 pravi PDF/A-**3a**, ne 1) |
| PowerPoint | `ExportAsFixedFormat(path, 2, Intent=2/1, PrintRange=None, …)` umesto `SaveAs(…, 32)` | `UseISO19005_1=True` → PDF/A-**3a** |
| Excel | `ExportAsFixedFormat(0, path, Quality=0/1)` | Excel **nema** PDF/A u COM-u (parametri: Type, Filename, Quality, IncludeDocProperties, IgnorePrintAreas, From, To, OpenAfterPublish, FixedFormatExtClassPtr, WorkIdentity). Rešenje: `make_pdfa()` posle izvoza → PDF/A-**2b** |

Izmereno na test fajlovima sa velikom slikom (bajtovi): Word 400 414 → 188 057, PowerPoint 502 932 → 197 359,
Excel 419 022 → 174 601 („Manja veličina“). PDF/A je veći (Word 536 370, PowerPoint 697 071). PDF/A + manja
veličina radi u sva tri.

`make_pdfa()` (pymupdf): proveri da su svi fontovi ugrađeni (inače vrati `False` i ne dira fajl → ostaje običan PDF,
upis u log), doda sRGB OutputIntent (`GTS_PDFA1`, ICC iz `C:\Windows\System32\spool\drivers\color\sRGB Color Space
Profile.icm`, rezervno Pillow ImageCms), postavi `/F 4` (Print) na anotacije, `Interpolate false`, novi XMP sa
`pdfaid 2/B` usklađen sa Info rečnikom (Producer, CreatorTool, datumi, naslov…), nekomprimovan metadata stream,
`/ID` ostaje. **Ograničenje:** rezultat nije proveren validatorom (veraPDF/Java nije instaliran) — proverava se samo
ovo nabrojano. Excel PDF tagovi (`StructTreeRoot`) ostaju, ali oznaka je „b“, ne „a“.

## converter.py

Preporuka: izmeniti postojeće `word_to_pdf` / `ppt_to_pdf` / `excel_to_pdf` (a ne zameniti ih), jer ih menjaju i
beleške 02 (lozinka) i 03 (strane). Referentna, testirana verzija istih funkcija je u `output_options.py`
(`oo.word_to_pdf` …); ako 02/03 nisu integrisane, može i samo `fn = oo.pdf_exporter(kind, opts)`.

Na vrhu, posle `class ConversionError`:

```python
import output_options as oo  # noqa: E402  (output_options ne uvozi converter na vrhu)
```

Tri funkcije dobijaju `opts` (podrazumevano `None` = kao do sada, „Za štampu“, bez PDF/A):

```python
def word_to_pdf(session: OfficeSession, src: Path, dst: Path, opts: "oo.OutputOptions | None" = None):
    ...
        retry(lambda: doc.ExportAsFixedFormat(
            OutputFileName=str(dst), ExportFormat=17, OpenAfterExport=False,
            CreateBookmarks=1, DocStructureTags=True,
            **oo.apply_pdf_options("Word", opts or oo.OutputOptions()),   # OptimizeFor + UseISO19005_1
        ))


def ppt_to_pdf(session: OfficeSession, src: Path, dst: Path, opts: "oo.OutputOptions | None" = None):
    ppt = session.app("PowerPoint")
    pres = retry(lambda: ppt.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False))
    try:
        # ExportAsFixedFormat umesto SaveAs(…, 32): samo on prima kvalitet i PDF/A.
        # PrintRange=None je obavezan, inače pywin32 javlja „Type mismatch“.
        retry(lambda: pres.ExportAsFixedFormat(
            str(dst), 2, PrintRange=None, OutputType=1, PrintHiddenSlides=False,
            IncludeDocProperties=True, DocStructureTags=True, BitmapMissingFonts=True,
            **oo.apply_pdf_options("PowerPoint", opts or oo.OutputOptions()),   # Intent + UseISO19005_1
        ))
    finally:
        retry(lambda: pres.Close())


def excel_to_pdf(session: OfficeSession, src: Path, dst: Path, opts: "oo.OutputOptions | None" = None):
    opts = opts or oo.OutputOptions()
    excel = session.app("Excel")
    wb = retry(lambda: excel.Workbooks.Open(str(src), UpdateLinks=0, ReadOnly=True, Password="", AddToMru=False))
    quality = oo.apply_pdf_options("Excel", opts)["Quality"]
    # Quality je 3. pozicioni argument; From/To (beleška 03) moraju ostati pozicioni (6. i 7.)
    export = lambda: retry(lambda: wb.ExportAsFixedFormat(0, str(dst), quality))
    try:
        _with_pdf_printer(excel, export)
    finally:
        retry(lambda: wb.Close(SaveChanges=False))
    if opts.pdf_a and not oo.make_pdfa(dst):
        from applog import log
        log.info("PDF/A nije moguć za %s (fontovi nisu ugrađeni); ostaje običan PDF", src)
```

Ako se integriše 03 (strane) za PowerPoint sa opsegom: u njenom pozicionom pozivu
`pres.ExportAsFixedFormat(path, 2, 1, 0, 1, 1, 0, r, 4)` treći argument je `Intent` → umesto `1` staviti
`oo.apply_pdf_options("PowerPoint", opts)["Intent"]`, a dodati imenovani `UseISO19005_1=opts.pdf_a`.
`page_range.trim_pdf` posle PDF/A izvoza prepisuje PDF preko pymupdf-a: pdfaid oznaka ostaje, ali usklađenost nije
proverena — ako je zadat opseg strana, za Excel pozvati `make_pdfa` **posle** `trim_pdf`.

`convert()` — novi argumenti i ime/odredište (umesto `dst = unique_path(folder / f"{src.stem}.{target}")`):

```python
def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE,
            opts: "oo.OutputOptions | None" = None, n: int = 1, ask=None, reserved: set | None = None) -> Path:
    ...  # provere izvora bez izmena
    folder = Path(out_dir).resolve() if out_dir else src.parent
    folder.mkdir(parents=True, exist_ok=True)
    if opts is None:
        final = unique_path(folder / f"{src.stem}.{target}")
    else:
        name = oo.render_name(src, target, opts, n)
        final = oo.resolve_destination(folder, name, opts, ask=ask, reserved=reserved)
        if final is None:
            raise oo.Skipped(name)
    dst = oo.work_path(final)          # == final, osim kad se postojeći fajl prepisuje

    try:
        if target == PDF:
            fn = {WORD: word_to_pdf, PPT: ppt_to_pdf, EXCEL: excel_to_pdf}[kind]
            _via_temp_copy(session, lambda s, a, b: fn(s, a, b, opts), src, dst)
        ...  # ostale grane bez izmena (pišu u dst)
    except ConversionError:
        _cleanup(dst)                  # briše samo radni fajl, nikad stari koji se prepisuje
        raise
    except Exception as e:
        _cleanup(dst)
        raise ConversionError(_com_message(e)) from e

    if not dst.exists() or dst.stat().st_size == 0:
        _cleanup(dst)
        raise ConversionError("Konverzija nije napravila izlazni fajl.")
    return oo.finalize(dst, final)
```

`oo.Skipped` namerno **nije** `ConversionError` (nije greška). Slike (beleška 08) imaju sopstveno imenovanje u
`_convert_images` i šablon ih ne pokriva (može se dodati kasnije istim pozivima).

## app.pyw

### Uvoz

```python
import output_options as oo  # noqa: E402
import settings_dialog  # noqa: E402
from i18n import t  # noqa: E402
```

### `_save` ne sme da briše tuđe ključeve (VAŽNO)

Sada `_save` upisuje samo 4 ključa i **briše sve ostale** (i `izlaz_*`). Zameniti sa:

```python
    def _save(self):
        s = load_settings()
        s.update({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                  "out_mode": self.out_mode.get(), "out_dir": self.out_dir})
        save_settings(s)
```

### Dugme „Podešavanja“

U `_build`, zaglavlje: ikonica zupčanika desno (u `head`, pre naslova):

```python
        gear = tk.Label(head, text="\ue713" if ui.ICON_FONT else t("Podešavanja"),
                        font=(ui.ICON_FONT, 14) if ui.ICON_FONT else (ui.FONT, 10, "underline"),
                        bg=C["bg"], fg=C["muted"], cursor="hand2")
        gear.place(relx=1.0, y=0, anchor="ne")
        gear.bind("<Button-1>", lambda e: self._open_settings())
        gear.bind("<Enter>", lambda e: gear.configure(fg=C["accent"]))
        gear.bind("<Leave>", lambda e: gear.configure(fg=C["muted"]))
```

```python
    def _open_settings(self):
        if self._busy():
            return
        settings_dialog.open_settings(self.root)   # opcije se čitaju iz JSON-a na početku svake konverzije
```

Druge funkcije (tema, jezik, OCR, praćenje fascikle, ažuriranje) dodaju sekcije pri uvozu svog modula ili u `App.__init__`:

```python
settings_dialog.register_section(t("Tema"), lambda parent, settings: ThemeFrame(parent, settings))
```

`frame_factory(parent, settings) -> tk.Widget` (pozadina `C["card"]`); widget može imati `collect(settings: dict)`
(upisuje svoje ključeve) i `validate() -> str | None`. „Sačuvaj“: sve `validate()` → ako ima greške, prikaže
sekciju i poruku i ne čuva; inače `load_settings()` + `collect()` svih sekcija + `save_settings()` + `on_saved(s)`.
Ako sekcija treba odmah da primeni promenu (tema, jezik), neka to uradi u `on_saved` ili u svom `collect`.

### Konverzija

`Item.status` dobija vrednost `"skipped"`. U `_build` dodati `self.tree.tag_configure("skipped", foreground=C["muted"])`.

`_row` — u rečnik statusa:

```python
            "skipped": t("Preskočeno — {name} već postoji", name=it.message) if it.message else t("Preskočeno"),
```

`_refresh_buttons`, `_start_or_cancel` (todo), `_on_target_change`, `_on_ppt_mode_change`: svuda gde je lista
`("waiting", "error", "cancelled")` dodati `"skipped"` (posle promene podešavanja korisnik može ponovo).

`_start_or_cancel` — pre pokretanja thread-a:

```python
        self.out_opts = oo.OutputOptions.from_settings(load_settings())
        self.batch_results: list[Path] = []
        self.worker = threading.Thread(target=self._work, args=(todo, out_dir, self.ppt_mode, self.out_opts),
                                       daemon=True)
```

`_work(self, todo, out_dir, ppt_mode, opts)` — pre petlje:

```python
        reserved: set = set()

        def asker(path):
            started, self.started_at = self.started_at, None   # watchdog ne broji vreme dok korisnik bira
            try:
                return settings_dialog.ask_conflict_from_thread(post, path, cancelled=lambda: self.cancel)
            finally:
                self.started_at = started and time.time()

        ask = oo.remembering(asker)
```

i poziv konverzije:

```python
                try:
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)),
                                     opts=opts, n=n, ask=ask, reserved=reserved)
                    try:
                        oo.after_file(it.path, dst, opts)
                    except OSError:
                        log.exception("Ne mogu da prenesem datum na %s", dst)
                    post(("done", it, dst))
                except oo.Skipped as e:
                    post(("skipped", it, str(e)))
                except Exception as e:
                    ...  # kao do sada
```

`_poll`:

```python
                elif kind == "izlaz_sukob":
                    ev[1].show(self.root)          # modalno „Fajl već postoji“; pozadinski thread čeka
                    it = None
                elif kind == "skipped":
                    it.status, it.message = "skipped", ev[2]
                    self.progress["value"] = float(self.progress["value"]) + 1
```

(`ev[1]` kod `izlaz_sukob` nije `Item`, zato `it = None` da se ne zove `_update_row`.) U grani `"done"` dodati
`self.batch_results.append(ev[2])`.

`_finished` — na kraju, samo ako nije otkazano:

```python
        if not self.cancel and self.batch_results:
            try:
                oo.after_batch(self.batch_results, self.out_opts)
            except OSError:
                log.exception("Otvaranje rezultata nije uspelo")
```

Tekst završne poruke: broj preskočenih `sum(i.status == "skipped" for i in self.items)` dodati kao
`t("{n} preskočeno", n=…)` kad je > 0.

`_on_close`: ako `ConflictDialog` čeka, `self.cancel = True` je dovoljan (`ConflictRequest.wait` gleda `cancelled`).

## Ključevi podešavanja (`podesavanja.json`)

| Ključ | Tip / vrednosti | Podrazumevano |
|---|---|---|
| `izlaz_sablon` | str, šablon imena | `"{ime}"` |
| `izlaz_sukob` | `"broj"` \| `"prepisi"` \| `"preskoci"` \| `"pitaj"` | `"broj"` |
| `izlaz_pdf_kvalitet` | `"stampa"` \| `"velicina"` | `"stampa"` |
| `izlaz_pdf_a` | bool | `false` |
| `izlaz_otvori_rezultat` | bool — do 5 rezultata otvara fajlove, više → fasciklu | `false` |
| `izlaz_otvori_fasciklu` | bool — Explorer sa označenim poslednjim fajlom (najviše 3 fascikle) | `false` |
| `izlaz_zadrzi_datume` | bool — datum izmene i nastanka originala prenosi se na rezultat | `false` |

## Build / zavisnosti / CLI

- Nema novih paketa. Koristi već prisutne: pymupdf, Pillow (ImageCms samo kao rezerva), pywin32.
- PyInstaller: moduli se uvoze iz `app.pyw`/`converter.py`, pa ih analiza nalazi; nema podataka za `--add-data`
  (ICC se čita iz Windowsa).
- Nema novih CLI argumenata. `cli.py` može da prosledi `opts=oo.OutputOptions.from_settings(load_settings())`
  u `convert()` ako treba da poštuje ista podešavanja.

## Provera u gotovoj aplikaciji

1. Zupčanik → „Podešavanja“: tri sekcije levo; u „Izlaz“ klik na `{ime}_{format}` — ispod piše
   „Primer: Izveštaj.docx → Izveštaj_PDF.pdf“; upiši `{nesto}` → crvena poruka i „Sačuvaj“ je odbija.
2. Sačuvaj `{ime}_{format}` + „Pitaj“; konvertuj isti Word fajl dvaput: drugi put izlazi „Fajl već postoji“;
   „Prepiši“ zameni fajl, „Preskoči“ → u listi „Preskočeno“, „Dodaj broj“ → `… (1).pdf`.
3. PDF → „Manja veličina“: PDF sa slikama je primetno manji. „Pravi PDF/A“: Word/PowerPoint rezultat u Acrobat-u
   (Svojstva → Standardi) prijavljuje PDF/A-3a, Excel PDF/A-2b.
4. „Zadrži datum originala“: u Exploreru rezultat ima isti „Datum izmene“ kao original.
5. „Otvori konvertovani fajl“ / „Otvori fasciklu“: posle serije se otvara fajl / Explorer sa označenim rezultatom.
6. Samotest: upiši ključeve u `%APPDATA%\Konverter\podesavanja.json` (npr. `"izlaz_sablon": "{ime}_{format}"`)
   pa `Konverter fajlova.exe --samotest log.txt docx fajl.docx` (Word fajl uvek ide u PDF) — u logu je ime
   `fajl_PDF.pdf`.
   (Sa `izlaz_sukob: "pitaj"` samotest čeka na dijalog — ne koristiti ga za samotest.)
