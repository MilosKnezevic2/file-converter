# 15 — Brzina i veličina

Novi fajlovi (gotovi):

| Fajl | Sadržaj |
|---|---|
| `konverter/batch_runner.py` | `run(items, options, emit, cancel_event)` — zamena za `App._work` + `_watchdog` |
| `konverter/tests/test_brzina.py` | `py -I -X utf8 konverter\tests\test_brzina.py` (~25 s), `--office` dodaje pravi Word (~5 s više) |

Nove zavisnosti: **nema** (samo standardna biblioteka: `multiprocessing`, `concurrent.futures`).

Najveći dobitak nije paralelizam nego **Word i isključen štampač** (odeljak 1c): prvi Word → PDF u
seriji trajao je 47–95 s, sada ~0,6 s.

---

## 1. Merenja (Snapdragon X Elite, 12 jezgara, 16 GB; računar je bio opterećen drugim agentima, pa su brojevi okvirni)

### 1a. Thread-ovi ili procesi (GIL)

8 PDF-ova, vreme cele serije (`bench`: isti fajlovi, izlaz u `%TEMP%`):

| Konverzija | redom | 2 thread-a | 4 thread-a | 2 procesa | 4 procesa | 6 procesa | 8 procesa |
|---|---|---|---|---|---|---|---|
| PDF → Excel (pdfplumber), 8 × 30 str. | 8,3 s | 11,2 s | 11,0 s | 5,6 s | **3,0 s** | 3,3 s | 3,5 s |
| PDF → PPT kao slike (pypdfium2), 8 × 30 str. | 54,9 s | — | — | 28,5 s | 22,9 s | 27,8 s | 18,2 s |
| PDF → PPT izmenjivi (PyMuPDF), 8 × 15 str. | 9,6 s | — | — | 5,5 s | 3,4 s | 2,9 s | 2,6 s |

- Thread-ovi su **sporiji** od rada redom (pdfplumber je čist Python, GIL). PyMuPDF i pypdfium2 nisu
  thread-safe (dokumentovano), pa ih nisam ni merio u thread-ovima — tamo bi trebalo zaključavanje,
  što je opet rad redom.
- Procesi: 2,5–3,5× brže. Pokretanje jednog procesa + uvoz biblioteka: **1,2–1,4 s** (4,4 s kad
  Defender prvi put skenira). Zato `MAX_WORKERS = 4` (ostavlja jezgra Office-u i interfejsu);
  preko 4 dobitak je mali, a svaki proces je ~80–125 MB.
- Memorija: proces posle uvoza ~52 MB, vrh pri 30 strana: Excel 87 MB, slike 125 MB, izmenjivi 81 MB.
  Topao proces u mirovanju: 81 MB (privatno 70 MB).
- Topao proces (`warm_up`): jedan PDF → Excel (4 strane) od klika do „done“ **0,16–0,32 s** (hladno ~1,4 s+).

### 1b. Mešovita serija (2 RTF → PDF, 1 PDF → Word, 4 PDF → Excel × 30 str., 2 PDF → PPT slike × 10 str.)

| | 1. merenje | 2. merenje |
|---|---|---|
| staro (`_work`, sve redom) | 84,9 s | 100,5 s |
| staro + PDF štampač za Word (1c) | 8,9 s | 10,5 s |
| **batch_runner** (procesi + PDF štampač) | **5,1 s** | **6,8 s** |

U starom redu je prvi RTF → PDF sam trajao 78,1 s / 94,8 s; ostalih 8 fajlova zajedno ~6 s.
`test_brzina.py --office` (RTF → PDF, PDF → Word, 2 × PDF → Excel): 75,8 s pre, 4,7–5,3 s posle.

### 1c. Word čeka isključen podrazumevani štampač

Podrazumevani štampač je mrežni „EPSON ET-2950 Series“ (WSD). Skrivena Word instanca pri **prvom**
`ExportAsFixedFormat` raspoređuje strane po njemu i čeka ga: izmereno 46,8 s, 48,5 s, 74,9 s (jedan
poziv, bez ponavljanja u `retry`). Drugi izvoz u istoj sesiji: 0,1–0,2 s. Sa
`WordBasic.FilePrintSetup("Microsoft Print to PDF", 0, 0, 1)` (poslednji argument =
DoNotSetAsSysDefault): **0,6 s**, sistemski podrazumevani štampač ostaje EPSON (provereno i preko
registra i preko WMI). PDF → Word prvi put: 3,5 s → 1,2 s. PowerPoint (0,6 s) i Excel (1,4 s, već
koristi PDF štampač) nemaju ovaj problem.

**Ne koristiti `word.ActivePrinter = …`**: to menja sistemski podrazumevani štampač, a uz Windows
opciju „Neka Windows upravlja podrazumevanim štampačem“ (`LegacyDefaultPrinterMode = 0`) promena
ostaje upisana u `HKCU\Printers\Defaults\{mreža}` i posle `win32print.SetDefaultPrinter` (Word i
WMI su i dalje videli „Microsoft Print to PDF“). Tokom merenja mi se to desilo i vratio sam EPSON
preko `Win32_Printer.SetDefaultPrinter`. Isto važi za `_with_pdf_printer` u Excel-u: on postavlja
`excel.ActivePrinter`, što kod Excel-a ne menja sistemski štampač, pa je u redu.

`batch_runner.OfficeSession` (podklasa `converter.OfficeSession`) to već radi; vidi 3. za prenos u
`converter.py`.

### 1d. Pokretanje aplikacije (do pojave prozora)

| | medijana | raspon |
|---|---|---|
| instalirani `.exe` (opterećen računar) | ~0,7 s | 0,51–1,47 s |
| instalirani `.exe` (miran računar) | ~0,32 s | 0,27–1,26 s |
| prvo pokretanje (hladno, Defender) | 4,2 s | |
| iz izvora, `pythonw app.pyw` | ~0,68 s | 0,34–0,96 s |
| iz izvora, lenji tkdnd (2.6) | **~0,48 s** | 0,24–0,85 s |
| build B/C sa lenjim tkdnd | **~0,26 s** | 0,23–0,41 s |

Faze iz izvora (bez `mainloop`): Python ~250 ms · uvoz `app.pyw` 180–210 ms · `tk.Tk()` 180–400 ms ·
**tkdnd 160–510 ms** · `setup_display` 5 ms (605 fontova, brzo) · ikona 12–20 ms · `App()` 20–40 ms ·
prvo crtanje ~125 ms.

`python -X importtime` za `app.pyw`: tkinter 30 ms, dataclasses 31 ms (vuče `inspect`), pathlib 18,
json 14, ctypes 13, queue 10, subprocess 7, converter 5,5, tkinterdnd2 3 ms. **Teške biblioteke se već
uvoze lenjo** u svim modulima (provereno za svih 37 modula u `konverter\`): pymupdf 330 ms,
pdfplumber 480, pypdfium2 340, pptx 370, openpyxl 430 ms — plaćaju se pri prvoj konverziji (u
procesu: unapred, preko `warm_up`). Jedini modul sa skupim uvozom na vrhu je `updater.py`
(`urllib.request` → ssl, http.client, email: ~58 ms) — vidi 4.

---

## 2. app.pyw

Isečci su primenjeni na kopiju `app.pyw` (u `%TEMP%`), zapakovani PyInstaller-om i provereni sa
`--samotest` (xlsx: 3 PDF + RTF; pptx: 2 PDF; docx: 1 PDF) — sve „done“, bez zaostalih procesa,
`DND: True`.

### 2.1 Uvoz i `freeze_support` (OBAVEZNO)

Uz ostale uvoze:

```python
import batch_runner  # noqa: E402
```

Dno fajla — `freeze_support()` mora biti **pre** `main()`, dakle i pre provere jedne instance
(`single_instance`), dnevnika i Tk-a; inače bi pomoćni proces u zapakovanoj aplikaciji pokrenuo još
jedan prozor ili prosledio svoje argumente prvoj instanci:

```python
if __name__ == "__main__":
    import multiprocessing

    multiprocessing.freeze_support()
    main()
```

### 2.2 `App.__init__`

Obrisati `self.session`, `self.started_at`, `self.last_dialog_check`, `self.dialog_message`; dodati:

```python
        self.cancel_event = threading.Event()
```

### 2.3 `_start_or_cancel`

Grana za otkazivanje:

```python
        if self._busy():
            self.cancel = True
            self.cancel_event.set()
            self.status.configure(text="Otkazujem…")
            return
```

Pokretanje (umesto `self.worker = threading.Thread(target=self._work, …)`):

```python
        self.cancel = False
        self.cancel_event = threading.Event()
        self.progress.configure(maximum=len(todo), value=0)
        self.detail.configure(text="")
        s = load_settings()
        opts = batch_runner.Options(out_dir=out_dir, ppt_mode=self.ppt_mode,
                                    workers=int(s.get("brzina_procesi", 0)))
        self.worker = threading.Thread(target=batch_runner.run, daemon=True,
                                       args=(todo, opts, self.events.put, self.cancel_event))
        self.worker.start()
```

### 2.4 Brisanje `_work` i `_watchdog`

Obe metode se brišu (watchdog skrivenih Office dijaloga, `HARD_TIMEOUT`, `kill_all` posle prekida i
nova sesija su sada u `batch_runner`). U `_poll` obrisati prvi red `self._watchdog()`. Konstante
`DIALOG_CHECK_AFTER`, `HARD_TIMEOUT` i `import time` ostaju neiskorišćeni — obrisati.
Događaji su isti, pa `_poll`, `_finished` i `_self_test` ostaju kakvi jesu. Redni broj u
('start', item, n, total) je redosled stvarnog početka (sa procesima nije isti kao redosled u listi).

### 2.5 `_on_close` i kraj `main()`

```python
            self.cancel = True
            batch_runner.abort_all()     # umesto: if self.session: self.session.kill_all()
```

U `main()`, posle `App(root)` i na kraju:

```python
    if load_settings().get("brzina_topli_proces", True):
        root.after(1500, batch_runner.warm_up)   # topao pomoćni proces: prva konverzija kreće odmah
    ...
    root.mainloop()
    batch_runner.shutdown()
```

### 2.6 Lenji tkdnd (opciono, −0,2 s do prozora)

Uvoz na vrhu zameniti sa:

```python
TkinterDnD = None   # tkdnd se učitava tek kad se prozor pojavi (App._enable_dnd)
DND_FILES = "DND_Files"
```

U `_build` obrisati oba bloka `if TkinterDnD: … drop_target_register …` (za `self.drop` i
`self.tree`) i dodati metodu:

```python
    def _enable_dnd(self):
        """Prevlačenje fajlova: tkdnd (0,2–0,5 s) se učitava tek kad se prozor već vidi."""
        global TkinterDnD
        try:
            from tkinterdnd2 import TkinterDnD as dnd

            dnd._require(self.root)
        except Exception:  # bez drag & drop-a aplikacija i dalje radi preko dugmeta
            return
        TkinterDnD = dnd
        self.drop.drop_target_register(DND_FILES)
        self.drop.dnd_bind("<<DropEnter>>", lambda e: (self._draw_drop(True), e.action)[1])
        self.drop.dnd_bind("<<DropLeave>>", lambda e: (self._draw_drop(False), e.action)[1])
        self.drop.dnd_bind("<<Drop>>", self._on_drop)
        self.tree.drop_target_register(DND_FILES)
        self.tree.dnd_bind("<<Drop>>", self._on_drop)
```

U `main()`: `root = tk.Tk()` (bez `TkinterDnD.Tk()` i bez `global TkinterDnD` bloka) i posle
`app = App(root)`: `root.after(100, app._enable_dnd)`. (`tkinterdnd2` metode se dodaju na
`tkinter.BaseWidget` pri uvozu, pa rade i na običnom `tk.Tk` root-u posle `_require`; isto koristi
`tools_window` iz #07.) Ako neka druga funkcija proverava `TkinterDnD` pre nego što se učita (prvih
100 ms), neka koristi `app._enable_dnd` ili proveri ponovo kasnije.

### 2.7 Kako se `_work` izmene drugih funkcija prenose u `Options`

Više beleški (01, 03, 08, 09, 10, 11, 12, 16, 17, 19) menja `_work`. U `batch_runner`-u:

| Potreba | `Options` | Napomena |
|---|---|---|
| dodatni argumenti za `cv.convert` isti za sve (`image_opts` #08, `slide_size` #10, `ocr_enabled`/`ocr_lang` #01, `opts` #11) | `convert_kwargs={...}` | moraju moći kroz `pickle` da bi stavka išla u proces |
| argumenti po stavci (`pages=it.pages` #03, fascikla praćenja #17) | `item_kwargs=lambda it: {"pages": it.pages, "out_dir": it.out_dir if it.watch_target else None}` | `"out_dir"` menja fasciklu te stavke (`None` = opšta) |
| povratni poziv → događaj (`ocr_progress` #01) | `event_kwargs={"ocr_progress": "ocr"}` | stiže kao `("ocr", item, d, total)`; radi i iz procesa; baca izuzetak posle „Otkaži“ |
| korak posle uspešne konverzije (žig #16, datum fajla #11 `oo.after_file`) | `post=functools.partial(pdf_stamp.apply_after_convert, stamp=stamp)` | `post(dst, progress=…) -> Path \| None`; radi u istom procesu kao konverzija; mora biti funkcija modula (ne lambda) da bi išao u proces |
| pitanje korisniku pre konverzije (izbor tabela #09) | `prepare=lambda it, emit: …` | `(item, emit) -> dict \| None`; radi u glavnoj traci pre konverzija, sme da čeka odgovor iz `_poll` (kao „pick“ događaj iz #09); `None` = stavka „Otkazano“; vraćeni dict ide u `convert` |
| pitanje usred konverzije (`ask`/`reserved` #11) | `convert_kwargs={"ask": ask, …}` | funkcija ne može u drugi proces → **sve takve stavke automatski idu u glavnu traku** (redom, kao ranije) |
| istorija (#12), praćenje (#17 `finished`), dnevnik (#19) | — | upisivati u `_poll` na 'done'/'error'/'cancelled' (trajanje = vreme od 'start' događaja); `batch_runner` greške piše preko `applog.log` |
| staro ponašanje, sve redom | `mode=batch_runner.THREAD` | za poređenje ili ako nešto u procesu ne radi |

Primer sa više funkcija odjednom:

```python
        opts = batch_runner.Options(
            out_dir=out_dir, ppt_mode=self.ppt_mode, workers=int(s.get("brzina_procesi", 0)),
            convert_kwargs={"image_opts": self._image_opts(), "ocr_enabled": self.ocr_row.active,
                            "ocr_lang": self.ocr_row.lang},
            item_kwargs=lambda it: {"pages": it.pages},
            event_kwargs={"ocr_progress": "ocr"},
        )
```

Ako `convert` ne prima neki argument, ta stavka dobija grešku `convert() got an unexpected keyword
argument …` — `convert_kwargs` sme da sadrži samo ono što je u `converter.convert` već integrisano.

Spajanje slika u jedan PDF (#08, `cv.merge_images`) nije jedna stavka → pozvati ga u `_start_or_cancel`
pre `batch_runner.run` u istom thread-u, ili kao poseban `run` pre ovog (kratko je).

Šta `batch_runner` radi sam:
- Office stavke (`needs_office`: Office → PDF, PDF → Word) idu redom kroz **jednu** sesiju u jednom
  thread-u; sesija se pravi tek kad zatreba (serija bez Office-a ne dira COM).
- Posle prekida (otkazivanje, watchdog, pad) sledeća Office stavka dobija svežu sesiju.
- Watchdog: posle 8 s proverava `session.blocking_dialogs()`, pa `kill_all()` i poruka iz
  `cv.explain_dialog`; posle 15 min prekid. Isto kao do sada.
- „Otkaži“: gasi Office sesiju (`kill_all`), procesi staju na sledećoj strani (`progress` baca
  izuzetak), stavke koje nisu počele → „Otkazano“; posle 10 s se pomoćni procesi gase na silu.
- Dve stavke sa istim izlaznim imenom (ista fascikla + isto ime + isti cilj, npr. `a\x.pdf` i
  `b\x.pdf` → `x.xlsx`) nikad ne rade istovremeno, pa `unique_path` i dalje daje `x (1).xlsx`.
- Pad pomoćnog procesa (npr. u MuPDF-u): ta stavka dobija grešku „Konverzija ovog fajla je srušila
  pomoćni proces.“, ostale idu jednom u nove procese; aplikacija ne pada.
- Jedan Python fajl bez Office-a i bez toplog procesa radi u glavnoj traci (hladan proces se ne isplati).
- Pomoćni procesi rade sa prioritetom „ispod normalnog“, pa interfejs ostaje brz.

## 3. converter.py (preporuka)

Ispravku za Word štampač bolje je imati u `OfficeSession.app()` (koristi je i `cli.py`). Posle
`self._apps[name] = app`:

```python
            if name == "Word":
                _word_pdf_printer(app)
```

i nova funkcija (iznad `retry`):

```python
def _word_pdf_printer(word):
    """Word pri prvom izvozu u PDF čeka podrazumevani štampač; ako je to isključen mrežni štampač,
    to traje 45–95 s. Ova instanca dobija „Microsoft Print to PDF“, a sistemski štampač se ne menja."""
    try:
        import win32print

        name = next((p["pPrinterName"] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL, None, 2)
                     if (p.get("pDriverName") or "").lower() == "microsoft print to pdf"), None)
        if name:
            wb = word.WordBasic
            wb._FlagAsMethod("FilePrintSetup")
            wb.FilePrintSetup(name, 0, 0, 1)  # .Printer, .Options, .Network, .DoNotSetAsSysDefault
    except Exception:
        pass
```

Posle toga u `batch_runner.py` može da se obriše klasa `OfficeSession` i `pdf_printer()`, a u
`run()` `session_factory or OfficeSession` → `session_factory or cv.OfficeSession` (radi i bez toga).
Napomena: Word sada raspoređuje strane po PDF štampaču (kao Excel već radi) — u retkim slučajevima
prelom strane može da se razlikuje od onoga što korisnik vidi uz EPSON.

## 4. Lenji uvozi (konkretno)

1. tkdnd — 2.6 (najveći dobitak, ~0,2 s).
2. `updater.py` (#18): `urllib.request`/`urllib.error`/`urllib.parse` sa vrha premestiti u funkcije
   koje ih koriste (`_open`, provera URL-a…), ~58 ms manje ako se `updater` uvozi pri pokretanju:

   ```python
   def _open(url, timeout):
       import urllib.request
       ...
   ```

   ili u `app.pyw` uvoziti `updater`/`update_ui` tek u `root.after(…)` povratnom pozivu koji
   proverava ažuriranje.
3. Prozori koji se otvaraju na klik (`tools_window`, `history_window`, `preview`, `settings_dialog`,
   `table_picker`, `password_dialog`, `stamp_ui`, `watch_ui`) uvoziti unutar metode (kao u #07
   `_open_tools`), ne na vrhu `app.pyw` — svaki je 70–300 ms sa svojim zavisnostima.
4. Teške biblioteke (pymupdf, pypdfium2, pdfplumber, pptx, openpyxl, PIL, winrt) i dalje samo
   unutar funkcija — sada je tako u svim modulima; pri dodavanju novog koda ne vraćati ih na vrh.
5. `dataclasses` (31 ms, vuče `inspect`) i `json`/`subprocess` su mali; ne isplati se dirati.

## 5. Build (installer\build.py, vlasnik #06)

| | veličina | fajlova | zip (deflate 6) | samotest |
|---|---|---|---|---|
| sadašnja instalacija | 122,5 MB | | | |
| A — `build.py` danas, sadašnji kod (sa winrt + pillow_heif) | 134,5 MB | 1524 | 60,0 MB | OK |
| **B — preporuka** | **115,4 MB** (−19,1 MB) | 458 | 54,6 MB | OK |
| C — B + bez pdfplumber/pdfminer/cryptography (tek posle #09) | 100,0 MB (−34,5 MB) | 290 | 45,1 MB | OK |

Sve tri varijante: `--samotest` xlsx (3 PDF + RTF; procesi + Word istovremeno), pptx (2 PDF),
docx — sve „done“, bez zaostalih procesa. Pokretanje se ne menja merljivo (učitavaju se samo DLL-ovi
koji trebaju); manje fajlova = brža instalacija i kraće skeniranje pri prvom pokretanju.

### 5.1 `COLLECT` (zameniti)

`--collect-all` za pymupdf vuče `mupdf-devel` (`.lib` + zaglavlja, ~6 MB) i sve `.py` kao fajlove;
za tkinterdnd2 vuče tkdnd za 7 platformi. pyinstaller-hooks-contrib (2026.9) već ima hook-ove za
`pptx`, `pdfminer`, `pypdfium2`, `pypdfium2_raw`, `tkinterdnd2` (samo `win-arm64`), `openpyxl`:

```python
COLLECT = ["--hidden-import", "pymupdf", "--collect-submodules", "pymupdf", "--collect-binaries", "pymupdf"]
OPTIONAL_COLLECT = ["winrt", "pillow_heif"]   # bez izmene
```

### 5.2 Isključivanje modula (novo)

```python
EXCLUDE = ["win32ui", "pywin", "win32uiole", "dde", "win32trace",          # Pythonwin/MFC (makepy se ne koristi)
           "lxml.objectify", "lxml.html", "lxml.isoschematron", "lxml.cssselect",
           "tkinter.test", "unittest", "pydoc", "doctest", "lib2to3", "xmlrpc", "pdb"]
# tek kad se primeni #09 (pdf_excel umesto converter.pdf_to_excel) i niko više ne uvozi pdfplumber:
# EXCLUDE += ["pdfplumber", "pdfminer", "cryptography", "charset_normalizer"]


def exclude_args() -> list[str]:
    return [a for m in EXCLUDE for a in ("--exclude-module", m)]
```

U `build_app`: `args += collect_args() + exclude_args()`.
`ssl`/`libssl`/`libcrypto` ostaju (koristi ih `updater` za https). Proverio sam `warn-*.txt`: isključene
module uvoze samo `if __name__ == "__main__"` grane (pdfminer.ccitt, fontTools) i `win32com.client.makepy`.

### 5.3 Čišćenje posle build-a (novo)

```python
PRUNE = ["_tcl_data/tzdata", "_tcl_data/msgs", "_tk_data/images", "_tk_data/demos", "pymupdf/mupdf-devel"]
KEEP_ENC = {"utf-8.enc", "ascii.enc", "unicode.enc", "iso8859-1.enc", "iso8859-2.enc", "iso8859-5.enc",
            "cp1250.enc", "cp1251.enc", "cp1252.enc", "cp437.enc", "cp850.enc", "cp852.enc", "cp855.enc",
            "cp866.enc"}


def prune(app_dir: Path):
    """Tcl vremenske zone/poruke, Tk slike i Tcl kodne strane koje aplikacija ne koristi (~2,8 MB)."""
    internal = app_dir / "_internal"
    for rel in PRUNE:
        shutil.rmtree(internal / rel, ignore_errors=True)
    for f in (internal / "_tcl_data" / "encoding").glob("*.enc"):
        if f.name not in KEEP_ENC:
            f.unlink()
```

Pozvati u `build_app` posle `pyinstaller(...)`: `prune(WORK / "dist" / version.APP_NAME)`.
(`clock format` sa vremenskim zonama i Tcl poruke se u aplikaciji ne koriste; kodne strane za
srpsku latinicu/ćirilicu, zapadnu Evropu i DOS su zadržane.)

### 5.4 Šta nisam dirao i zašto

- `libx265` (5,2 MB) dolazi uz `pillow_heif`/libheif; DLL je zavisnost `.pyd`-a i ne može da se izbaci.
- UPX: nema ARM64 PE podršku, a usporava pokretanje i izaziva lažne uzbune antivirusa — ne koristiti.
- `--onefile`: raspakuje ~115 MB pri svakom pokretanju (sekunde) — ostati na `--onedir`.
- `--optimize 2` (bez docstring-ova) nisam isprobao: neke biblioteke čitaju docstring-ove.

## 6. Novi ključevi podešavanja

| Ključ | Vrednost | Podrazumevano |
|---|---|---|
| `brzina_procesi` | broj pomoćnih procesa; `0` = automatski (`min(4, broj jezgara − 1)`) | `0` |
| `brzina_topli_proces` | `true` = jedan pomoćni proces se pokrene 1,5 s posle prozora (~80 MB) | `true` |

UI za njih nije potreban; ako #11 (podešavanja) želi: „Paralelne konverzije“ (broj) i „Brži prvi
klik (proces u pozadini)“.

## 7. Novi tekstovi za prevod (t())

„Neočekivana greška: konverzija je prekinuta.“, „Konverzija je trajala predugo pa je prekinuta.“
(isti tekst kao u sadašnjem `app.pyw`), „Konverzija ovog fajla je srušila pomoćni proces.“

## 8. Kako proveriti u gotovoj aplikaciji

1. Prevuci 6–8 PDF-ova od po 20+ strana, cilj Excel → Konvertuj: više redova istovremeno pokazuje
   „Strana N od M…“; u Task Manager-u se vide 2–4 dodatna procesa „Konverter fajlova“ (prioritet
   „ispod normalnog“). Posle zatvaranja aplikacije ne ostaje nijedan.
2. Ista lista + jedan `.docx` → Word radi istovremeno sa PDF-ovima; prvi `.docx` → PDF traje ~1 s
   (ranije do 95 s kad je EPSON isključen). Podrazumevani štampač u Windows-u ostaje EPSON.
3. Tokom serije „Otkaži“ → za ≤ 1 s svi redovi „Otkazano“ ili „Gotovo“, dugme se vraća na „Konvertuj“.
4. `a\izvestaj.pdf` i `b\izvestaj.pdf` u isti izlazni folder → `izvestaj.xlsx` i `izvestaj (1).xlsx`.
5. Zatvaranje prozora tokom konverzije → „Da prekinem i zatvorim?“ → Da: proces se gasi odmah.
6. Samotest: `"…\Konverter fajlova.exe" --samotest C:\Temp\log.txt xlsx a.pdf b.pdf c.pdf pismo.rtf` → 4 × done.
7. Automatski: `py -I -X utf8 konverter\tests\test_brzina.py [--office]` → „OK“.

## 9. Ograničenja

- Python konverzije u procesima nemaju HARD_TIMEOUT (nisu ga imale ni ranije); Office stavke imaju.
- Posle prisilnog gašenja procesa (10 s posle „Otkaži“, zatvaranje prozora) može ostati nedovršen
  izlazni fajl ako je proces baš snimao (`convert` tada ne stigne da ga obriše).
- Ključ za „isto izlazno ime“ je (fascikla, ime izvora, cilj). Ako #11 uvede šablon imena koji ne
  sadrži ime izvora (npr. samo datum), dve stavke mogu istovremeno dobiti isto ime — tada ili
  proširiti `_key` u `batch_runner` ili koristiti `mode=THREAD`.
- `preview.py` crta pypdfium2 u svom thread-u; stavke koje rade u glavnoj traci (jedan PDF bez
  toplog procesa, `mode=THREAD`, nepikl-abilni argumenti) i dalje mogu koristiti pdfium istovremeno sa
  pregledom — isto kao sadašnji `_work`. Stavke u procesima to više ne mogu.
- OCR (winrt) u pomoćnom procesu nije proveren u zapakovanoj aplikaciji (samotest ga ne pokriva);
  winrt se pakuje isto u A/B/C.
- Ako dve serije rade istovremeno (npr. praćenje fascikle #17 + ručna serija), druga pravi svoje
  procese (bez toplog starta).
