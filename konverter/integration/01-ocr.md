# 01 — OCR za skenirane PDF-ove

Skenirani PDF (strana = samo slika) se pre konverzije provlači kroz **ugrađeni Windows OCR**
(`Windows.Media.Ocr`, lokalno, bez interneta), pa Word, Excel i PowerPoint dobijaju pravi tekst.

Novi fajlovi:

| Fajl | Šta je |
|---|---|
| `konverter/ocr.py` | mašina: `needs_ocr`, `ocr_pdf`, `mode_for`, `for_target`, `languages`, `is_available`, `OcrError` |
| `konverter/ocr_ui.py` | red sa opcijama u glavnom prozoru (`OcrOptions`), `progress_text()` |
| `konverter/tests/test_ocr.py` | test od kraja do kraja (`py -I -X utf8 konverter\tests\test_ocr.py` → „OK“) |

## Šta je izmereno i kako integracija bira oblik tekstualnog sloja

`ocr_pdf(src, dst, lang=None, progress=None, mode=..., pages=None)` pravi PDF sa tekstualnim slojem u
jednom od dva oblika:

* `MODE_SEARCHABLE` — originalna slika ostaje, preko nje nevidljiv tekst (render mode 3), reč po reč
  na tačnom mestu (horizontalno skaliran na širinu reči). Klasičan „pretraživ PDF“.
* `MODE_EDITABLE` — strana se pravi iznova: uspravna (OCR sam nalazi list skeniran postrance/naopako)
  i ispravljena (iskošenje), reči su **vidljiv tekst** u boji slova (Arial, ujednačena veličina po redu,
  zajednička osnovna linija za delove istog reda tabele), slova su obrisana sa slike, **linije tabela i
  okvira postaju vektorske linije**, a ostatak slike (logo, pečat, fotografija, neprepoznat znak) ide kao
  zasebne male slike. Reči „usred fotografije“ ostaju na slici kao nevidljiv sloj.

Rezultati testa od kraja do kraja (sken fakture: naslov u boji, pasus sa č ć š đ ž, tabela sa linijama,
logo; 200 dpi):

| Cilj | Bez OCR-a | MODE_SEARCHABLE | MODE_EDITABLE |
|---|---|---|---|
| Word (PDF Reflow) | Word radi **svoj** OCR: tekst ima greške („đak“ → „dak“), tabela nije tabela | isto kao bez OCR-a — **Word ignoriše nevidljiv sloj** | 100 % reči, **prava Word tabela** (`w:tbl`), pasusi, logo kao slika |
| Excel (pdfplumber) | greška „PDF ne sadrži tekst“ | 100 % reči, ali bez tabele (tekst po kolonama) | 100 % reči, **prava tabela** (iz vektorskih linija), brojevi kao brojevi |
| PowerPoint izmenjivo (pdf_pptx) | samo slika | samo slika — **pdf_pptx preskače nevidljiv tekst** | 100 % reči, text box-ovi + **prava PowerPoint tabela** |
| PowerPoint kao slike | slika, prazne beleške | slika + **tekst u beleškama slajda** | slika (prerađena strana) + beleške |

Dve važne sitnice otkrivene usput (rešene u `ocr.py`):

1. PyMuPDF upisuje ToUnicode mapu sa `bfrange` nizovima koje **Wordov PDF Reflow ne razume** — Word
   umesto teksta dobije brojeve glifova (`,]YHãWDM` umesto `Izveštaj`), a razmak se mapira u U+00A0.
   `_fix_tounicode()` zato posle `subset_fonts()` upisuje prost `bfchar` spisak (proveren u Wordu).
2. Reči se pišu sa pravim razmakom na kraju; bez njega pdfplumber i Word spajaju reči kad je razmak na
   skenu uži od 3 pt.

**Izbor oblika** (`ocr.mode_for(target, ppt_mode)`):

| Cilj | Oblik |
|---|---|
| Word | `MODE_EDITABLE` |
| Excel | `MODE_EDITABLE` |
| PowerPoint izmenjivo | `MODE_EDITABLE` |
| PowerPoint kao slike | `MODE_SEARCHABLE` |
| „pretraživ PDF“ (samostalno, CLI) | `MODE_SEARCHABLE` |

Koje strane idu na OCR: `pages_needing_ocr(pdf, visible=...)` — strana kojoj slika(e) pokrivaju ≥ 50 %
površine, a ima < 15 pravih slova. Za `MODE_EDITABLE` (`visible=True`) i strana koja ima **samo nevidljiv
tekst** (PDF koji je skener već „OCR-ovao“) ide na OCR, jer bi Word/pdf_pptx taj sloj ignorisali.
Strane sa pravim tekstom ostaju netaknute.

## converter.py — šta dodati (isečak proveren na kopiji modula)

1. Potpis `convert()` dobija tri argumenta:

```python
def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, ocr_enabled: bool = True,
            ocr_lang: str | None = None, ocr_progress=None) -> Path:
```

2. U `convert()` blok `try:` sa granama se obmotava u `with _ocr_source(...) as pdf:` i u granama za PDF
   ulaz se koristi `pdf` umesto `src` (Office → PDF grana ostaje sa `src`). `dst` se i dalje računa iz
   originalnog `src` (pre `try`), pa ime izlaza ostaje isto:

```python
    try:
        with _ocr_source(src, kind, target, ppt_mode, ocr_enabled, ocr_lang, ocr_progress) as pdf:
            if target == PDF:
                fn = {WORD: word_to_pdf, PPT: ppt_to_pdf, EXCEL: excel_to_pdf}[kind]
                _via_temp_copy(session, fn, src, dst)
            elif target == WORD:
                _via_temp_copy(session, pdf_to_word, pdf, dst)
            elif target == PPT and ppt_mode == PPT_IMAGES:
                pdf_to_ppt(pdf, dst, progress=progress)
            elif target == PPT:
                import pdf_pptx

                pdf_pptx.convert(pdf, dst, progress=progress)
            elif target == EXCEL:
                pdf_to_excel(pdf, dst, progress=progress)
    except ConversionError:
        ...  # ostaje isto
```

3. Nova pomoćna funkcija (npr. iznad `_long`):

```python
def _ocr_source(src: Path, kind: str, target: str, ppt_mode: str, enabled: bool, lang, progress):
    """Skenirani PDF prvo dobija tekstualni sloj (ocr.py); inače se radi sa originalom."""
    from contextlib import nullcontext

    if kind != PDF or not enabled:
        return nullcontext(src)
    import ocr

    return ocr.for_target(src, target, ppt_mode, lang=lang, progress=progress)
```

`ocr` se uvozi **unutar funkcije** (ocr.py na vrhu uvozi `converter`, pa bi uvoz na vrhu napravio krug).
`for_target` pravi privremenu kopiju u `%TEMP%\kf_ocr_*` sa **istim imenom kao original** i briše je
posle konverzije. `OcrError` je podklasa `ConversionError`, pa postojeći `except` prikazuje poruku.
Ako Windows OCR ne postoji: za Word se nastavlja sa originalom (Word ima svoj, slabiji OCR), za Excel i
PowerPoint dolazi jasna greška „Windows OCR nije dostupan na ovom računaru…“.

Opciono: poruka u `pdf_to_excel` („PDF ne sadrži tekst (verovatno je skeniran kao slika)…“) sada se vidi
samo kad je OCR isključen — može da dobije dodatak „Uključi „Prepoznaj tekst (OCR)“ pa pokušaj ponovo.“

## app.pyw — šta dodati

```python
import ocr_ui  # noqa: E402      (uz ostale uvoze posle sys.path.insert)
```

`__init__`: posle `s = load_settings()` zapamti podešavanja za `_build`:

```python
        self._start_settings = s
```

`_build`: odmah posle reda „PDF pretvori u:“ (`opts.pack(...)` + `ppt_box`), pre `self.hint`:

```python
        self.ocr_row = ocr_ui.OcrOptions(wrap, self._start_settings, on_change=self._save)
        self.ocr_row.pack(fill="x", pady=(px(8), 0))
```

`_save`: ne briši tuđe ključeve i dodaj OCR ključeve:

```python
    def _save(self):
        data = {**load_settings(), "pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                "out_mode": self.out_mode.get(), "out_dir": self.out_dir}
        if hasattr(self, "ocr_row"):
            data.update(self.ocr_row.settings())
        save_settings(data)
```

`_start_or_cancel`: prosledi izbor radnom thread-u:

```python
        self.worker = threading.Thread(target=self._work, args=(todo, out_dir, self.ppt_mode,
                                       self.ocr_row.active, self.ocr_row.lang), daemon=True)
```

`_work(self, todo, out_dir, ppt_mode, ocr_on=True, ocr_lang=None)` — poziv `convert`:

```python
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)),
                                     ocr_enabled=ocr_on, ocr_lang=ocr_lang,
                                     ocr_progress=lambda d, total, it=it: self._ocr_step(it, d, total))
```

Nova metoda (zove se iz radnog thread-a posle svake strane):

```python
    def _ocr_step(self, it: Item, done: int, total: int):
        if self.cancel:  # „Otkaži“: OCR nije Office, pa ga kill_all ne zaustavlja
            raise cv.ConversionError("Otkazano.")
        self.started_at = time.time()  # dug OCR ne sme da okine HARD_TIMEOUT namenjen Office-u
        self.events.put(("ocr", it, done, total))
```

`_poll`, uz ostale grane:

```python
                elif kind == "ocr":
                    it.message = ocr_ui.progress_text(ev[2], ev[3])
```

Opciono u `_update_hint()` (kad `self.ocr_row.active`): dodati rečenicu
`t("Skenirani PDF-ovi prvo prolaze kroz prepoznavanje teksta (OCR).")`.

`--samotest` radi bez izmena: OCR je podrazumevano uključen.

## Podešavanja (`podesavanja.json`)

| Ključ | Tip | Podrazumevano | Značenje |
|---|---|---|---|
| `ocr_ukljucen` | bool | `true` | „Prepoznaj tekst (OCR)“ / „Ostavi kao sliku“ |
| `ocr_jezik` | str | `""` | oznaka OCR jezika (`sr-Latn-RS`, `en-US`…); `""` = jezik iz Windows profila |

Ako Windows OCR nije dostupan, red prikazuje samo poruku, a sačuvana želja korisnika se ne menja.

## Nove zavisnosti

Instalirano (`py -m pip install …`, sve ima win_arm64/čist-Python wheel; PyWinRT 4.x):

```
winrt-runtime                       4.1.0  (cp313-win_arm64)
winrt-Windows.Media.Ocr             4!10.0.28000.2957
winrt-Windows.Graphics.Imaging      4!10.0.28000.2957
winrt-Windows.Storage.Streams       4!10.0.28000.2957
winrt-Windows.Globalization         4!10.0.28000.2957
winrt-Windows.Foundation            4!10.0.28000.2957
winrt-Windows.Foundation.Collections 4!10.0.28000.2957
```

Za `requirements.txt`:

```
# Windows OCR (Windows.Media.Ocr) za skenirane PDF-ove
winrt-runtime
winrt-Windows.Media.Ocr
winrt-Windows.Graphics.Imaging
winrt-Windows.Storage.Streams
winrt-Windows.Globalization
winrt-Windows.Foundation
winrt-Windows.Foundation.Collections
```

Pillow i PyMuPDF već postoje. numpy nije potreban.

## Build (PyInstaller)

Ništa ručno: `winrt-runtime` registruje sopstveni PyInstaller hook (entry point `pyinstaller40`) koji
pakuje `_table.pywinrt` fajlove svih instaliranih projekcija. Provereno: probni `--onedir --windowed`
build skripte koja uvozi `ocr` je u zapakovanom obliku prepoznala tekst u oba režima.
U spec fajlu/komandi aplikacije samo treba da budu dostupni moduli `ocr` i `ocr_ui` (isti folder kao
`app.pyw`, PyInstaller ih nalazi preko uvoza). Font: koristi se `%WINDIR%\Fonts\arial.ttf` (postoji na
svakom Windowsu), ne pakuje se ništa.

## Komandna linija

```
py konverter\ocr.py --jezici                                   # instalirani OCR jezici
py konverter\ocr.py sken.pdf                                   # → „sken (OCR).pdf“, pretraživ (nevidljiv sloj)
py konverter\ocr.py --vidljiv --jezik sr-Latn-RS sken.pdf izlaz.pdf
```

Ako se kasnije doda cilj „PDF → pretraživ PDF“ u aplikaciji: `ocr.ocr_pdf(src, dst, lang, progress,
mode=ocr.MODE_SEARCHABLE)`.

## Novi tekstovi za prevod (`t()`)

| Srpski (ključ) | Predlog za engleski |
|---|---|
| `Windows OCR nije dostupan na ovom računaru, pa skenirani PDF ne može da se pretvori u tekst.` | `Windows OCR is not available on this computer, so a scanned PDF cannot be turned into text.` |
| `OCR jezik „{lang}“ nije instaliran u Windowsu. Dodaj ga u Settings → Time & language → Language (opcija „Optical character recognition“).` | `The OCR language "{lang}" is not installed in Windows. Add it in Settings → Time & language → Language ("Optical character recognition" option).` |
| `U Windowsu nije instaliran nijedan OCR jezik. Dodaj jezik u Settings → Time & language → Language (opcija „Optical character recognition“).` | `No OCR language is installed in Windows. Add one in Settings → Time & language → Language ("Optical character recognition" option).` |
| `Windows OCR nije uspeo da prepozna stranu.` | `Windows OCR could not recognize the page.` |
| `PDF je zaštićen lozinkom.` | `The PDF is password protected.` |
| `Ne mogu da otvorim PDF: {err}` | `Cannot open the PDF: {err}` |
| `Prepoznajem tekst (OCR): strana {n} od {total}…` | `Recognizing text (OCR): page {n} of {total}…` |
| `Skenirani PDF:` | `Scanned PDF:` |
| `Windows OCR nije dostupan, pa se skenirane strane ne pretvaraju u tekst.` | `Windows OCR is not available, so scanned pages are not turned into text.` |
| `Prepoznaj tekst (OCR)` | `Recognize text (OCR)` |
| `Ostavi kao sliku` | `Keep as image` |
| `Jezik:` | `Language:` |
| `Jezik sistema` | `System language` |

## OCR jezici na ovom računaru

`de-DE`, `en-US`, **`sr-Latn-RS` (srpski latinica) — postoji**. **Srpska ćirilica (`sr-Cyrl`) nije
instalirana** (jezički paketi nisu dirani). Ćirilični sken bi sa latiničnim modelom dao besmislen tekst;
korisnik može da doda ćirilicu u Windows podešavanjima pa da je izabere u padajućem meniju „Jezik“.

## Kako testirati u gotovoj aplikaciji

1. Napravi sken: `py -I -X utf8 -c "import sys; sys.path.insert(0, r'konverter\tests'); import test_ocr as T; from pathlib import Path; T.make_scan(Path(r'C:\Temp\sken.pdf'))"`
   (ili bilo koji pravi skenirani PDF).
2. U aplikaciji: „PDF pretvori u: Word“, red „Skenirani PDF: Prepoznaj tekst (OCR)“, jezik „Jezik sistema“
   ili „Srpski (Srbija)“ → Konvertuj. U redu se vidi „Prepoznajem tekst (OCR): strana 1 od 1…“, rezultat
   je .docx sa tekstom i tabelom. Ponoviti za Excel i PowerPoint (oba režima slajdova).
3. „Ostavi kao sliku“ → Excel daje staru grešku „PDF ne sadrži tekst…“, PowerPoint izmenjivo samo sliku.
4. „Otkaži“ tokom OCR-a dugog skena prekida posle tekuće strane.
5. Automatski: `"Konverter fajlova.exe" --samotest log.txt docx C:\Temp\sken.pdf` (i `xlsx`, `pptx`) →
   u logu `done`; otvoriti rezultat i proveriti tekst.

## Ograničenja (iskreno)

* Kvalitet zavisi od skena: na 200–300 dpi sa blagim šumom i iskošenjem prepoznavanje je ~100 %, na
  150 dpi sa jakim šumom ~94 %, na **100 dpi i mutno ~50 %**. Rukopis se ne prepoznaje.
* Tabela postaje prava tabela samo ako na skenu ima **linije**; tabela bez linija ostaje tekst u
  kolonama (Word: pasusi, Excel: kolone po razmacima).
* Excel: na strani na kojoj pdfplumber nađe tabelu, `pdf_to_excel` uzima samo tabelu, a tekst oko nje
  (naslov, napomena) ne ide u list — to je postojeće ponašanje konvertera, važi i za PDF koji nije sken.
* Font je uvek Arial, bez podebljanja/kurziva (OCR ih ne javlja); boja slova se procenjuje sa skena.
* Na skenu sa jakim šumom/fotografijom preko cele strane slika ostaje u pozadini; tada Word može da
  pravi okvire za tekst umesto pasusa.
* Brzina: ~1–2,5 s po strani (300 dpi), list postrance ~+0,3 s (proba 4 smera).
* PDF sa pokvarenim fontovima (tekst postoji ali je besmislen) ne ide na OCR.
* Brojevi koje OCR pogreši („38,20“ → „3820“) ostaju pogrešni; neprepoznati delovi ostaju kao mala slika
  na svom mestu, pa se vide.
* `pdf_pptx.py` je tokom rada drugih agenata povremeno bio u međustanju (greške `_find_charts`,
  `_merge_fill_stroke`); završni test je prošao sa trenutnom verzijom.
