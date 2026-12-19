# 08 — Slike ↔ PDF

Novi modul `konverter/images.py` (bez Office-a, samo Pillow + PyMuPDF):

| Funkcija | Šta radi |
|---|---|
| `images_to_pdf(files, dst, page="prilagodi"\|"A4"\|"Letter", orientation="auto"\|"portrait"\|"landscape", margin_mm=0, one_file=True, progress=None) -> list[Path]` | `one_file=True`: sve slike redom u jedan PDF `dst` (tačna putanja, prepisuje se). `one_file=False`: `dst` je fascikla, svaka slika → `<ime>.pdf` (postojeći se ne prepisuju: `ime (1).pdf`). |
| `pdf_to_images(src, out_dir, fmt="png"\|"jpg", dpi=150, pages=None, progress=None) -> list[Path]` | Strane → `<ime>_str-001.png` … (`pages` = brojevi od 1, `None` = sve). Postojeći fajlovi se ne prepisuju. Pri grešci briše ono što je već napravio. |
| `merged_pdf_path(files, folder) -> Path` | Ime spojenog PDF-a: `<prva> (spojeno N slika).pdf` (jedna slika: `<ime>.pdf`), jedinstveno. |
| `parse_pages("1-3, 5", n) -> [1,2,3,5] \| None` | Za eventualno polje „Strane“ u UI-ju. |
| `heif_available()`, `is_image(path)` | |
| Konstante | `IMAGE_EXT`, `IMAGE="img"` (vrsta izvora), `IMAGES="images"` (cilj za PDF), `PAGE_FIT/PAGE_A4/PAGE_LETTER`, `ORIENT_*`, `FMT_PNG/FMT_JPG` |

Ponašanje:
- Formati: JPG/JPEG/JFIF, PNG, BMP, GIF (samo prvi kadar), TIFF (sve strane), WebP, HEIC/HEIF (preko `pillow-heif`).
- JPEG (RGB/sivi) ulazi u PDF **bajt-za-bajt** (DCTDecode), EXIF rotacija 3/6/8 se radi rotacijom u PDF-u, bez ponovnog kodiranja. Ogledalne orijentacije (2/4/5/7), CMYK JPEG, WebP i HEIC se kodiraju kao JPEG q90; PNG/BMP/GIF/TIFF ostaju bez gubitaka (Flate). Providnost → belo. 16-bitne slike → 8-bitno sivo.
- `prilagodi`: strana = veličina slike po njenom DPI-ju (bez DPI-ja: 96), najviše 200 inča. A4/Letter: slika centrirana, smanjena da stane u margine, **ne uvećava se**; `auto` okreće stranu položeno za široke slike.
- `pdf_to_images`: PyMuPDF, bela pozadina, DPI upisan u sliku; strana koja bi imala > 80 MP se renderuje u manjoj rezoluciji (zaštita memorije).
- Sve greške su `converter.ConversionError` sa porukom kroz `t()`. Radi i sa putanjama dužim od 260 znakova.
- HEIC bez `pillow-heif`: `ConversionError("HEIC/HEIF slike ne mogu da se otvore jer nedostaje dodatak pillow-heif.")`.

## Nova zavisnost

`pillow-heif` 1.8.1 — ima `win_arm64` wheel (cp313), instaliran je (`py -m pip install pillow-heif`), Pillow nije diran (12.3.0). U `requirements.txt` dodati:

```
Pillow
# HEIC/HEIF slike sa telefona; ima win_arm64 wheel
pillow-heif
```

## converter.py

Redosled uvoza je bitan (images.py uvozi `ConversionError` iz converter-a, a konstante su u images.py definisane pre tog uvoza — oba redosleda uvoza su provereni). Odmah **posle** `class ConversionError`:

```python
class ConversionError(Exception):
    pass


from images import IMAGE, IMAGE_EXT, IMAGES  # noqa: E402  (posle ConversionError: images ga uvozi)
SUPPORTED_EXT = SUPPORTED_EXT | IMAGE_EXT
TARGET_LABELS.update({IMAGE: "Slika", IMAGES: "Slike"})
```

`kind_of` — pre `return None`:

```python
    if ext in IMAGE_EXT:
        return IMAGE
```

`target_for` ne treba menjati (slika ide u PDF, PDF u izabrani cilj, pa i `IMAGES`).

`convert()` — novi argument i nova provera (stara `if kind == target or (kind != PDF and target != PDF)` zamenjuje se):

```python
def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, image_opts: dict | None = None) -> Path:
    src = Path(src).resolve()
    if not src.exists():
        raise ConversionError("Fajl ne postoji.")
    kind = kind_of(src)
    if kind is None:
        raise ConversionError(f"Format {src.suffix} nije podržan.")
    if not ((kind == PDF and target in (WORD, PPT, EXCEL, IMAGES)) or (kind != PDF and target == PDF)):
        raise ConversionError(f"Konverzija {TARGET_LABELS[kind]} → {TARGET_LABELS[target]} nije podržana.")

    folder = Path(out_dir).resolve() if out_dir else src.parent
    folder.mkdir(parents=True, exist_ok=True)
    if kind == IMAGE or target == IMAGES:
        return _convert_images(src, target, folder, progress, image_opts or {})
    dst = unique_path(folder / f"{src.stem}.{target}")
    ...  # ostatak bez izmena
```

Nove funkcije (npr. iznad `_long`):

```python
def _convert_images(src: Path, target: str, folder: Path, progress, opts: dict) -> Path:
    """Slika → PDF ili PDF → slike. Za PDF → slike vraća prvu sliku (ostale su pored nje)."""
    import images

    if target == IMAGES:
        made = images.pdf_to_images(src, folder, fmt=opts.get("fmt", images.FMT_PNG), dpi=opts.get("dpi", 150),
                                    pages=opts.get("pages"), progress=progress)
        return made[0]
    return images.images_to_pdf([src], images.merged_pdf_path([src], folder), progress=progress,
                                **_pdf_opts(opts))[0]


def merge_images(files, out_dir: str | Path | None = None, progress=None, image_opts: dict | None = None) -> Path:
    """Više slika u jedan PDF (opcija „Spoji u jedan PDF“)."""
    import images

    files = [Path(f).resolve() for f in files]
    folder = Path(out_dir).resolve() if out_dir else files[0].parent
    folder.mkdir(parents=True, exist_ok=True)
    return images.images_to_pdf(files, images.merged_pdf_path(files, folder), progress=progress,
                                **_pdf_opts(image_opts or {}))[0]


def _pdf_opts(opts: dict) -> dict:
    return {k: opts[k] for k in ("page", "orientation", "margin_mm") if k in opts}
```

Napomena: pri grešci `images_to_pdf` ne ostavlja nedovršen PDF, a `pdf_to_images` briše već napravljene slike, pa `_cleanup` nije potreban.

## app.pyw

Na vrhu: `import images as im  # noqa: E402` i `from i18n import t` (ako već nije).

### Podešavanja (prefiks `slike_`)

**Pažnja:** `pdf_target` sada može biti `"images"`. Trenutno instalirana (starija) verzija bi sa tom vrednošću u
`podesavanja.json` pala u `_update_hint` (KeyError), a `--samotest` upisuje cilj u pravi `podesavanja.json`.
U `__init__` posle čitanja podešavanja dodati zaštitu:

```python
        if self.pdf_target not in (cv.WORD, cv.PPT, cv.EXCEL, cv.IMAGES):
            self.pdf_target = cv.WORD
```

U `__init__` posle `self.ppt_mode`:

```python
        self.img_fmt = s.get("slike_fmt", im.FMT_PNG)          # PDF → slike: png | jpg
        self.img_dpi = int(s.get("slike_dpi", 150))            # 96 | 150 | 300
        self.img_page = s.get("slike_page", im.PAGE_FIT)       # slike → PDF: prilagodi | A4 | Letter
        self.img_merge = tk.BooleanVar(value=s.get("slike_merge", True))
```

`_save`:

```python
        save_settings({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                       "out_mode": self.out_mode.get(), "out_dir": self.out_dir,
                       "slike_fmt": self.img_fmt, "slike_dpi": self.img_dpi,
                       "slike_page": self.img_page, "slike_merge": self.img_merge.get()})
```

### Cilj „Slike“ i njegove opcije (u `_build`)

```python
        self.segment = Segmented(opts, [(cv.WORD, "Word"), (cv.PPT, "PowerPoint"), (cv.EXCEL, "Excel"),
                                        (cv.IMAGES, t("Slike"))],
                                 self.pdf_target, self._on_target_change)
        ...
        # Samo za cilj „Slike“: format i rezolucija
        self.img_box = tk.Frame(opts, bg=C["bg"])
        tk.Label(self.img_box, text=t("Format:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left", padx=(px(22), 0))
        Segmented(self.img_box, [(im.FMT_PNG, "PNG"), (im.FMT_JPG, "JPG")], self.img_fmt,
                  lambda v: self._on_img_opt("img_fmt", v)).pack(side="left", padx=(px(10), 0))
        Segmented(self.img_box, [("96", "96 dpi"), ("150", "150 dpi"), ("300", "300 dpi")], str(self.img_dpi),
                  lambda v: self._on_img_opt("img_dpi", int(v))).pack(side="left", padx=(px(10), 0))

        # Red za slike → PDF; vidi se samo kad u listi ima slika (pakuje se u _refresh_buttons)
        self.img_row = tk.Frame(wrap, bg=C["bg"])
        tk.Label(self.img_row, text=t("Slike u PDF:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
                 fg=C["text"]).pack(side="left")
        Segmented(self.img_row, [(im.PAGE_FIT, t("Veličina slike")), (im.PAGE_A4, "A4"), (im.PAGE_LETTER, "Letter")],
                  self.img_page, lambda v: self._on_img_opt("img_page", v)).pack(side="left", padx=(px(10), 0))
        tk.Checkbutton(self.img_row, text=t("Spoji u jedan PDF"), variable=self.img_merge,
                       command=lambda: self._on_img_opt(None, None), font=(ui.FONT, 10), bg=C["bg"], fg=C["text"],
                       activebackground=C["bg"], selectcolor=C["card"], cursor="hand2").pack(side="left", padx=(px(16), 0))
```

`self.img_row` se pakuje **pre** `self.hint` (pa `self.hint` mora već postojati — kreirati `img_row` posle `self.hint`, a pakovati sa `before=self.hint`).

Nove metode:

```python
    def _on_img_opt(self, attr, value):
        if attr:
            setattr(self, attr, value)
        for it in self.items:  # gotove slike/PDF → slike mogu ponovo sa novim opcijama
            if (cv.kind_of(it.path) == cv.IMAGE or it.target == cv.IMAGES) and it.status in ("done", "error", "cancelled"):
                it.status, it.result, it.message = "waiting", None, ""
                self._update_row(it)
        self._save()
        self._refresh_buttons()

    def _image_opts(self) -> dict:
        return {"fmt": self.img_fmt, "dpi": self.img_dpi, "page": self.img_page}
```

`_update_hint` — dodati u `hints` i prikaz `img_box`:

```python
        hints[cv.IMAGES] = t("Svaka strana PDF-a postaje posebna slika (ime_str-001.png …) u izabranoj rezoluciji.")
        if self.pdf_target == cv.IMAGES:
            self.img_box.pack(side="left")
        else:
            self.img_box.pack_forget()
        self.hint.configure(text=hints[self.pdf_target] + t("   Word, PowerPoint, Excel i slike uvek idu u PDF."))
```

`_refresh_buttons` — na kraj:

```python
        if any(cv.kind_of(i.path) == cv.IMAGE for i in self.items):
            if not self.img_row.winfo_ismapped():
                self.img_row.pack(fill="x", pady=(px(8), 0), before=self.hint)
        else:
            self.img_row.pack_forget()
```

`_pick_files` filetypes — dodati
`(t("Slike"), "*.jpg *.jpeg *.png *.bmp *.gif *.tif *.tiff *.webp *.heic *.heif")`.
`_draw_drop` podnaslov: `t("PDF · Word · PowerPoint · Excel · slike  (može i cela fascikla)")`.

`_row` — labela vrste već radi preko `TARGET_LABELS` (Slika / Slike); za prikaz kroz prevod: `t(cv.TARGET_LABELS[...])`.

`_on_target_change` radi bez izmena (PDF stavke dobijaju cilj `IMAGES`).

### Pozadinska konverzija

`_start_or_cancel`:

```python
        self.worker = threading.Thread(target=self._work, daemon=True,
                                       args=(todo, out_dir, self.ppt_mode, self._image_opts(), self.img_merge.get()))
```

`_work` — potpis i spajanje slika pre glavne petlje (unutar postojećeg `try:` posle `self.session = session`):

```python
    def _work(self, todo, out_dir, ppt_mode, image_opts, merge):
        ...
        try:
            imgs = [i for i in todo if cv.kind_of(i.path) == cv.IMAGE] if merge else []
            if len(imgs) > 1:  # sve slike → jedan PDF, redom kao u listi
                todo = [i for i in todo if i not in imgs]
                for it in imgs:
                    post(("start", it, 1, 1))
                try:
                    dst = cv.merge_images([i.path for i in imgs], out_dir, image_opts=image_opts,
                                          progress=lambda d, total: post(("page", imgs[0], d, total)))
                    for it in imgs:
                        post(("done", it, dst))
                except Exception as e:
                    for it in imgs:
                        post(("error", it, str(e) or e.__class__.__name__))
            for n, it in enumerate(todo, start=1):
                ...
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode, image_opts=image_opts,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)))
```

Traka napretka ostaje tačna (`maximum=len(todo)` se računa pre deljenja, a svaka slika dobija svoj „done“).
Opciono u `_poll` za „page“ kod slika: `t("Slika {d} od {n}…")` umesto „Strana …“.

Kod PDF → slike `it.result` je prva slika (`ime_str-001.png`); „Otvori fasciklu“ je selektuje, a ostale su pored nje.

### Samotest (CLI)

`--samotest <log> images fajl.pdf` već radi (cilj ide u `segment.select`). Za spajanje dodati opcioni prekidač
`--spoji` odmah posle cilja: `--samotest <log> <cilj> [--spoji] fajlovi…`. U `_self_test` na početku:

```python
    if files[:1] == ["--spoji"]:
        app.img_merge.set(True)
        files = files[1:]
    else:
        app.img_merge.set(False)
```

Isečci iz „converter.py“ i „app.pyw“ su probno primenjeni na privremenu kopiju i proverom
`--samotest <log> images --spoji a.jpg b.png p.pdf` dobijeno je: obe slike → „a (spojeno 2 slika).pdf“,
PDF → `p_str-001.png`, `p_str-002.png`, status „Gotovo! Konvertovano: 3.“

## Build (PyInstaller)

`pillow_heif` se uvozi lenjo (u funkciji); PyInstaller ga nalazi, ali za sigurnost dodati
`--hidden-import pillow_heif --hidden-import _pillow_heif`. Binarni deo je u site-packages kao
`_pillow_heif.cp313-win_arm64.pyd` + `libheif-<hash>.dll` (DLL je zavisnost .pyd-a, PyInstaller ga skuplja sam).
Posle build-a proveriti da HEIC radi u zapakovanoj aplikaciji (vidi dole). Zapakovana aplikacija nije pravljena u ovom zadatku.

## Novi tekstovi za prevod (t())

Iz images.py: „HEIC/HEIF slike ne mogu da se otvore jer nedostaje dodatak pillow-heif.“, „Ne mogu da pročitam „{name}“: {err}“,
„Slika „{name}“ je prevelika.“, „„{name}“ nije ispravna slika ili format nije podržan.“, „Nije izabrana nijedna slika.“,
„Margine su prevelike za izabranu veličinu strane.“, „Slika „{name}“ ne može da se ubaci u PDF: {err}“,
„Ne mogu da sačuvam „{name}“: {err}“, „{name} (spojeno {n} slika)“, „Neispravan opseg strana: „{opseg}“.“,
„PDF ima {n} strana, a traženo je „{opseg}“.“, „Ne mogu da otvorim PDF: {err}“, „PDF je zaštićen lozinkom.“,
„PDF nema nijednu stranu.“, „Ne mogu da napravim slike iz PDF-a: {err}“.
Iz isečaka za app.pyw: „Slike“, „Format:“, „Slike u PDF:“, „Veličina slike“, „Spoji u jedan PDF“, hint-ovi gore.

## Test

- Automatski: `py -I -X utf8 konverter\tests\test_slike.py` → „OK“ (probni fajlovi u `%TEMP%\kf_slike`, brišu se).
  Pokriva: JPEG bez ponovnog kodiranja + EXIF 6 i 2, PNG sa providnošću, BMP, animirani GIF (prvi kadar), TIFF sa 3 strane,
  faks TIFF (1-bit), WebP, 16-bit PNG, CMYK JPEG, HEIC, veličinu PDF-a, A4/Letter/margine/orijentaciju, zasebne PDF-ove,
  greške (pokvarena slika, HEIC bez dodatka, prevelike margine), PDF → PNG/JPG (imena, DPI, izbor strana, lozinka,
  ogromna strana), putanje duže od 260 znakova.
- U gotovoj aplikaciji:
  1. Prevuci 3 fotografije sa telefona (JPG + HEIC) i jedan višestrani TIFF, uključi „Spoji u jedan PDF“, Konvertuj →
     jedan `… (spojeno 4 slika).pdf`, sve strane uspravne, veličina PDF-a ≈ zbir slika.
  2. Isključi „Spoji“, izaberi A4 → svaka slika svoj PDF, slika centrirana na A4.
  3. PDF + cilj „Slike“, JPG 300 dpi → `ime_str-001.jpg` … pored PDF-a.
  4. `"%LOCALAPPDATA%\Programs\Konverter fajlova\Konverter fajlova.exe" --samotest C:\Temp\log.txt images C:\Temp\a.pdf`
     i `… --samotest C:\Temp\log.txt docx --spoji C:\Temp\a.jpg C:\Temp\b.heic` → u logu „done“ za sve stavke.

## Raspored na papiru (`probe`, `layout_to_pdf`)

| Funkcija | Šta radi |
|---|---|
| `probe(files) -> list[paper_layout.Source]` | Mere slika bez dekodiranja piksela (Pillow lazy open). Mere su posle EXIF okretanja; TIFF daje jedan `Source` po strani, GIF samo prvi kadar. Fajl koji ne može da se otvori diže `ConversionError` sa imenom. |
| `layout_to_pdf(layout, dst, progress=None, title=None) -> Path` | PDF tačno po `PaperLayout`: jedna strana papira = jedna strana PDF-a (veličina papira u tačkama, 1 mm = 72/25,4 pt), pravougaonik slike je `layout.rect(i)`. Prazne strane na kraju se ne upisuju, prazne u sredini se upisuju. `progress(i, n)` ide po položaju. |

- Slike se čitaju kroz iste `_open_image` i `_frames` (JPEG bajt-za-bajt, EXIF, providnost u belo). Isti izvor (fajl, strana) ubacuje se jednom; kopije i drugačije okrenute iste slike koriste isti objekat (`insert_image(xref=…)`, uz sopstveni `rotate`).
- „Okreni 90°“ je u smeru kazaljke, a `rotate` u PyMuPDF-u ide suprotno: `rotate = (EXIF_rotacija - turned) % 360`. Smer je proveren pikselima za 0/90/180/270.
- `converter.merge_images(..., image_opts={"layout": PaperLayout})` poziva `layout_to_pdf`; `files` određuje samo ime izlaza (`merged_stem`), a `opts`, `ask` i `reserved` rade kao do sada. `_pdf_opts` se ne menja.
