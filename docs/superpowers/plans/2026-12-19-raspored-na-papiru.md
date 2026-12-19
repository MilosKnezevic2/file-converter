# Raspored slika na papiru: plan izvođenja

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Prozor „Rasporedi na papiru“ u kome korisnik:
- zadaje tačnu veličinu svake slike u mm i broj kopija;
- pomera slike mišem po pregledu papira (A4 ili Letter, uspravno ili položeno);
- pravi PDF tačno po tom rasporedu.

**Architecture:**
- `paper_layout.py` je čist model, bez Tk-a: papir, slike, kopije, slaganje, lepljenje, preklapanje, strane.
- `images.py` čita mere slika (`probe`) i pravi PDF iz modela (`layout_to_pdf`). `converter.merge_images` prima model kroz `image_opts["layout"]`.
- `layout_dialog.py` je Tk prozor nad modelom.
- `app.pyw` dodaje dugme i pokreće konverziju sa rasporedom.

**Tech Stack:** Python 3.13, Tkinter, Pillow, PyMuPDF. Testovi su obične skripte: `py -I -X utf8 konverter\tests\<test>.py`.

**Spec:** `docs/superpowers/specs/2026-12-19-raspored-na-papiru-design.md` (obavezno pročitati delove „Pravila“ i „Odluke graditelja“; to su zahtevi ovog plana).

## Global Constraints
- **Papir u mm:** `"A4"` je 210 × 297, `"Letter"` je 215,9 × 279,4. Položeno zamenjuje širinu i visinu.
- **Konstante:**

  | Konstanta | Vrednost |
  |---|---|
  | SAFE_MM (sigurna ivica) | 5,0 |
  | GAP_MM (razmak) | 5,0 |
  | SNAP_MM (lepljenje) | 2,0 |
  | MIN_MM (najmanja mera) | 5,0 |
  | MAX_COPIES (najviše kopija) | 50 |
  | Korak pomeranja | 1 mm; sa Shift 10 mm |

- **Brze mere (uspravno, u mm):** `vizitkarta` 85×55, `pasos` 35×45, `9x13` 90×130, `10x15` 100×150, `13x18` 130×180, `cela` = papir − 2·SAFE_MM. Mera se okreće da prati orijentaciju slike, a slika se uklapa cela uz svoj odnos stranica.
- **Odnos stranica** slike je uvek zaključan. Veličine su realni brojevi; zaokružuje se samo položaj, na 1 mm, i samo pri pomeranju.
- **Okreni 90°** okreće sliku u smeru kazaljke na satu.
- **PDF:** 1 mm = 72/25,4 pt. Pravougaonik slike u PDF-u odgovara modelu sa greškom manjom od 0,1 mm.
- **Podešavanja:**
  - `raspored_papir`: `"A4"` ili `"Letter"`, podrazumevano `"A4"`;
  - `raspored_orijentacija`: `"portrait"` ili `"landscape"`, podrazumevano `"portrait"`;
  - `raspored_mera`: ključ brze mere ili `""`, podrazumevano `""`.
  - Neispravna vrednost znači podrazumevanu.
- **Tekstovi:** svi novi tekstovi idu kroz `t()` ili `tn()`, sa prevodima u `i18n_en.py`, `i18n_es.py` i `i18n_de.py`. `py -I -X utf8 tools/i18n_check.py` mora da prijavi `nalaza: 0`.
- **Postojeće ponašanje se ne menja:** kad se ne koristi „Rasporedi na papiru“, konverzija slika u PDF ostaje ista kao u 1.7.1.
- **Commit:** poruke su na srpskom i završavaju se sa `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. Dodaje se samo po putanjama (`git add -- <putanje>`). Ništa se ne pushuje i verzija se ne podiže.
- **Bez sistemskih promena:** ne dirati podrazumevani štampač, registar, Office procese ni korisnikove fajlove. Ekran se nikad ne snima (ni `ImageGrab`); izgled Tk prozora proverava vlasnik.
- **Poznata greška na `main`:** `test_tema.py` pada i na `main` (pre ovog rada). Ne ispravlja se ovde, samo se navede u izveštaju.

## Review Focus
1. **PDF se razlikuje od pregleda.** Svaki pravougaonik u PDF-u mora odgovarati modelu (< 0,1 mm), na više strana, uz kopije i položen papir. Test: Task 2 `test_layout_pdf_exact`.
2. **EXIF i „Okreni 90°“ zajedno, i TIFF sa više strana.** Slika mora biti u pravom smeru (proverava se pikselima), a svaka strana TIFF-a je zasebna slika. Test: Task 2 `test_layout_pdf_orientation`.
3. **Lista se promeni posle čuvanja rasporeda.** Raspored se odbacuje. „Napravi PDF“ konvertuje samo te slike, a ostale stavke ostaju netaknute. Test: Task 4.
4. **Mnogo kopija (5 slika × 50).** Slaganje prelazi na nove strane bez preklapanja i radi brzo (≤ 0,5 s za 250 položaja). Test: Task 1 `test_pack_many`.
5. **Promena papira posle ručnog pomeranja.** Prvo se pita; „Ne“ ostavlja sve kako je bilo. Test: Task 3.

---

### Task 1: Model rasporeda (`paper_layout.py`)

**Files:**
- Create: `konverter/paper_layout.py`
- Test: `konverter/tests/test_raspored.py`

**Interfaces:**
- Produces:
  ```python
  PAPERS: dict[str, tuple[float, float]]          # "A4", "Letter" -> (w, h) u mm, uspravno
  PORTRAIT, LANDSCAPE = "portrait", "landscape"
  SAFE_MM, GAP_MM, SNAP_MM, MIN_MM, MAX_COPIES
  PRESETS: list[tuple[str, str, tuple[float, float] | None]]  # (ključ, srpski naziv za t(), mm ili None za "cela")
  @dataclass class Source: path: Path; frame: int; px_w: int; px_h: int; dpi: float   # posle EXIF-a
      natural_mm -> tuple[float, float]
  @dataclass class Picture: source: Source; width_mm: float; turned: bool = False; copies: int = 1
      size_mm -> tuple[float, float]        # (w, h) uz okretanje, h iz odnosa stranica
      enlarged -> bool                      # veće od natural_mm (uz okretanje)
  @dataclass class Placement: picture: int; x: float; y: float; page: int   # gornji levi ugao, mm
  class PaperLayout:
      paper: str; orientation: str; pictures: list[Picture]; placements: list[Placement]
      page_count: int; manually_moved: bool
      @classmethod create(sources, paper="A4", orientation=PORTRAIT, preset="") -> PaperLayout
      page_size() -> tuple[float, float]
      rect(i) -> tuple[float, float, float, float]          # x0, y0, x1, y1 položaja i
      set_paper(paper, orientation) -> None                 # menja papir i slaže ponovo
      set_width(pic, mm) / set_height(pic, mm) -> None      # drugo iz odnosa; granice MIN_MM..papir
      apply_preset(pic, key) -> None
      turn(pic) -> None                                     # u smeru kazaljke; gornji levi ugao ostaje, vraća se na papir
      set_copies(pic, n) -> None                            # 1..MAX_COPIES; nove u prvi slobodan prostor, uklanjaju se poslednje dodate
      pack() -> None                                        # police, redom iz liste
      move(i, x, y, snap=True) -> list[tuple[str, float]]   # vraća vodilice ("x"|"y", mm); zaokružuje na 1 mm; ostaje na papiru
      nudge(i, dx, dy) -> None                              # strelice: bez lepljenja
      move_to_page(i, page) -> None
      add_page() -> None
      overlaps() -> set[int]                                # indeksi položaja koji se preklapaju na istoj strani
      used_page_count() -> int                              # bez praznih strana na kraju
      to_dict() / from_dict(d, sources) -> za čuvanje u memoriji aplikacije
  def settings_defaults(s: dict) -> tuple[str, str, str]   # (papir, orijentacija, mera), neispravno -> podrazumevano
  ```

- [ ] **Step 1: Napisati testove koji padaju** (`test_raspored.py`, obična skripta sa `main()`):
  - `test_paper_sizes`: A4 uspravno je (210, 297), a A4 položeno (297, 210). Letter je (215.9, 279.4).
  - `test_size_locked_aspect`: izvor 400×200 px na 100 dpi daje `natural_mm` (101.6, 50.8). `set_width(0, 85)` daje visinu 42.5. `set_height(0, 20)` daje širinu 40. Širina 2 se diže na MIN_MM, a 400 se spušta na meru papira.
  - `test_presets`:
    - Uspravna slika 3:4 uz `vizitkarta`: mera se okreće u 55×85 i slika staje cela, (55, 73.33).
    - Položena 3:2 uz `10x15`: 150×100, slika je (150, 100).
    - `cela` na A4 uspravno: slika staje u 200×287.
  - `test_enlarged`: slika 100×100 px na 96 dpi (26.46 mm) uz širinu 85 daje `enlarged` True; uz širinu 20 daje False.
  - `test_turn`:
    - Posle `turn` je `size_mm` zamenjen, gornji levi ugao isti.
    - Slika uz desnu ivicu posle okretanja i dalje je cela na papiru.
  - `test_pack`, A4 uspravno, 3 slike od po 85×55:
    - položaji su (5, 5), (95, 5), (5, 65);
    - slika šira od sigurne površine se smanji na „cela“ i ide na svoju stranu;
    - slika koja ne stane prelazi na stranu 1.
  - `test_pack_many`: 5 slika × 50 kopija od 85×55. Nema preklapanja, nijedna slika nije van papira, `page_count` je ≥ 25, a sve traje ≤ 0,5 s.
  - `test_copies`:
    - `set_copies(0, 3)` daje 3 položaja te slike. Nove kopije idu u prvi slobodan prostor i ne preklapaju ručno pomerenu sliku.
    - `set_copies(0, 1)` uklanja poslednje dve dodate. Vrednosti 0 i 99 se ograničavaju na 1 i 50.
  - `test_move_snap_clamp`:
    - `move` na x = 3.4 daje 3, bez lepljenja ako ništa nije blizu.
    - Na 1.2 mm od ivice druge slike lepi se tačno uz nju, a vraća se vodilica ("x", ta ivica).
    - Lepi se i na razmak GAP_MM i na sredinu papira.
    - `snap=False` ne lepi.
    - Izlazak s papira se ograničava.
  - `test_overlaps`: dve slike koje se seku daju oba indeksa. Slike koje se samo dodiruju ivicom ne daju ništa. Slike na različitim stranama ne daju ništa.
  - `test_pages`: `add_page` povećava `page_count`. `used_page_count` ne broji prazne strane na kraju, ali broji praznu stranu u sredini.
  - `test_set_paper_repacks`: posle `move` je `manually_moved` True. `set_paper("Letter", LANDSCAPE)` ponovo slaže i vraća `manually_moved` na False.
  - `test_settings_defaults`: `{}` daje ("A4", "portrait", ""), a `{"raspored_papir": "A3", "raspored_mera": "x"}` daje isto.
  - `test_round_trip`: `from_dict(to_dict())` daje iste položaje i veličine.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_raspored.py`
  Expected: `ModuleNotFoundError: paper_layout`.

- [ ] **Step 3: Implementirati `paper_layout.py`** po interfejsu i pravilima iz spec-a.
  - Lepljenje: kandidati za svaku osu su ivice drugih slika na istoj strani, te ivice ± GAP_MM, sigurna ivica i sredina papira. Bira se najbliži kandidat unutar SNAP_MM, posebno za x i za y.

- [ ] **Step 4: Pokrenuti testove i proveriti da prolaze.**
  Run: `py -I -X utf8 konverter\tests\test_raspored.py`
  Expected: `OK`.

- [ ] **Step 5: Commit.**
  ```
  git add -- konverter/paper_layout.py konverter/tests/test_raspored.py
  git commit -m "Raspored na papiru: model (veličine u mm, kopije, slaganje, lepljenje, strane)"
  ```

### Task 2: PDF iz rasporeda (`images.probe`, `images.layout_to_pdf`, `converter.merge_images`)

**Files:**
- Modify: `konverter/images.py`, `konverter/converter.py`, `konverter/integration/08-slike.md`
- Test: `konverter/tests/test_slike.py`

**Interfaces:**
- Consumes: `paper_layout.Source`, `PaperLayout` (`page_size`, `rect`, `placements`, `pictures`, `used_page_count`) iz Taska 1.
- Produces:
  - `images.probe(files) -> list[paper_layout.Source]`
    - Čita samo zaglavlja (Pillow lazy open), bez dekodiranja piksela.
    - Mere su posle EXIF okretanja; TIFF daje jedan `Source` po strani, a GIF samo prvi kadar.
    - Za fajl koji ne može da se otvori diže `ConversionError` sa imenom fajla, isto kao `images_to_pdf`.
  - `images.layout_to_pdf(layout, dst, progress=None, title=None) -> Path`
  - `converter.merge_images(..., image_opts={"layout": PaperLayout})`: kad postoji `layout`, poziva se `layout_to_pdf`.
    - Imenovanje, `opts`, `ask` i `reserved` su isti kao danas.
    - `files` određuje samo ime izlaza.

- [ ] **Step 1: Napisati testove koji padaju** (u `test_slike.py`, pozvati ih iz `main()`):
  - `test_probe`:
    - `rot6` daje 200×400 px na 72 dpi (posle EXIF-a).
    - `tif` daje 3 izvora sa `frame` 0, 1 i 2.
    - Pokvaren fajl daje `ConversionError` sa imenom.
  - `test_layout_pdf_exact`:
    - Raspored A4 položeno: `foto` ×3 kopije (85 mm), `bmp` na strani 1, i jedna kopija ručno pomerena na (120, 40).
    - PDF ima 2 strane veličine 841.89×595.28 pt.
    - Svaki pravougaonik iz `page.get_image_info()` odgovara modelu (< 0,1 mm).
    - `foto` je u PDF-u samo jednom (isti xref za sve 3 kopije), a JPEG nije ponovo kodiran (`xref_stream_raw` isti kao fajl).
  - `test_layout_pdf_orientation`:
    - `rot6` bez okretanja: crveno gore.
    - `rot6` uz `turn`: crveno desno (u smeru kazaljke).
    - Okrenuta obična položena PNG slika: levi deo slike ide gore.
    - TIFF stranica 2 je plava.
    - Prazna strana na kraju se ne upisuje, a prazna strana u sredini se upisuje.
  - `test_merge_with_layout`: `converter.merge_images([foto, bmp], d, image_opts={"layout": L})` daje ime „foto (spojeno 2 slike).pdf“, a raspored je kao u `L`. Bez `layout` izlaz je isti kao ranije: postojeći testovi ostaju zeleni.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_slike.py`
  Expected: `AttributeError` za `probe`.

- [ ] **Step 3: Implementirati.**
  - Slike se ubacuju preko postojećih `_open_image` i `_frames` (isti JPEG prolaz, EXIF i beli providni delovi).
  - Isti izvor (putanja i frame) se ubacuje jednom; za ostale kopije koristi se `insert_image(..., xref=…)`.
  - Okretanje: PyMuPDF `rotate` je suprotno od kazaljke, pa okretanje u smeru kazaljke daje `rotate=(rot + 270) % 360`. Smer potvrditi pikselima.
  - Napredak `progress(i, n)` ide po položaju.
  - `_pdf_opts` u converter-u se ne menja; `layout` se čita odvojeno.

- [ ] **Step 4: Pokrenuti testove i proveriti da prolaze.**
  Run: `py -I -X utf8 konverter\tests\test_slike.py` i `py -I -X utf8 konverter\tests\test_raspored.py`
  Expected: oba `OK`.

- [ ] **Step 5: Commit.**
  ```
  git add -- konverter/images.py konverter/converter.py konverter/integration/08-slike.md konverter/tests/test_slike.py
  git commit -m "Raspored na papiru: PDF tačno po rasporedu (probe, layout_to_pdf, merge_images)"
  ```

### Task 3: Prozor „Rasporedi na papiru“ (`layout_dialog.py`)

**Files:**
- Create: `konverter/layout_dialog.py`
- Modify: `konverter/i18n_en.py`, `konverter/i18n_es.py`, `konverter/i18n_de.py`
- Test: `konverter/tests/test_raspored_prozor.py`

**Interfaces:**
- Consumes: ceo `paper_layout` iz Taska 1 i `images._open_image` za sličice iz Taska 2.
- Produces:
  ```python
  def arrange(parent: tk.Misc, sources: list[Source], saved: PaperLayout | None = None,
              settings: dict | None = None) -> PaperLayout | None   # modalno; None = Otkaži
  class LayoutDialog:   # za testove; arrange() ga pravi i čeka
      def __init__(self, parent, sources, saved=None, settings=None)
      layout: PaperLayout; result: PaperLayout | None
      canvas: tk.Canvas; page: int; selected: int | None
      def to_canvas(x_mm, y_mm) -> tuple[float, float]; def to_mm(cx, cy) -> tuple[float, float]
      def ok() / cancel()
  ```
  - Pri „Napravi PDF“ prozor čuva `raspored_papir`, `raspored_orijentacija` i `raspored_mera` kroz `ui_common.save_settings`/`load_settings` (postojeći način).

- [ ] **Step 1: Napisati testove koji padaju** (`test_raspored_prozor.py`):
  - Tk koren je skriven (`withdraw`), kao u `test_integracija.py`. Prozor se pravi direktno (`LayoutDialog`), bez `wait_window`. Slike su napravljene u TEMP-u.
  - `test_opens_and_shows`: 2 slike daju 2 reda u listi i 2 pravougaonika na platnu. Natpis ispod pregleda sadrži „A4“ i „1“. Stalna napomena o štampi na 100 % je prikazana.
  - `test_drag_moves_and_snaps`:
    - `event_generate` na platnu: `<ButtonPress-1>` u sredini slike 0, `<B1-Motion>` za +20 mm (preko `to_canvas`), pa `<ButtonRelease-1>`. Položaj slike 0 se pomerio za 20 ± 1 mm.
    - Prevlačenje do 1 mm od slike 1 lepi uz nju.
    - Sa Alt (`state` maska) ne lepi.
  - `test_keyboard`: sa izabranom slikom `<Right>` pomera +1 mm, a `<Shift-Right>` +10 mm. `<Delete>` smanjuje kopije, ali poslednja ostaje.
  - `test_size_fields_and_preset`: upis 85 u polje širine (pa `<Return>`) daje visinu iz odnosa stranica. Izbor „Vizitkarta“ menja meru. Napomena „uvećano“ se vidi za malu sliku.
  - `test_copies_and_pages`: 50 kopija napravi više strana, a ◀ ▶ menjaju `page`. „+“ dodaje stranu. Preklapanje daje crven okvir i natpis „Slike se preklapaju“.
  - `test_paper_change_asks`:
    - Posle ručnog pomeranja promena na „Položeno“ pita (pitanje se preko kuke za testove zameni odgovorom).
    - „Ne“ ostavlja papir i položaje.
    - „Da“ prebacuje na položeno i ponovo slaže.
  - `test_ok_cancel`: `ok()` daje `result`, raspored i upisana tri podešavanja. `cancel()` daje `result` None i ništa ne upisuje.
  - `test_all_languages`: na sva 4 jezika (`i18n.set_language`) prozor se otvara bez izuzetka, a nijedan natpis nije prazan.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_raspored_prozor.py`
  Expected: `ModuleNotFoundError: layout_dialog`.

- [ ] **Step 3: Implementirati prozor** po spec-u („Pregled“, „Pomeranje“, „Izbor i lista“, „Strane“, „Pristupačnost“).
  - Stil: `ui_common` (boje `C`, `FONT`, `px`, `Button`, `Segmented`).
  - Sličice: nit u pozadini pravi PIL sličice, a glavna nit ih preuzima kroz `after` i od njih pravi `ImageTk`.
  - Pitanja kroz `messagebox`, sa kukom za testove (`self._ask = messagebox.askyesno`).
  - Platno se ponovo crta pri promeni veličine prozora.

- [ ] **Step 4: Pokrenuti testove i proveriti da prolaze.**
  Run: `py -I -X utf8 konverter\tests\test_raspored_prozor.py`, `py -I -X utf8 konverter\tests\test_raspored.py`, `py -I -X utf8 tools\i18n_check.py`
  Expected: oba testa `OK`, i18n `nalaza: 0`.

- [ ] **Step 5: Commit.**
  ```
  git add -- konverter/layout_dialog.py konverter/i18n_en.py konverter/i18n_es.py konverter/i18n_de.py konverter/tests/test_raspored_prozor.py
  git commit -m "Raspored na papiru: prozor sa pregledom, pomeranjem mišem i listom slika"
  ```

### Task 4: Dugme u glavnom prozoru i konverzija sa rasporedom (`app.pyw`)

**Files:**
- Modify: `konverter/app.pyw`, `konverter/i18n_en.py`, `konverter/i18n_es.py`, `konverter/i18n_de.py`
- Test: `konverter/tests/test_integracija.py`

**Interfaces:**
- Consumes:
  - `layout_dialog.arrange` iz Taska 3;
  - `images.probe` iz Taska 2;
  - `image_opts["layout"]` u `converter.merge_images` iz Taska 2.
- Produces:
  - `App.img_arrange_btn`;
  - `App.img_layout: tuple[tuple[str, ...], PaperLayout] | None` (ključ su putanje slika redom);
  - `App._arrange_images()`;
  - `App._start(todo, settings=None, layout=None)`.

- [ ] **Step 1: Napisati testove koji padaju** (u `test_integracija.py`, posle postojeće provere `img_row`). U testu se `layout_dialog.arrange` zameni funkcijom koja vraća raspored napravljen kroz `paper_layout`.
  - `app.img_arrange_btn` se vidi kad su u listi slike za PDF.
  - Uz a.pdf i s1.png u listi: `_arrange_images()` pokreće konverziju samo za s1.png (status a.pdf se ne menja). Rezultat je PDF sa rasporedom iz zamene: strana je A4 položeno ako je tako izabrano.
  - Isto radi uz isključeno „Spoji u jedan PDF“ i za jednu sliku sa 3 kopije (3 slike na strani).
  - Posle dodavanja s2.png `app.img_layout` je None. Ponovno otvaranje za isti skup prosleđuje zapamćeni raspored kao `saved`.
  - Obično „Konvertuj“ ne koristi `img_layout`: PDF ima stranu veličine slike, kao u 1.7.1.
  - Dok konverzija radi, `img_arrange_btn` je isključen.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_integracija.py`
  Expected: `AttributeError: img_arrange_btn`.

- [ ] **Step 3: Implementirati.**
  - Dugme `t("Rasporedi na papiru…")` je u `img_row`, posle polja „Spoji u jedan PDF“.
  - `_arrange_images`:
    - skupi slike iz liste koje idu u PDF (bez `watch_target`), redom;
    - `images.probe`; greška se prikazuje kao i druge greške u prozoru;
    - `arrange`;
    - čuvanje u `img_layout`;
    - `_start(those_items, layout=...)`.
  - U `_run_batch` se spajanje radi i kad je `len(imgs) == 1`, ali samo ako postoji `layout`. `image_opts` tada nosi `"layout"`, a spajanje je uključeno bez obzira na `slike_merge`.
  - `img_layout` se briše u `_add_paths`, pri uklanjanju stavki i pri „Očisti listu“.
  - Dugme se isključuje u `_refresh_buttons` dok traje konverzija.

- [ ] **Step 4: Pokrenuti testove i proveriti da prolaze.**
  Run: `py -I -X utf8 konverter\tests\test_integracija.py`, `test_slike.py`, `test_raspored.py`, `test_raspored_prozor.py`, `test_jezik.py`, `test_ispravke.py`, `test_meni.py`, `tools\i18n_check.py`
  Expected: svi `OK`, i18n `nalaza: 0`.

- [ ] **Step 5: Commit.**
  ```
  git add -- konverter/app.pyw konverter/i18n_en.py konverter/i18n_es.py konverter/i18n_de.py konverter/tests/test_integracija.py
  git commit -m "Raspored na papiru: dugme u redu „Slike u PDF“ i konverzija tačno po rasporedu"
  ```
