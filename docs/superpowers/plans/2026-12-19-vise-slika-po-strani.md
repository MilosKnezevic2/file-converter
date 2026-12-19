# Više slika po strani PDF-a — plan izvođenja

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Kad slike postaju jedan PDF na A4 ili Letter, korisnik bira koliko slika ide na jednu stranu: 1, 2, 3, 4, 6 ili 9.

**Architecture:**
- Raspored polja na strani računa `images.py`, a `images_to_pdf` dobija parametar `per_page`.
- `converter.merge_images` prosleđuje `per_page` iz `image_opts`.
- Tk prozor (`app.pyw`) čuva izbor u podešavanju `slike_po_strani` i prikazuje ga u redu „Slike u PDF“.
- Posle toga se `main` spaja u `redizajn-qt` i ista kontrola se dodaje u Qt panel.

**Tech Stack:** Python 3.13, PyMuPDF, Pillow, Tkinter (main) i PySide6 (redizajn-qt). Testovi su obične skripte: `py -I -X utf8 konverter\tests\<test>.py`.

**Spec:** `docs/superpowers/specs/2026-12-19-vise-slika-po-strani-design.md`

## Global Constraints
- Dozvoljene vrednosti su `PER_PAGE_CHOICES = (1, 2, 3, 4, 6, 9)`. Svaka druga vrednost (None, string, 5, 0) znači 1.
- Mreže (kolone × redovi) na **uspravnoj** strani:

  | Slika po strani | Kolone × redovi |
  |---|---|
  | 2 | 1×2 |
  | 3 | 1×3 |
  | 4 | 2×2 |
  | 6 | 2×3 |
  | 9 | 3×3 |

- Kod `per_page > 1`: spoljna ivica je 10 mm, razmak između polja 5 mm. Parametri `margin_mm` i `orientation` se ne primenjuju.
- `per_page == 1` mora dati potpuno isti raspored kao 1.7.1: ista veličina strane i isti pravougaonik slike.
- `per_page` važi samo uz `page` ∈ {A4, Letter} i `one_file=True`. Uz `PAGE_FIT` ili `one_file=False` se ignoriše.
- Slika se nikad ne seče, ne razvlači i ne uvećava iznad prirodne veličine. Centrira se u svom polju.
- Slika se okreće za dodatnih 90° kad tako ispadne veća (strogo veća površina), na prethodno EXIF okretanje.
- Ključ podešavanja je `slike_po_strani` (int, podrazumevano 1), a ključ u `image_opts` je `"per_page"`.
- Novi tekst „Po strani:“ ide kroz `t()`, sa prevodima u `i18n_en.py`, `i18n_es.py` i `i18n_de.py` („Per page:“, „Por página:“, „Pro Seite:“). `py -I -X utf8 tools/i18n_check.py` mora završiti sa `nalaza: 0`.
- Commit poruke su na srpskom i završavaju se sa `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. Dodaje se samo po putanjama (`git add -- <putanje>`).
- Ne dirati podrazumevani štampač, registar ni Office procese. Ništa se ne pushuje i verzija se ne podiže; objavu 1.8.0 radi kontroler tek na vlasnikov poziv.

## Review Focus
1. **Mešane uspravne i položene fotografije na istoj strani.** Svaka mora biti cela i što veća u svom polju. Test: `test_per_page_rotation`.
2. **Poslednja strana nije puna** (npr. 5 slika po 2). Slike na njoj moraju biti iste veličine kao na punim stranama. Test: `test_per_page_layout`.
3. **TIFF sa 3 strane.** Svaka strana zauzima jedno polje i broji se u napretku kao i danas. Test: `test_per_page_layout`.
4. **Izbor uz „Veličina slike“ ili bez „Spoji“.** Izlaz mora biti identičan 1.7.1. Test: `test_per_page_ignored`.
5. **Sitna slika** (90×90 tačaka) u velikom polju. Ne sme se uvećati. Test: `test_per_page_layout`.

---

### Task 1: Raspored više slika na strani u `images.py`

**Files:**
- Modify: `konverter/images.py`
- Test: `konverter/tests/test_slike.py`

**Interfaces:**
- Produces:
  - `images.PER_PAGE_CHOICES: tuple[int, ...]`
  - `images.per_page_value(v) -> int`: vraća v ako je u PER_PAGE_CHOICES, inače 1; prihvata int i string cifara.
  - `images.grid_cells(page_w: float, page_h: float, per_page: int) -> list[tuple[float, float, float, float]]`: polja u tačkama, redom sleva nadesno pa nadole.
  - `images.images_to_pdf(files, dst, page=PAGE_FIT, orientation=ORIENT_AUTO, margin_mm=0, one_file=True, progress=None, title=None, per_page: int = 1) -> list[Path]`

- [ ] **Step 1: Napisati testove koji padaju.** Dodati ih u `test_slike.py` i u `main()` posle `test_page_sizes`.
  - `test_per_page_value`:
    - `per_page_value(2) == 2`, `per_page_value("6") == 6`.
    - Vrednosti `5`, `0`, `None`, `"x"`, `-3` daju 1.
    - `PER_PAGE_CHOICES == (1, 2, 3, 4, 6, 9)`.
  - `test_grid_cells`, za A4 (595.28×841.89):
    - `grid_cells(…, 2)` daje 2 polja: x0 ≈ 28.35 (10 mm), širina ≈ 595.28 − 2·28.35, a visina h zadovoljava 2h + 14.17 (5 mm) ≈ 841.89 − 56.69. Drugo polje počinje na y0 + h + 14.17.
    - `grid_cells(…, 6)` daje 6 polja; prvi red ima polja [0] i [1] (isti y0, x rastu), a polje [2] je u drugom redu.
    - `grid_cells(…, 9)` daje 9 polja jednakih dimenzija.
  - `test_per_page_layout`:
    - `images_to_pdf([foto, foto, foto, foto, foto], d/"po2.pdf", page=PAGE_A4, per_page=2)` daje 3 strane; svaka je 595.28×841.89 (uspravna).
    - Pravougaonici slika na strani 0 su unutar svojih polja (tolerancija 0.5), centrirani u polju (± 0.5), a odnos stranica je 4:3.
    - Jedina slika na strani 2 je iste veličine kao slike na strani 0.
    - `[tif, bmp]` uz `per_page=4`: 1 strana sa 4 slike (3 strane TIFF-a + BMP). Napredak se završava sa `(2, 2)`.
    - BMP 120 px na 96 dpi (90 tačaka) uz `per_page=2` ostaje 90×90 tačaka (bez uvećanja).
  - `test_per_page_rotation`:
    - Uspravna slika `rot6` (200×400 tačaka posle EXIF-a) uz `per_page=2` ide u položeno polje: slika se okreće i njen pravougaonik je 400×200 (širi nego viši).
    - Pikseli potvrđuju da je slika cela: crveni i plavi kraj su na suprotnim stranama po x.
    - Položena `foto` uz `per_page=2` se ne okreće: pravougaonik je širi nego viši, odnos 4:3.
  - `test_per_page_ignored`:
    - `images_to_pdf([rot6, foto], …, page=PAGE_A4, margin_mm=10, per_page=1)` daje iste dimenzije strana i iste pravougaonike slika kao bez parametra.
    - Uz `per_page=4` i `PAGE_FIT` dobija se 2 strane veličine slike, kao bez `per_page`.
    - Uz `per_page=4` i `one_file=False` dobija se 2 PDF-a sa po jednom stranom.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_slike.py`
  Expected: pada na `per_page_value` (AttributeError).

- [ ] **Step 3: Implementirati.**
  - `grid_cells`: margina 10 mm, razmak 5 mm, kolone/redovi iz tabele u Global Constraints.
  - U `images_to_pdf`, kad je `per_page > 1`, `page != PAGE_FIT` i `one_file`:
    - stranu (uvek uspravnu) otvarati na svakih `per_page` okvira;
    - za svaki okvir iz `_frames` izračunati prirodnu veličinu u tačkama (w·72/dpi), uporediti razmeru s okretanjem i bez njega, pa izabrati onu s većom površinom;
    - razmera je `min(cw/iw, ch/ih, 1.0)`;
    - slika se ubacuje centrirana u polju, sa `rotate=(rot + 90) % 360` kad se okreće.
  - Postojeći put za `per_page == 1` ostaje nepromenjen.

- [ ] **Step 4: Pokrenuti testove i proveriti da prolaze.**
  Run: `py -I -X utf8 konverter\tests\test_slike.py`
  Expected: na kraju `OK`, bez grešaka.

- [ ] **Step 5: Commit.**
  ```
  git add -- konverter/images.py konverter/tests/test_slike.py
  git commit -m "Slike u PDF: više slika na jednoj strani (1/2/3/4/6/9), raspored u images.py"
  ```

### Task 2: Opcija u Tk prozoru i prosleđivanje u konverziju

**Files:**
- Modify:
  - `konverter/converter.py` (`_pdf_opts`, docstring za `image_opts`)
  - `konverter/app.pyw` (`__init__`: stanje; red „Slike u PDF“; `_on_image_option`; `_image_opts`; prikaz u `_refresh_buttons`/mestu gde se prikazuje `img_row`)
  - `konverter/i18n_en.py`, `konverter/i18n_es.py`, `konverter/i18n_de.py`
  - `konverter/integration/08-slike.md` (potpis `images_to_pdf` i novi ključ)
- Test:
  - `konverter/tests/test_slike.py` (merge_images)
  - `konverter/tests/test_integracija.py` (prozor)

**Interfaces:**
- Consumes: `images.PER_PAGE_CHOICES`, `images.per_page_value` i `images_to_pdf(..., per_page=)` iz Taska 1.
- Produces:
  - `App.img_per_page: int`
  - `App.img_per_page_seg: ui_common.Segmented`, sa ključevima `"1"`, `"2"`, `"3"`, `"4"`, `"6"`, `"9"`
  - `App._image_opts(s)["per_page"]: int`
  - Podešavanje `slike_po_strani`

- [ ] **Step 1: Napisati testove koji padaju.**
  - U `test_slike.py`, `test_merge_per_page`: `converter.merge_images([foto, foto, foto], d, image_opts={"page": "A4", "per_page": 3})` daje PDF sa 1 stranom i 3 slike. Uz `{"page": "A4"}` daje 3 strane.
  - U `test_integracija.py`, posle postojeće provere `app.img_row.winfo_manager()`:
    - `app.img_page_seg.select("A4")`; ako je `app.img_merge` isključen, uključiti ga kroz `_on_image_option("slike_merge", True)` i `img_merge.set(True)`; zatim `root.update()`. Tada `app.img_per_page_seg.winfo_manager()` nije prazan.
    - `app.img_per_page_seg.select("2")` upisuje `ui_common.load_settings()["slike_po_strani"] == 2`, a `app._image_opts(ui_common.load_settings())["per_page"] == 2`.
    - `app.img_page_seg.select("prilagodi")`, pa `root.update()`: `img_per_page_seg.winfo_manager() == ""`.
    - Za kraj vratiti `select("1")` i stranu kakva je bila.
    - `app._image_opts({"slike_po_strani": 5})["per_page"] == 1`.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_slike.py` i `py -I -X utf8 konverter\tests\test_integracija.py`
  Expected: oba padaju (u `_image_opts` nema ključa `per_page`, a `img_per_page_seg` ne postoji).

- [ ] **Step 3: Implementirati.**
  - `_pdf_opts` prosleđuje i `"per_page"`.
  - U `img_row`, posle `img_page_seg`, a pre polja „Spoji u jedan PDF“, dodati okvir sa labelom `t("Po strani:")` i `Segmented([("1","1"),("2","2"),("3","3"),("4","4"),("6","6"),("9","9")])` (oznaka `# i18n: ne` za cifre).
  - Okvir je vidljiv samo kad je `img_page` A4 ili Letter i kad je `img_merge` uključen. Prikaz se osvežava pri promeni strane, spajanja i pri `_refresh_buttons`.
  - `_on_image_option("slike_po_strani", int(v))` čuva podešavanje i resetuje završene slike kao kod `slike_page`.
  - `_image_opts` dodaje `"per_page": images.per_page_value(s.get("slike_po_strani", 1))`.
  - Dodati prevode.

- [ ] **Step 4: Pokrenuti testove i proveriti da prolaze.**
  Run: `py -I -X utf8 konverter\tests\test_slike.py`, `py -I -X utf8 konverter\tests\test_integracija.py`, `py -I -X utf8 konverter\tests\test_jezik.py`, `py -I -X utf8 tools\i18n_check.py`
  Expected: sve `OK`, a i18n `nalaza: 0`.

- [ ] **Step 5: Commit.** Tk nema snimak samog prozora, a ekran se ne snima; izgled proverava vlasnik.
    ```
    git add -- konverter/converter.py konverter/app.pyw konverter/i18n_en.py konverter/i18n_es.py konverter/i18n_de.py konverter/integration/08-slike.md konverter/tests/test_slike.py konverter/tests/test_integracija.py
    git commit -m "Slike u PDF: izbor „Po strani: 1·2·3·4·6·9“ u prozoru (A4/Letter uz „Spoji u jedan PDF“)"
    ```

### Task 3: Ista opcija u novom Qt prozoru (grana `redizajn-qt`)

Radi se u `C:\Workspace\01-Development\Active\konverter-fajlova-redizajn`, posle `git merge main` na `redizajn-qt`. Kontroler pre toga pita vlasnika za spajanje.

**Files:**
- Modify:
  - `konverter/ui_qt/conversion_panel.py` (red „Slike u PDF“)
  - `konverter/batch_session.py` (`img_per_page` i `image_opts`, ako sesija sama pravi `image_opts`)
- Test:
  - `konverter/tests/test_qt_panel.py`
  - `konverter/tests/test_batch_session.py`

**Interfaces:**
- Consumes: `images.PER_PAGE_CHOICES`, `images.per_page_value`, podešavanje `slike_po_strani` i `image_opts["per_page"]` iz Taska 1 i 2.
- Produces: u panelu `_segs["slike_po_strani"]`, vidljiv pod istim uslovima kao u Tk-u.

- [ ] **Step 1: Napisati testove koji padaju.**
  - `test_qt_panel.py`, `test_per_page_option`, sa slikom u listi:
    - posle izbora A4 i uključenog spajanja `_segs["slike_po_strani"]` je vidljiv;
    - izbor 6 upisuje `slike_po_strani == 6`;
    - kod „Veličina slike“ ili bez spajanja izbor je sakriven;
    - nema odsečenog teksta (`qt_helpers.no_clipped_text`) na sva 4 jezika.
  - `test_batch_session.py`: `image_opts` sesije uz `slike_po_strani: 4` sadrži `per_page == 4`, a uz `7` daje 1.

- [ ] **Step 2: Pokrenuti testove i proveriti da padaju.**
  Run: `py -I -X utf8 konverter\tests\test_qt_panel.py` i `py -I -X utf8 konverter\tests\test_batch_session.py`
  Expected: oba padaju.

- [ ] **Step 3: Implementirati** kroz `_seg_section(t("Po strani:"), "slike_po_strani", [(1,"1"), … ,(9,"9")])`. Boje samo iz `tokens`; vidljivost se osvežava u `sync()`.

- [ ] **Step 4: Pokrenuti celu offscreen Qt grupu i `i18n_check`.**
  - Testovi: `test_batch_session`, `test_qt_tema`, `test_qt_naslov`, `test_qt_slicice`, `test_qt_kartice`, `test_qt_panel`, `test_qt_dijalozi`, `test_qt_convert`, `test_integracija`, `test_jezik`.
  - Expected: svi `OK`, a i18n `nalaza: 0`.

- [ ] **Step 5: Snimak i commit.**
  - Snimak panela kroz `QWidget.grab()` u svetloj i tamnoj temi.
  - Commit:
    ```
    git add -- konverter/ui_qt/conversion_panel.py konverter/batch_session.py konverter/tests/test_qt_panel.py konverter/tests/test_batch_session.py
    git commit -m "Qt: izbor „Po strani“ za slike u PDF, kao u 1.8.0"
    ```
