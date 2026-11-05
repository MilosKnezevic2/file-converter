# #16 Vodeni žig, brojevi strana, zaštita PDF-a — integracija

Novi fajlovi (ne menjaju ničije postojeće fajlove):

- `konverter/pdf_stamp.py` — logika (PyMuPDF):
  - `add_text_watermark(src, dst, text, font_size=None, color="#808080", opacity=0.3, angle=None, position="dijagonalno"|"centar"|"ponovljeno", pages=None, bold=True, behind=False, progress=None)`
  - `add_image_watermark(src, dst, image, scale=0.4, opacity=0.3, position="centar"|"gore-levo"|…|"dole-desno"|"ponovljeno", pages=None, behind=False, margin=28, progress=None)` — `image` je putanja ili bajtovi
  - `add_page_numbers(src, dst, fmt="Strana {n} od {N}", position="dole-centar"|"dole-desno"|"dole-levo"|"gore-centar"|"gore-desno"|"gore-levo", start=1, skip_first=False, font_size=10, color="#262626", margin=28, progress=None)`
  - `protect(src, dst, user_pw=None, owner_pw=…, allow_print=True, allow_copy=False, allow_edit=False)` — AES-256 (V5/R6)
  - `unprotect(src, dst, password)`
  - pomoćno: `page_labels`, `protection_info`, `preview_source`, `preview_png`, `apply_after_convert`,
    `after_convert_steps`, `after_convert_summary`, `seal`/`unseal` (DPAPI), `text_params`/`image_params`/`number_params`, `DEFAULTS`.
- `konverter/stamp_ui.py` — tri kartice za prozor PDF alata (#07): `VodeniZig`, `BrojeviStrana`, `Zastita`
  (svaka: lista fajlova, opcije, pregled prve strane uživo), `register()`, `add_to(win)`,
  i `AfterConvertBadge` (mali red za glavni prozor).
- `konverter/tests/test_zig.py` — `py -I -X utf8 konverter\tests\test_zig.py` → „OK“.

Ponašanje:

- Strane se broje **od 1**. Pozicije se računaju u vidljivom (rotiranom) okviru strane, pa su žig i
  brojevi uspravni i na stranama sa `/Rotate 90/180/270` i sa pomerenim CropBox-om (testirano).
- `angle` je u stepenima suprotno od kazaljke (90° = odozdo nagore). `None`: centar 0°, dijagonalno po
  dijagonali strane (od donjeg levog ka gornjem desnom uglu), ponovljeno 30°. `font_size=None` = veličina
  se prilagođava svakoj strani.
- Tekst ide preko `TextWriter`-a sa ugrađenim Arialom (`%WINDIR%\Fonts\arialbd.ttf`/`arial.ttf`, rezerva
  Segoe UI / Calibri), pa č ć š đ ž rade i ostaju pretraživi (`get_text`). Ako je `fontTools` dostupan,
  ugrađuje se samo podskup upotrebljenih slova (+≈25 KB po fajlu); bez njega ceo font (+≈570 KB).
- Slika se ugrađuje **jednom** i deli među stranama; providnost ide kroz alfa kanal (Pillow, SMask).
- `skip_first=True`: prva (naslovna) strana nema broj, druga dobija `start`; `{N}` je broj poslednje
  numerisane strane (`start=1`, 4 strane, bez prve → „1/3, 2/3, 3/3“).
- `protect`: lozinka vlasnika je obavezna i mora se razlikovati od lozinke za otvaranje. Čitači ekrana
  (accessibility) su uvek dozvoljeni. „Dozvoli izmene“ = modify + annotate + form + assemble.
  Već šifrovan PDF se odbija („Prvo ukloni zaštitu“).
- `unprotect`: ako PDF ima ograničenja, traži se **lozinka vlasnika**; lozinka za otvaranje je dovoljna
  samo kad ograničenja nema. (Ovo je namerno strože od `pdf_password.unlock_pdf`, koji za potrebe
  konverzije tiho skida ograničenja.)
- Žig i brojevi se odbijaju na PDF-u koji traži lozinku ili zabranjuje izmene.
- Sve funkcije čuvaju preko `pdf_tools._save` (privremeni fajl pa preimenovanje) → radi i `src == dst`.
- Greške su `pdf_tools.ToolError` (poruke kroz `t()`), otkazivanje `pdf_tools.Cancelled` iz `progress`.

Nove zavisnosti: **nema obaveznih**. Opciono (preporučeno) `fonttools` — već je instaliran (4.63.0,
čist Python); dodati u `requirements.txt` red `fonttools`. `win32crypt` (DPAPI) dolazi uz pywin32.

---

## 1. app.pyw — kartice u prozoru „PDF alati“

Kartice se registruju pre otvaranja prozora (poziv je idempotentan). U metodi `App._open_tools`
(iz integracije #07), pre `tools_window.open_tools(...)`:

```python
        import stamp_ui

        stamp_ui.register()
```

Isto u grani `--alati` u `main()` (pre `tools_window.open_tools(root, args[1:])`):

```python
        import stamp_ui

        stamp_ui.register()
```

Redosled u levom meniju posle ugrađenih: „Vodeni žig“, „Brojevi strana“, „Zaštita“ (ključevi `zig`,
`brojevi`, `zastita`). Direktno otvaranje kartice: `tools_window.open_tools(root, files, tool="zig")`
(npr. za meni u Exploreru „Dodaj vodeni žig“ / „Zaštiti PDF lozinkom“ — to registruje završna instalacija).

Za samostalno pokretanje `py konverter\tools_window.py` kartice se NE vide (to je #07 fajl); ako to treba,
u `tools_window.main()` pre `open_tools` dodati `import stamp_ui; stamp_ui.register()` (uz try/except).

## 2. app.pyw — korak „posle konverzije u PDF“

Na svakoj kartici postoji izbor **„Primeni i posle konverzije u PDF“** (ključevi `zig_posle_zig`,
`zig_posle_brojevi`, `zig_posle_zastita`). Kad je bar jedan uključen, glavni prozor posle svake konverzije
čiji je rezultat `.pdf` (Word/Excel/PowerPoint → PDF) primenjuje te korake nad istim fajlom, redom:
brojevi strana → vodeni žig → zaštita (zaštita mora biti poslednja). Opcije (tekst, položaj, providnost,
format brojeva, dozvole…) su iste one koje je korisnik poslednji put podesio na karticama; lozinke za
zaštitu se čuvaju samo kad je izbor uključen, šifrovane DPAPI-jem za trenutni Windows nalog.

### 2a. `_start_or_cancel` — podešavanja se čitaju jednom, u glavnom thread-u

Pre `self.worker = threading.Thread(...)`:

```python
        import pdf_stamp

        stamp = load_settings()
        if not pdf_stamp.after_convert_steps(stamp):
            stamp = None
```

i proslediti `stamp` u `_work`: `args=(todo, out_dir, self.ppt_mode, stamp)`.

### 2b. `_work` — posle uspešne konverzije

Potpis: `def _work(self, todo, out_dir, ppt_mode, stamp=None):`. Zameniti

```python
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)))
                    post(("done", it, dst))
```

sa

```python
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)))
                    if stamp and Path(dst).suffix.lower() == ".pdf":
                        import pdf_stamp

                        try:
                            pdf_stamp.apply_after_convert(dst, stamp,
                                                          progress=lambda d, total, it=it: post(("page", it, d, total)))
                        except Exception as e:  # PDF je napravljen; javi šta nije primenjeno
                            log.exception("Korak posle konverzije nije uspeo: %s", dst)
                            post(("error", it, t("PDF je napravljen, ali dorada nije uspela: {e}", e=e)))
                            continue
                    post(("done", it, dst))
```

(`log` iz `applog`, `t` iz `i18n`. `continue` je unutar `try` u petlji, `finally` i dalje briše
`started_at`.) Koraci ne koriste Office, pa watchdog ne smeta; za veliki PDF traka „Strana d od n“ ide
ponovo od nule tokom dorade.

### 2c. Oznaka u glavnom prozoru (opciono, preporučeno)

Da korisnik zna da je dorada uključena, ispod reda „Sačuvaj:“ u `App._build()`:

```python
        import stamp_ui

        self.stamp_badge = stamp_ui.AfterConvertBadge(wrap, lambda: self._open_tools_tab("zig"))
        if self.stamp_badge.refresh():
            self.stamp_badge.pack(fill="x", pady=(px(4), 0))
```

i metoda koja posle zatvaranja prozora alata osveži oznaku:

```python
    def _open_tools_tab(self, key: str):
        import stamp_ui
        import tools_window

        stamp_ui.register()
        win = tools_window.open_tools(self.root, tool=key)
        win.bind("<Destroy>", lambda e: e.widget is win and self._refresh_stamp_badge(), add="+")

    def _refresh_stamp_badge(self):
        self.stamp_badge.pack_forget()
        if self.stamp_badge.refresh():
            self.stamp_badge.pack(fill="x", pady=(px(4), 0), after=self.out_label.master)
```

(Isti `bind` dodati i u `_open_tools`.) Oznaka glasi npr. „Posle konverzije u PDF: brojevi strana,
vodeni žig · Podesi“.

### 2d. `App._save()` ne sme da briše tuđe ključeve

Kao u #07 (1b): `_save()` mora da radi `s = load_settings(); s.update({...}); save_settings(s)`, inače
briše `zig_*` ključeve.

## 3. converter.py, cli.py

`converter.py`: nema izmena (koraci se ne vezuju za Office). Ako `cli.py` / `batch_runner.py` treba da
poštuju isti izbor, posle `convert(...)` pozvati isto: `pdf_stamp.apply_after_convert(dst)` kad je
`dst.suffix == ".pdf"` (bez argumenta čita `podesavanja.json`). Predlog CLI zastavice (nije urađeno):
`--bez-dorade` da se preskoči.

## 4. Novi ključevi podešavanja (`%APPDATA%\Konverter\podesavanja.json`)

Svi sa prefiksom `zig_`; podrazumevane vrednosti su u `pdf_stamp.DEFAULTS`.

| Ključ | Vrednosti |
|---|---|
| `zig_vrsta` | `tekst` / `slika` |
| `zig_tekst` | tekst žiga (može `\n` za više redova) |
| `zig_pozicija` | `centar` / `dijagonalno` / `ponovljeno` |
| `zig_velicina` | pt, `0` = prilagodi strani |
| `zig_boja` | `#RRGGBB` |
| `zig_providnost` | 0–95 (%), važi i za sliku |
| `zig_ugao` | `null` = podrazumevani; broj stepeni (nema u interfejsu) |
| `zig_iza` | `true` = žig iza sadržaja strane |
| `zig_slika`, `zig_slika_velicina`, `zig_slika_pozicija` | putanja; % širine strane; `centar`/`gore-levo`/…/`ponovljeno` |
| `zig_brojevi_format`, `zig_brojevi_pozicija`, `zig_brojevi_od`, `zig_brojevi_bez_prve`, `zig_brojevi_velicina` | format sa `{n}`/`{N}`; položaj; početni broj; bool; pt |
| `zig_zastita_stampa`, `zig_zastita_kopiranje`, `zig_zastita_izmene` | bool (dozvole) |
| `zig_posle_zig`, `zig_posle_brojevi`, `zig_posle_zastita` | bool — korak posle konverzije u PDF |
| `zig_posle_lozinke` | DPAPI blob (base64) sa `{"user", "owner"}`; prazno kad je isključeno |

Kartice upisuju podešavanja odloženo (posle ~200 ms, pre pregleda i pre posla) i čitaju ceo fajl pre
upisa, pa ne brišu tuđe ključeve.

## 5. Build (PyInstaller)

```
--hidden-import pdf_stamp --hidden-import stamp_ui --hidden-import win32crypt
--collect-submodules fontTools.subset --collect-submodules fontTools.ttLib.tables
```

`fontTools` tabele učitava dinamički (`importlib`), zato `--collect-submodules`. Ako se fontTools ne
spakuje, sve radi, samo je svaki izlazni PDF veći za ~570 KB (ceo Arial Bold). Fontovi se čitaju iz
`%WINDIR%\Fonts` u vreme rada — ne pakuju se.

## 6. Prevodi

Svi novi tekstovi idu kroz `t()` (srpski je ključ). Za engleski katalog (`i18n_en.py`, tuđi fajl) treba
dodati prevode; među njima su i nastavci imena fajlova `t("žig")`, `t("numerisano")`, `t("zaštićeno")`,
`t("otključano")` i formati brojeva (`t("Strana {n} od {N}")`, `t("Strana {n}")`), pa engleska verzija
može da pravi „_watermark.pdf“ i „Page {n} of {N}“. Spisak: `grep -o 't("[^"]*"' konverter/stamp_ui.py konverter/pdf_stamp.py`.

## 7. Kako proveriti u gotovoj aplikaciji

1. Glavni prozor → „PDF alati“ → „Vodeni žig“. Prevuci PDF (može i rotirana/landscape strana).
   Pregled desno odmah pokazuje prvu stranu sa žigom; menjaj tekst (sa č ć š đ ž), boju, „Dijagonalno /
   Ponovljeno“, veličinu i providnost — pregled se menja uživo. „Dodaj žig“ → nastaje `ime_žig.pdf`
   pored originala; u PDF čitaču Ctrl+F nalazi tekst žiga, slova su ispravna.
2. „Slika“ → „Izaberi sliku…“ (PNG sa providnošću ili JPG), tačka u mreži bira ugao, „Ponovi po celoj
   strani“ popločava.
3. „Brojevi strana“: format „Strana {n} od {N}“, položaj dole desno, „Bez broja na prvoj strani“ →
   pregled pokazuje drugu stranu sa „Strana 1 od N-1“; pogrešan format (`{x}`) je crvena poruka u pregledu.
4. „Zaštita“: lozinka za otvaranje + vlasnika, isključi „Dozvoli kopiranje“ → `ime_zaštićeno.pdf`;
   Edge/Acrobat traže lozinku, a sa lozinkom za otvaranje kopiranje teksta nije dozvoljeno.
   „Ukloni zaštitu“ sa lozinkom vlasnika → `ime_zaštićeno_otključano.pdf` bez lozinke; sa lozinkom za
   otvaranje dobija se poruka da treba lozinka vlasnika.
5. Na kartici „Vodeni žig“ uključi „Primeni i posle konverzije u PDF“, zatvori alate, konvertuj .docx u
   PDF → rezultat već ima žig; oznaka u glavnom prozoru (2c) to pokazuje. Isključi i proveri da sledeća
   konverzija nema žig.

## 8. Ograničenja i otvorena pitanja

- Žig se dodaje kao sadržaj strane (nije anotacija), pa ga čitač ne može „sakriti“; ne može se ni
  automatski ukloniti (otvaranje originala je jedini put nazad — original se nikad ne menja).
- `behind=True` (iza sadržaja) se ne vidi na skeniranim stranama i stranama sa belom pozadinom preko cele
  površine — to je očekivano.
- Brojevi strana nemaju belu podlogu; ako na tom mestu već ima teksta, preklopiće se.
- `fontTools` podskup: glifovi koji nisu u Arialu (npr. ćirilica radi, kineski ne) ispadaju kao prazni
  kvadrati; rezervni font za takva slova nije urađen.
- Lozinke za „posle konverzije“ čuva DPAPI (samo isti Windows nalog na istom računaru ih čita). Kartica
  „Zaštita“ pri ponovnom otvaranju ne popunjava polja sačuvanim lozinkama — izbor ostaje uključen, a nove
  lozinke se zapamte tek kad se upišu obe važeće.
- Pregled uživo radi u glavnom thread-u i pauzira dok traje posao (PyMuPDF nije bezbedan iz dva thread-a);
  za vrlo složenu prvu stranu pregled može da kasni delić sekunde.
- `unprotect` sa lozinkom za otvaranje kad PDF ima ograničenja se namerno odbija (treba lozinka vlasnika).
