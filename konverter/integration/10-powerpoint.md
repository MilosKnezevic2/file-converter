# 10 — Bolji PDF → PowerPoint

Izmenjivi režim (PDF → PowerPoint, „Izmenjivi“) sada pravi prave PowerPoint elemente i za
oblike, spojnice i stubičaste grafikone, a veličina slajda se može izabrati.

## Fajlovi

| Fajl | Šta |
|---|---|
| `konverter/pdf_pptx.py` | izmenjen: preset oblici, tekst u oblicima, spojnice, grafikoni, `slide_size`, ispravka okrenutog teksta |
| `konverter/pdf_pptx_shapes.py` | novo: geometrija preseta (proverena naspram PowerPoint-a), prepoznavanje oblika, linija/strelica i grafikona — bez python-pptx |
| `konverter/tests/test_powerpoint.py` | novo: test (PowerPoint COM + PyMuPDF), meri vernost povratkom kroz PowerPoint |

Nove zavisnosti: **nema** (sve je pymupdf + python-pptx + lxml koji već postoje).

## Šta radi

1. **Pametni oblici** — putanja koja (u toleranciji max(0,5 pt; 1,2 % veće stranice)) odgovara
   presetu postaje pravi preset sa istim podešavanjima (avLst) i okretanjem (flipH/flipV):
   `rect, roundRect, ellipse, triangle, rtTriangle, diamond, parallelogram, trapezoid, hexagon,
   octagon, pentagon, homePlate, chevron, rightArrow, leftArrow, upArrow, downArrow, star5, plus`.
   Ostalo ostaje slobodan oblik kao ranije. Ista putanja nacrtana dvaput (popuna pa ivica) postaje jedan oblik.
2. **Tekst u obliku** — tekst koji je unutar zatvorenog oblika i centriran u njegovom okviru za
   tekst postaje tekst tog oblika (pomera se sa njim). Unutrašnje margine se računaju tako da tekst
   ostane na istom mestu (okvir za tekst svakog preseta je izmeren u PowerPoint-u). Više redova /
   više blokova u istom obliku se spaja u jedan pasus ako imaju isti prored. Ne ide u oblik: levo/desno
   poravnat višeredni tekst, tekst u okrenutom (flip) obliku, više nezavisnih tekstova u istom obliku.
3. **Spojnice** — linija ili izlomljena linija (pod pravim uglom) čiji kraj dodiruje tačku spajanja
   preseta postaje `p:cxnSp` (`straightConnector1`, `bentConnector2/3`) sa `stCxn/endCxn`.
   Vrhovi strelica postaju `headEnd/tailEnd` (`triangle, stealth, diamond, oval, arrow`; veličina
   sm/med/lg) umesto zasebnog trougla. Radi i kad PowerPoint liniju sa strelicom izveze kao popunjen
   obris (tako izvozi), i kad je trougao poseban crtež odmah uz liniju (npr. PyMuPDF, drugi alati).
   Linija bez strelice koja ne dodiruje nijedan oblik ostaje slobodan oblik kao ranije.
4. **Grafikoni** — grupisani stubičasti grafikon (osa/linija mreže + stubovi iste širine na
   zajedničkoj osnovi + natpisi kategorija + brojevi na osi ili iznad stubova) postaje pravi
   PowerPoint grafikon (`COLUMN_CLUSTERED`) sa podacima, bojama serija/tačaka, skalom ose, mrežom,
   natpisima podataka, legendom i naslovom; oblast crtanja se postavlja ručno (manualLayout) na isto mesto.
   Kad nije pouzdano, ostaje kao ranije (oblici + tekst), a razlog ide u izveštaj i u `log.info`:
   - „manje od dve kategorije“
   - „nijedna kategorija nema stub za svaku seriju“
   - „stubovi iste boje se dodiruju (naslagani ili nepravilni stubovi nisu podržani)“
   - „redosled serija nije isti u svim kategorijama“
   - „razmak između kategorija nije stalan“
   - „nisu pronađeni natpisi za sve kategorije“
   - „nema brojeva na osi vrednosti ni iznad stubova, pa se vrednosti ne mogu pouzdano očitati“
   - „brojevi iznad stubova se ne slažu sa visinom stubova“
   - „stubovi sa negativnim vrednostima nisu podržani“

   Niz jednakih pravougaonika bez ose i bez brojeva (dugmad, kartice) se ne smatra grafikonom i ne
   pravi napomenu.
5. **Veličina slajda** — `slide_size='auto' | 'first' | '16:9' | '4:3' | 'A4'`:
   `auto` = najčešća veličina strane (kao ranije), `first` = prva strana, ostalo su stalne veličine
   (16:9 = 960×540 pt, 4:3 = 720×540 pt, A4 = 841,89×595,28 pt), uspravno ako je većina strana
   uspravna. Strane druge veličine se umanje i centriraju (kao ranije). Nepoznata vrednost = `auto`.
6. **Ispravka** — okrenut tekst (90°/270°) je ranije bio skupljen razmakom slova (pomeraj do 37 pt);
   sada se razmak računa po dužini u smeru teksta.

`pdf_pptx.convert(src, dst, progress=None, slide_size="auto")` sada **vraća izveštaj** (ranije `None`):
`{"presets": n, "text_in_shapes": n, "connectors": n, "connector_ends_bound": n, "charts": n, "notes": [str, ...]}`
(ključevi sa nulom se ne pojavljuju; `notes` uvek postoji).

## Izmene u `converter.py` (za lepljenje)

```python
# uz PPT_EDITABLE, PPT_IMAGES
SLIDE_SIZE_AUTO = "auto"


def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, slide_size: str = SLIDE_SIZE_AUTO) -> Path:
    ...
        elif target == PPT:
            import pdf_pptx

            pdf_pptx.convert(src, dst, progress=progress, slide_size=slide_size)
```

Ako se želi napomena o grafikonima u dnevniku/UI: `report = pdf_pptx.convert(...)`, pa
`report["notes"]` (tekstovi su već prošli kroz `t()`); `pdf_pptx` ih i sam upisuje sa `log.info`.
Režim „Kao slike“ (`pdf_to_ppt`) ne koristi `slide_size` (po želji se može dodati kasnije).

## Izmene u `app.pyw` (za lepljenje)

Novi ključ podešavanja: **`powerpoint_slide_size`** (vrednosti `auto|first|16:9|4:3|A4`, podrazumevano `auto`).

```python
# __init__, posle self.ppt_mode = ...
self.slide_size = s.get("powerpoint_slide_size", "auto")

# _build, u self.ppt_box posle self.ppt_seg.pack(...)
self.size_box = tk.Frame(self.ppt_box, bg=C["bg"])
tk.Label(self.size_box, text=t("Veličina:"), font=(ui.FONT, 10, "bold"), bg=C["bg"],
         fg=C["text"]).pack(side="left", padx=(px(16), 0))
self.size_seg = Segmented(self.size_box, [("auto", t("Automatski")), ("first", t("Kao prva strana")),
                                          ("16:9", "16:9"), ("4:3", "4:3"), ("A4", "A4")],
                          self.slide_size, self._on_slide_size_change)
self.size_seg.pack(side="left", padx=(px(8), 0))

# _update_hint: veličina ima smisla samo za izmenjive slajdove
if self.ppt_mode == cv.PPT_EDITABLE:
    self.size_box.pack(side="left")
else:
    self.size_box.pack_forget()
# i tekst saveta za izmenjivi režim:
hints[cv.PPT] = t("Tekst, oblici, spojnice, tabele i stubičasti grafikoni postaju pravi PowerPoint elementi "
                  "koje možeš da menjaš; slike i prelivi ostaju slike.")

# nova metoda
def _on_slide_size_change(self, key):
    self.slide_size = key
    for it in self.items:
        if it.target == cv.PPT and it.status in ("done", "error", "cancelled"):
            it.status, it.result, it.message = "waiting", None, ""
            self._update_row(it)
    self._save()
    self._refresh_buttons()

# _save: dodati ključ u rečnik
"powerpoint_slide_size": self.slide_size,

# _start_or_cancel: proslediti u nit
self.worker = threading.Thread(target=self._work, args=(todo, out_dir, self.ppt_mode, self.slide_size), daemon=True)

# _work
def _work(self, todo, out_dir, ppt_mode, slide_size="auto"):
    ...
    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode, slide_size=slide_size,
                     progress=lambda d, total, it=it: post(("page", it, d, total)))
```

Napomena: `save_settings` prepisuje ceo JSON, pa ključ mora biti u rečniku u `_save`.
Ako je red opcija preširok na 150 %, `size_box` se može spakovati u novi red ispod `opts`.

Novi i18n ključevi (srpski tekst je ključ): „Strana {n}: {razlog}“, „Serija {n}“, svi razlozi iz tačke 4,
i za UI „Veličina:“, „Automatski“, „Kao prva strana“ i novi tekst saveta.

CLI: bez novih argumenata. `--samotest <log> pptx fajl.pdf` radi kao ranije (koristi sačuvano
`powerpoint_slide_size`, podrazumevano `auto`).

## Build (PyInstaller)

`pdf_pptx_shapes` se uvozi statički iz `pdf_pptx`, pa ga PyInstaller nalazi sam. Radi sigurnosti
(jer se `pdf_pptx` uvozi unutar funkcije u `converter.py`) može se dodati
`--hidden-import pdf_pptx --hidden-import pdf_pptx_shapes`. Nema novih podataka ni DLL-ova.

## Test

```
py -I -X utf8 konverter\tests\test_powerpoint.py        (KF_KEEP=1 ostavlja fajlove u %TEMP%\kf_powerpoint)
```

Pravi probne PDF-ove kroz PowerPoint (10 oblika sa tekstom, 4 spojnice preko
`ConnectorFormat.BeginConnect/EndConnect`, okrenut tekst, providnost, preliv; dva grafikona sa poznatim
podacima napravljena python-pptx-om i nacrtana PowerPoint-om; grafikon kroz `AddChart2` sa umanjenim
prozorom jer bez prozora puca) i kroz PyMuPDF (strane A4 / 16:9 / A4, linija + zaseban trougao, „ne-grafikon“).
Vernost: PDF → pptx → PowerPoint `SaveAs PDF` (preko `converter.convert(session, pptx, 'pdf')`) →
poređenje početaka istih komada teksta PyMuPDF-om, plus srednja razlika piksela (50 dpi, 0–255).

### Izmerena vernost (isti probni PDF-ovi, stari pa novi kod)

| PDF | najveći pomeraj teksta | razlika piksela | elementi posle |
|---|---|---|---|
| oblici (PowerPoint) | 28,95 pt → **0,79 pt** (okrenut tekst) | 0,83 → 0,72 | 13 slobodnih oblika → 9 preseta (+1 rect), 10 tekstova u oblicima, 4 spojnice / 8 vezanih krajeva, 0 slobodnih |
| grafikoni (python-pptx) | 0,16 → 0,87 pt (natpisi u grafikonu); tekst van grafikona 0,10 pt | 0,33 → 0,65 | 12 slobodnih oblika + 42 text box-a → 2 prava grafikona |
| AddChart2 | 0,31 → 0,20 pt | 0,04 → 0,38 | 5 slobodnih oblika + 14 text box-ova → 1 grafikon |
| mešane veličine (PyMuPDF) | 0,65 → 0,65 pt | 0,34 → 0,35 | 3 preseta, 3 spojnice / 6 vezanih krajeva |
| primeri/slozen_primer.pdf | 36,77 → 1,08 pt (1,08 je postojeći pasus, isti i ranije) | 0,87 → 0,76 | 9 preseta, 7 tekstova u oblicima, 3 spojnice |

Stubovi grafikona posle povratka kroz PowerPoint: najveće odstupanje ivice 0,12 pt. Vrednosti:
python-pptx grafikon tačno (12/19/7/15 i 8/11/5/9 očitano sa ose), natpisi podataka tačno
(3,5/7,25/2/9/5,5), AddChart2 podrazumevani podaci ±0,05. Veća razlika piksela kod grafikona dolazi
od iscrtavanja teksta u grafikonu (isti položaj, drugačije zaglađivanje / nijansa boje natpisa).

### Provera u gotovoj aplikaciji

1. Napravi u PowerPoint-u slajd sa nekoliko oblika (sa tekstom), spoji ih spojnicama sa strelicama,
   dodaj stubičasti grafikon; sačuvaj kao PDF.
2. U aplikaciji: PDF → PowerPoint, „Izmenjivi“, Veličina „Automatski“ → Konvertuj.
3. U dobijenom .pptx: klik na oblik → u „Shape Format“ je pravi oblik (može „Change Shape“), tekst je u
   obliku; pomeri oblik → spojnica ga prati; klik na grafikon → „Edit Data“ prikazuje brojeve.
4. Za PDF sa stranama različite veličine probaj „Kao prva strana“, „16:9“, „A4“ i proveri Design →
   Slide Size.

## Ograničenja / otvoreno

- Oblici okrenuti za ugao (rotacija ≠ 0) i preseti van spiska ostaju slobodni oblici.
- `triangle` sa vrhom na ivici se prepoznaje kao `rtTriangle` (isti izgled).
- Zakrivljene spojnice (`curvedConnector`) i izlomljene sa više od 3 dela ostaju slobodan oblik.
- Kraj spojnice se vezuje samo ako je na tački spajanja preseta (tolerancija max(2 pt; 1,5× debljina));
  linija koja dodiruje ivicu oblika van tačke spajanja postaje spojnica bez veze na tom kraju.
- Grafikoni: samo grupisani uspravni stubovi; naslagani, vodoravni, linijski, pita i stubovi sa
  negativnim vrednostima ostaju kao ranije. Natpisi kategorija u dva reda nisu podržani.
  Vrednosti bez natpisa podataka se očitavaju sa ose (zaokružene na 2 decimale više od natpisa ose).
- Legenda ostaje na automatskom mestu PowerPoint-a uz prepoznatu ivicu (ručni okvir legende
  PowerPoint razvlači), pa kod grafikona koji nisu iz PowerPoint-a legenda može biti malo pomerena.
- `AddChart2` u testu otvara PowerPoint prozor (umanjen) jer bez prozora pada; PowerPoint je jedna
  instanca na računaru, pa ako ga drugi proces ugasi usred testa test ponavlja korak (do 3 puta).
