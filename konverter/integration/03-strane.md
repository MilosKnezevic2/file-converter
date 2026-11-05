# 03 — Izbor strana

Korisnik može da konvertuje samo deo dokumenta: „1-5, 8, 10-“. Jedno polje „Strane:“ važi za
sve fajlove u listi, a svaki fajl može da dobije svoje strane u novoj koloni „STRANE“.

Novi fajlovi (gotovi, ništa u njima ne treba menjati):

| Fajl | Sadržaj |
|---|---|
| `konverter/page_range.py` | parser opsega i isecanje PDF-a (PyMuPDF) |
| `konverter/page_range_ui.py` | `PagesField` (polje sa proverom uživo), `PagesCellEditor` (izmena kolone u listi) |
| `konverter/tests/test_strane.py` | testovi; `--office` dodaje proveru preko Word/PowerPoint/Excel-a |

## API — `page_range.py`

| Funkcija | Šta radi |
|---|---|
| `parse_range(text, page_count) -> list[int]` | **Indeksi od 0**, sortirani, bez duplikata. `""`, `None`, `"sve"`, `"all"`, `"*"` = sve strane. Podržava `5`, `1-5`, `-3` (do 3), `10-` (do kraja), razmake, `,` i `;`, crtice `- – —`. Greške: `PageRangeError` (podklasa `ValueError`) sa porukom kroz `t()`. |
| `parse_spec(text)` | Samo sintaksa, bez broja strana (za Office fajlove pre konverzije). `None` = sve. |
| `check(text, page_count=None) -> str \| None` | Poruka o grešci za UI ili `None`. Bez `page_count` proverava samo sintaksu. |
| `is_all(text)`, `format_range([0,1,2,7]) -> "1-3, 8"`, `normalize("8,1-3") -> "1-3, 8"` | Za prikaz u listi (`normalize("sve") == ""`). |
| `pdf_page_count(pdf) -> int` | Brzo (PyMuPDF otvara lenjo). |
| `extract_pages(pdf, pages, dst) -> Path` | `doc.select(pages)` + `garbage=3, deflate`. `dst` sme biti isti fajl kao `pdf`. Obeleživači (TOC) i linkovi ka zadržanim stranama ostaju i prenumerišu se, linkovi ka izbačenim stranama nestaju, URI linkovi ostaju. PDF se čita kao bajtovi, pa radi sa putanjama > 260 znakova i ne zaključava fajl. |
| `trim_pdf(pdf, text) -> Path` | Office → PDF: iseca gotov PDF na istom mestu. Za „sve“ ne radi ništa. |
| `selected_copy(src, text)` | Context manager za PDF → Word/PPT/Excel: privremeni PDF samo sa izabranim stranama u `%TEMP%\kf_str_*` (briše se na izlazu). Za „sve“ daje sam `src`. |

Poruke grešaka (ključevi za `i18n`): „„{part}“ nije broj strane ni opseg. Primer: 1-5, 8, 10-“,
„Opseg „{part}“ je obrnut. Napiši „{b}-{a}“.“, „Strane se broje od 1.“,
„Strana {n} ne postoji, poslednja je {count}.“, „Upiši strane, npr. 1-5, 8, 10-“,
„Nije izabrana nijedna strana.“, „PDF je zaštićen lozinkom.“, „Ne mogu da otvorim PDF: {err}“.
Iz UI-ja: „Strane:“, „sve“, „npr. 1-5, 8, 10-“, „izabrano: {k} od {n}“, „Izaberi strane…“,
„Sve strane“, „Enter potvrđuje, Esc odustaje“, „STRANE“.

Brojevi strana **uvek znače strane PDF-a**: za Word/PowerPoint/Excel to su strane PDF-a koji
nastaje konverzijom. Kod PowerPoint-a se skriveni slajdovi ne izvoze, pa „strana 3“ nije nužno
„slajd 3“ (vidi tabelu ispod) — tako i treba, jer korisnik broji ono što vidi u rezultatu.

## Office → PDF: kako izvesti samo neke strane (isprobano)

Provereno na ovom računaru (Microsoft 365, ARM64), vidi `test_office()` u testu:

| Program | Direktno iz Office-a | Napomena |
|---|---|---|
| Word | `doc.ExportAsFixedFormat(..., Range=3, From=2, To=3)` (`wdExportFromTo`) | Radi, i sa imenovanim argumentima. Samo **jedan neprekidan** opseg; „-3“ i „10-“ traže broj strana unapred (`doc.ComputeStatistics(2)`), nepovezani opsezi traže ceo izvoz pa isecanje. |
| PowerPoint | `r = pres.PrintOptions.Ranges.Add(2, 4)`; `pres.ExportAsFixedFormat(path, 2, 1, 0, 1, 1, 0, r, 4)` (`ppPrintSlideRange`) | Radi. Brojevi su **brojevi slajdova**, a skriveni slajdovi se preskaču — ista „strana“ znači drugo nego u `SaveAs(…, 32)` koji koristi `converter.ppt_to_pdf`. |
| Excel | `wb.ExportAsFixedFormat(0, path, 0, True, False, 2, 3)` | `From`/`To` rade **samo pozicijski**; sa imenovanim `From=`/`To=` Excel ih (preko pywin32 dinamičkog poziva) tiho ignoriše i izveze sve. Strane se broje kroz sve listove redom. |

**Preporuka: uvek konvertuj ceo dokument u PDF, pa `trim_pdf`.** Jedan put za sva tri programa,
radi sa nepovezanim i otvorenim opsezima, broj strana je tačno poznat pa greška „Strana 12 ne
postoji, poslednja je 8.“ ima smisla, a numeracija se poklapa sa onim što korisnik vidi u PDF-u.
Cena je samo vreme izvoza ostalih strana (Word/PowerPoint/Excel izvoz je brz u odnosu na
pokretanje Office-a). Direktan izvoz iz Office-a ima smisla tek kao kasnija optimizacija za vrlo
velike Word dokumente sa jednim zatvorenim opsegom.

## converter.py

`convert()` dobija parametar `pages`. Izmena je isprobana na kopiji `converter.py` (PDF → Word,
PDF → PowerPoint oba režima, PDF → Excel, Word → PDF, pogrešan opseg) i radi.

Potpis:

```python
def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, pages: str | None = None) -> Path:
```

Ceo blok `try:` … `pdf_to_excel(src, dst, progress=progress)` zameniti sa (deo `except` ostaje isti):

```python
    import page_range

    try:
        if target == PDF:
            fn = {WORD: word_to_pdf, PPT: ppt_to_pdf, EXCEL: excel_to_pdf}[kind]
            _via_temp_copy(session, fn, src, dst)
            page_range.trim_pdf(dst, pages)
        else:
            with page_range.selected_copy(src, pages) as part:
                if target == WORD:
                    _via_temp_copy(session, pdf_to_word, part, dst)
                elif target == PPT and ppt_mode == PPT_IMAGES:
                    pdf_to_ppt(part, dst, progress=progress)
                elif target == PPT:
                    import pdf_pptx

                    pdf_pptx.convert(part, dst, progress=progress)
                elif target == EXCEL:
                    pdf_to_excel(part, dst, progress=progress)
```

`PageRangeError` je `ValueError`, pa ga postojeći `except Exception` pretvara u
`ConversionError` sa istom porukom i briše nedovršen `dst`. Kod PDF izvora greška u opsegu
izlazi odmah, pre bilo kakve konverzije. Napredak („Strana 2 od 3…“) se tada broji samo po
izabranim stranama.

Ime izlaznog fajla ostaje `<ime>.<cilj>` (bez dodatka „str. 1-3“); ako se želi dodatak, to je
jedna linija oko `dst = unique_path(...)`.

Ako se integriše i funkcija 08 (slike): `images.parse_pages` radi isto što i `parse_range`
(samo vraća brojeve od 1); može se zameniti sa `[i + 1 for i in page_range.parse_range(text, n)]`
da poruke o greškama budu iste.

## app.pyw

### Uvoz i `Item`

```python
import page_range as pr  # noqa: E402
from i18n import t  # noqa: E402
from page_range_ui import PagesCellEditor, PagesField  # noqa: E402
```

```python
@dataclass
class Item:
    path: Path
    target: str
    iid: str = ""
    status: str = "waiting"   # waiting | working | done | error | cancelled
    result: Path | None = None
    message: str = ""
    pages: str = ""               # "" = sve strane
    pages_custom: bool = False    # zadato za ovaj fajl (desni klik / dvoklik), ne prati opšte polje
    page_count: int | None = None # poznat samo za PDF
```

### Polje „Strane:“

Stavlja se u red „Sačuvaj:“ desno, jer je gornji red sa „PDF pretvori u“ + „Slajdovi“ pun na
minimalnoj širini prozora. U `_build`, posle `self._update_out_label()`:

```python
        self.pages_field = PagesField(out, on_change=self._on_pages_change)
        self.pages_field.pack(side="right")
```

Poruka greške/opisa se ispisuje desno od polja (crveno: „Opseg „5-3“ je obrnut. Napiši „3-5“.“,
sivo: „izabrano: 9 od 12“ kad je u listi tačno jedan PDF — vidi `set_page_count` ispod).

### Kolona „STRANE“ u listi

```python
        self.tree = ttk.Treeview(card, columns=("file", "conv", "pages", "status"), show="headings",
                                 style="K.Treeview", selectmode="extended", height=4)
        ...
        self.tree.heading("pages", text=t("STRANE"), anchor="w")
        self.tree.column("pages", width=px(90), anchor="w", stretch=False)
```

Liniju `self.tree.bind("<Double-1>", self._open_selected)` **obrisati** i umesto nje:

```python
        self.pages_editor = PagesCellEditor(
            self.tree, "pages",
            get=lambda iid: (self._item(iid).pages, self._item(iid).page_count),
            set=self._set_item_pages,
            on_other_double=self._open_selected,
            can_edit=lambda iid: not self._busy(),
        )
```

Kako izgleda: kolona prikazuje „sve“ ili „1-3, 8“. **Dvoklik na ćeliju „STRANE“** (ili F2) otvara
polje za unos direktno u ćeliji, sa crvenim okvirom i porukom ispod ćelije dok je unos pogrešan
(proverava i broj strana tog PDF-a); Enter potvrđuje, Esc odustaje, klik van polja čuva ako je
ispravno. Dvoklik bilo gde drugde u redu i dalje otvara fajl. **Desni klik** na red daje meni
„Izaberi strane…“ / „Sve strane“. Ako je izabrano više redova, vrednost važi za sve njih (i
proverava se za svaki).

### Metode

```python
    def _item(self, iid: str) -> Item:
        return next(i for i in self.items if i.iid == iid)

    def _set_item_pages(self, iid: str, text: str):
        it = self._item(iid)
        it.pages, it.pages_custom = text, True
        if it.status != "working":
            it.status, it.result, it.message = "waiting", None, ""
        self._update_row(it)
        self._refresh_buttons()

    def _on_pages_change(self, text: str, ok: bool):
        if not ok:
            return  # zadržava se poslednja ispravna vrednost; polje već pokazuje grešku
        text = pr.normalize(text)
        for it in self.items:
            if not it.pages_custom and it.pages != text and it.status != "working":
                it.pages, it.status, it.result, it.message = text, "waiting", None, ""
                self._update_row(it)
        self._refresh_buttons()
```

U `_add_paths`, pri pravljenju stavke:

```python
                it = Item(path=f, target=target)
                if self.pages_field.ok:
                    it.pages = pr.normalize(self.pages_field.get())
                if cv.kind_of(f) == cv.PDF:
                    try:
                        it.page_count = pr.pdf_page_count(f)
                    except pr.PageRangeError:
                        pass  # konverzija će prijaviti pravu grešku
```

i na kraju `_add_paths` (i `_remove_selected`/`_clear`), da opis „izabrano: k od n“ ima smisla:

```python
        counts = {i.page_count for i in self.items}
        self.pages_field.set_page_count(counts.pop() if len(counts) == 1 else None)
```

U `_row` vratiti 4 vrednosti: `return (it.path.name, conv, it.pages or t("sve"), status)`.

U `_refresh_buttons`: `self.pages_field.set_enabled(not busy)`.

U `_start_or_cancel`, posle provere `out_dir`, a pre resetovanja statusa — PDF-ovi kojima opseg
ne odgovara dobijaju grešku odmah, bez pokretanja Office-a:

```python
        for it in todo:
            err = pr.check(it.pages, it.page_count)
            if err:
                it.status, it.message = "error", err
                self._update_row(it)
        todo = [i for i in todo if i.status != "error"]
        if not todo:
            self._finished()
            return
```

(i postojeću petlju `for it in todo: it.status, it.message, it.result = "waiting", "", None` ostaviti posle toga.)

U `_work`, poziv konverzije:

```python
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode, pages=it.pages,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)))
```

Za Office fajlove broj strana nije poznat pre konverzije, pa se tu proverava samo sintaksa; „Strana
9 ne postoji, poslednja je 5.“ dolazi kao greška reda posle izvoza.

### Podešavanja

**Nema novih ključeva.** Izbor strana se namerno ne pamti između pokretanja: zaboravljeno „1-3“
bi tiho skraćivalo dokumente sledeći put. Ako se ipak poželi, ključ bi bio `strane_opste`.

### Samotest (CLI)

Proširenje skrivenog režima: `--samotest <log> <docx|pptx|xlsx> [--strane "1-3, 5"] fajlovi…`

```python
def _self_test(root, app, log: Path, target: str, files: list[str]):
    if files[:1] == ["--strane"]:
        app.pages_field.set(files[1])
        files = files[2:]
    app.segment.select(target)
    app._add_paths(files)
    ...
```

i u liniji loga dodati strane: `f"{it.path.name} [{it.pages or 'sve'}] -> {it.status} ..."`.

## Build

Ništa posebno: `page_range` i `page_range_ui` se uvoze iz `app.pyw`, pa ih PyInstaller sam
pokupi; PyMuPDF je već u paketu. Nove zavisnosti: nema.

## Testiranje

Automatski:

```
py -I -X utf8 konverter\tests\test_strane.py            # parser, PDF, UI (skriveni Tk) — ~2 s
py -I -X utf8 konverter\tests\test_strane.py --office   # + Word/PowerPoint/Excel — ~1 min
```

Ručni pregled komponenti bez aplikacije: `py konverter\page_range_ui.py`.

U gotovoj aplikaciji:
1. Prevuci PDF od 10+ strana, u „Strane:“ upiši `2-3, 9-` → Word. Rezultat ima strane 2, 3, 9, 10…; obeleživači iz PDF-a ostaju samo za te strane.
2. Upiši `5-3` → crveni okvir i „Opseg „5-3“ je obrnut. Napiši „3-5“.“; lista zadržava staru vrednost.
3. Dvoklik na ćeliju STRANE jednog reda, upiši `99` → crveno ispod ćelije; Esc. Dvoklik na ime fajla i dalje otvara fajl.
4. Desni klik na Word fajl → „Izaberi strane…“ → `1` → Konvertuj: PDF ima samo prvu stranu.
5. Excel fajl sa strane `50` (a ima manje) → red sa greškom „Strana 50 ne postoji, poslednja je N.“
6. Samotest: `py -I -X utf8 konverter\app.pyw --samotest log.txt docx --strane 1-2 a.pdf b.docx`.

## Ograničenja

- PDF → Excel: listovi se zovu po stranama **isečenog** PDF-a („Strana 1“ za izabranu stranu 3). Za tačne nazive `pdf_to_excel` bi trebalo da primi stvarne brojeve strana (npr. parametar `page_numbers`).
- PDF → Word ide preko isečenog PDF-a; Word tada ne vidi ostale strane, pa nastavak tabele/pasusa sa izbačene strane počinje „od sredine“ — očekivano.
- `select()` čuva strukturne oznake (tagged PDF) koliko MuPDF ume; pristupačnost isečenog PDF-a nije posebno proveravana.
- PDF zaštićen lozinkom za otvaranje: „PDF je zaštićen lozinkom.“ (isto kao ostatak aplikacije).
