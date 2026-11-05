# 04 — Pregled pre i posle

Novi modul: `konverter/preview.py`. Test: `py -I -X utf8 konverter\tests\test_pregled.py [--slike <fascikla>]`
(sa `--slike` čuva snimke samo prozora pregleda; `$env:KF_DEBUG=1` ispisuje trajanja). Nema novih zavisnosti.

## Šta radi

- `preview.open_preview(parent, src_path, result_path=None) -> PreviewWindow` otvara Toplevel „Pregled“:
  levo **ORIGINAL**, desno **REZULTAT** (samo jedno okno ako rezultat ne postoji ili je `None`).
  Isti par već otvoren → prozor samo izlazi napred.
- Sinhronizovano listanje: dugmad ‹ ›, polje „Strana [n] / N“, ←/→, PgUp/PgDn, Home/End, klik na sličicu,
  točkić (na kraju strane još jedan zarez prelazi na sledeću; nazad počinje od dna prethodne). Ako jedan
  dokument ima manje strana, to okno piše „Ovaj dokument nema stranu 4. Ukupno strana: 3.“.
  Pomeranje (točkić, trake, prevlačenje mišem) je takođe sinhronizovano između okana.
- Zum: „Cela strana“ (podrazumevano) / „Prilagodi širini“ / „100%“ (prava veličina, uz 150% skaliranje),
  − i + dugmad, Ctrl+točkić, Ctrl+plus/minus, Ctrl+0 (cela strana), Ctrl+1 (100%). Opseg 25–400%.
- Sličice strana levo (crtaju se samo vidljive), označena trenutna strana.
- Dugmad „Prikaži u fascikli“ (rezultat, ili original ako rezultata nema), „Otvori original“, „Otvori rezultat“.
  Esc i razmak zatvaraju prozor (razmak = „Quick Look“: razmak otvara, razmak zatvara).
- PDF crta pypdfium2 u **jednom** pozadinskom thread-u (pdfium nije thread-safe) sa LRU kešom (200 MB po
  prozoru) i unapred crta susedne strane. Noviji zahtev za isto okno poništava stariji, pa brzo listanje ne pravi red.
- Word/PowerPoint/Excel (izvor ili rezultat): poseban thread sa **sopstvenom** `cv.OfficeSession` (CoInitialize u
  tom thread-u) zove `cv.convert(session, fajl, cv.PDF, out_dir=<temp>)`. Dok traje, okno piše „Pripremam
  pregled… Word pravi privremeni PDF (12 s).“ sa trakom napretka; druga strana se već vidi. Isti watchdog kao u
  app.pyw (skriveni Office dijalog posle 8 s → `cv.explain_dialog`, prekid posle 5 min).
  Privremeni PDF-ovi su u `%TEMP%\kf_pregled_*` i keširani po (putanja, mtime, veličina) do izlaska — drugo
  otvaranje istog fajla je trenutno. Brišu se u `close_all()` i `atexit`.
- PowerPoint ima samo jednu instancu: ako je radio pre pregleda (npr. glavna konverzija), pregled ga **ne gasi**
  na kraju, samo otpušta vezu (`preview._end_session`).
- Zatvaranje prozora dok Office još radi: Office sam završi (rezultat ostaje u kešu) i zatvori se.
  `close_all()` (izlaz iz aplikacije) ih gasi preko `session.kill_all()`.
- Tamni režim (#13): boje se čitaju iz `C` (`canvas`, `shadow`, `outline`, `trough`, sa svetlim rezervnim
  vrednostima); ako je aplikacija uvezla `theme`, prozor se prijavi `theme.add_listener` i prebojava se odmah.
- Svi tekstovi idu kroz `t()`.

## Predlog UX-a u glavnom prozoru

- **Dvoklik na red → Pregled** (umesto otvaranja fajla). Razlog: pregled je unutar aplikacije, trenutan za PDF,
  pokazuje i original i rezultat jedan pored drugog, a „Otvori rezultat“ je jedan klik dalje (i Enter).
  Otvaranje Worda/PowerPointa za svaku proveru je sporo i ostavlja prozore za sobom.
- **Enter → otvori fajl** (staro ponašanje dvoklika ostaje na tastaturi).
- **Razmak → Pregled** (već predviđeno u `shortcuts.py`, akcija `preview` → `App._preview_selected`).
- **Dugme „Pregled“** u donjem redu, aktivno kad je izabran red.
- Ako #03 (strane) daje meni na desni klik, dodati i stavku „Pregled“.

## app.pyw

1. Uvoz (pored ostalih):

```python
import preview  # noqa: E402
```

   (`from i18n import t` ako app.pyw još nema — dodaje ga #14.)

2. `_build`, donji red — dugme posle „Otvori fasciklu“ (pakuje se zdesna, pa stoji levo od njega):

```python
        self.btn_preview = FlatButton(bottom, t("Pregled"), self._preview_selected)
        self.btn_preview.pack(side="right", padx=(0, px(8)))
```

3. `_build`, veze za listu — liniju `self.tree.bind("<Double-1>", self._open_selected)` zameniti sa:

```python
        self.tree.bind("<Double-1>", self._preview_selected)
        self.tree.bind("<Return>", self._open_selected)
        self.tree.bind("<KP_Enter>", self._open_selected)
```

   Ako je #03 već zamenio dvoklik sa `PagesCellEditor(...)`, tamo samo `on_other_double=self._preview_selected`
   (i i dalje dodati `<Return>`/`<KP_Enter>` veze). Razmak: ako #13 (`shortcuts.py`) nije integrisan, dodati
   `self.tree.bind("<space>", self._preview_selected)`.

4. Nova metoda u `App`:

```python
    def _preview_selected(self, _=None):
        it = self._selected_item()
        if it is not None:
            result = it.result if it.status == "done" and it.result and it.result.exists() else None
            preview.open_preview(self.root, it.path, result)
        return "break"
```

5. `_refresh_buttons` (na kraju) i `_show_detail` (na kraju) — dugme prati izbor:

```python
        self.btn_preview.set_enabled(self._selected_item() is not None)
```

6. Tekstovi koji pominju dvoklik:
   - `_show_detail`: `f"Sačuvano: {it.result}   (dvoklik otvara fajl)"` →
     `t("Sačuvano: {path}   (dvoklik: pregled, Enter: otvori fajl)", path=it.result)`
   - `_finished`: `"Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl."` →
     `t("Gotovo! Konvertovano: {done}. Dvoklik na red otvara pregled.", done=done)`

7. `_on_close` — pre `self.root.destroy()`:

```python
        preview.close_all()
```

8. `_save` mora da **spaja** sa postojećim podešavanjima (isto traže #07/#12/#13/#14/#18), inače briše
   `pregled_*` ključeve:

```python
    def _save(self):
        s = load_settings()
        s.update({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                  "out_mode": self.out_mode.get(), "out_dir": self.out_dir})
        save_settings(s)
```

9. (Opciono) CLI za proveru zapakovane aplikacije — u `main()`, pored `--samotest`:

```python
    elif args[:1] == ["--pregled"]:  # --pregled <original> [rezultat]: samo prozor pregleda
        root.after(300, lambda: preview.open_preview(root, args[1], args[2] if len(args) > 2 else None))
```

## converter.py (preporuke, pregled radi i bez njih)

1. **Zajednički lock za pdfium.** pdfium nije thread-safe, a `pdf_to_ppt` (PDF → PowerPoint „Kao slike“) crta
   pypdfium2-om u radnom thread-u dok pregled može da crta u svom. Pregled sam uzima `cv.PDFIUM_LOCK` ako postoji:

```python
import threading
PDFIUM_LOCK = threading.RLock()   # pypdfium2 iz više thread-ova (pregled, konverzija)
```

   i u `pdf_to_ppt` obmotati rad sa stranom (ne celu petlju, da pregled ne čeka ceo dokument):

```python
        for i in range(n):
            with PDFIUM_LOCK:
                page = pdf[i]
                pw, ph = page.get_size()
                image = page.render(scale=dpi / 72).to_pil()
                text = page.get_textpage().get_text_range().strip()
                page.close()
            ...
```

   (isto i oko `_open_pdf(...)`, `pdf[0].get_size()` i `pdf.close()`).

2. **Word → PDF je ovde vrlo spor (50–115 s za dokument od 2 strane).** Izmereno: `Documents.Open` 0,1 s,
   a `ExportAsFixedFormat` i `SaveAs2(FileFormat=17)` po 70–115 s (i sa `OptimizeFor=1`). Podrazumevani štampač je
   mrežni EPSON; najverovatnije je isti uzrok kao kod Excela (Word čeka štampač zbog prelamanja strana). Nije
   provereno jer bi trebalo menjati podrazumevani štampač. Ovo usporava i glavnu konverziju Word → PDF i pregled
   .docx rezultata. Predlog: u `word_to_pdf` probati isti trik kao `_with_pdf_printer` (Word `ActivePrinter` na
   „Microsoft Print to PDF“, pa vratiti podrazumevani štampač). U jednom kasnijem pokretanju isti test je trajao
   samo nekoliko sekundi, pa zavisi od stanja štampača.

3. PowerPoint je jedna instanca za sve `DispatchEx` pozive: `OfficeSession.__exit__` glavne konverzije poziva
   `Quit()` i kad se zakačio na PowerPoint koji je pokrenuo neko drugi (npr. pregled .pptx dok traje konverzija).
   Predlog: ista provera kao `preview._end_session` (ne gasiti PowerPoint kad `self._pids["PowerPoint"]` prazan).

## Podešavanja (`podesavanja.json`)

| ključ | vrednosti |
|---|---|
| `pregled_zoom` | `"page"` (podrazumevano) / `"width"` / `"100"` — proizvoljan zum se ne pamti |
| `pregled_geometry` | Tk geometrija prozora, npr. `"1920x1290+160+44"` (proverava se da je na ekranu) |
| `pregled_maximized` | `true` / `false` |

Pregled čita i upisuje preko `load_settings()` + izmena + `save_settings()`, ne briše tuđe ključeve.

## Build (PyInstaller)

Ništa novo: pypdfium2 i Pillow su već uključeni. `PIL.ImageTk` se uvozi unutar funkcija; ako ga PyInstaller
ipak ne pokupi (greška „No module named PIL.ImageTk“ pri otvaranju pregleda), dodati `--hidden-import PIL.ImageTk`.
`preview.py` dodati u listu modula ako build skripta nabraja fajlove.

## Provera u gotovoj aplikaciji

1. Prevuci PDF, izaberi Word, Konvertuj. Dvoklik na red → „Pregled“: levo PDF odmah, desno „Pripremam pregled…
   Word pravi privremeni PDF (n s).“ dok Word radi, pa .docx strane. Prozor se sve vreme pomera i lista.
2. ←/→, PgDn, upiši broj strane + Enter, klik na sličicu — obe strane prate. Točkić do dna strane + još jedan
   zarez → sledeća strana.
3. „100%“ → trake za pomeranje; Ctrl+točkić menja procenat; „Prilagodi širini“ → bez vodoravne trake.
4. Esc ili razmak zatvara; razmak na redu u listi ponovo otvara (drugi put .docx je trenutno — keš).
5. Red sa .pptx fajlom koji još nije konvertovan → razmak → samo ORIGINAL (PowerPoint priprema).
6. Rezultat obrisan u Exploreru → pregled pokazuje samo original. Original obrisan → „Fajl više ne postoji.“
7. Zatvori aplikaciju dok pregled još priprema .docx → u Task Manager-u ne ostaje WINWORD.EXE koji je pokrenuo pregled.
8. Iz komandne linije (ako je dodat 9. korak): `"Konverter fajlova.exe" --pregled a.pdf a.docx`.
