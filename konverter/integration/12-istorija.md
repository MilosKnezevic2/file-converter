# 12 — Istorija konverzija

Novi moduli (samo standardna biblioteka + Tkinter, bez novih zavisnosti):

| Fajl | Šta je |
|---|---|
| `konverter/history.py` | Zapis istorije u `%APPDATA%\Konverter\istorija.jsonl` (JSON Lines, jedan zapis po redu) |
| `konverter/history_window.py` | Prozor „Istorija“ (`tk.Toplevel`) |
| `konverter/tests/test_istorija.py` | Test (`py -I -X utf8 konverter\tests\test_istorija.py`; sa `--slika <png>` slika samo prozor istorije) |

## history.py — API

```python
import history
history.record(src, target, history.DONE, result=dst, mode=ppt_mode, duration=3.2)  # nikad ne baca izuzetak
history.record(src, target, history.ERROR, error="poruka", duration=1.1)
history.load(limit=None, status="all"|"ok"|"error", period="all"|"today"|"7d", text="")  # najnoviji prvi
history.search("ugovor"); history.remove([id, ...]); history.clear()
history.History(path, max_records=5000)   # isto, nad drugim fajlom (testovi)
```

- Zapis: `id` (12 hex), `ts` (epoch), `time` (ISO lokalno), `source`, `result` (samo za `done`), `source_kind` (`pdf/docx/pptx/xlsx`, iz `converter.kind_of`), `target`, `mode`, `status` (`done`/`error`/`cancelled`), `duration` (s), `error` (do 2000 znakova), `source_size`, `result_size` (bajtovi, računaju se sami). Dodatna polja (`record(..., strane="1-3", alat="spoji")`) se čuvaju kakva jesu.
- `record()` hvata sve izuzetke i loguje ih (`log.exception`) — istorija ne sme da obori konverziju. `History.add()` baca `OSError`.
- Bezbedno za više thread-ova: jedna `RLock` po fajlu, zajednička za sve `History` objekte nad istim fajlom. Upis je jedan `write` u append režimu.
- Otporno na oštećenje: neispravni redovi (prekinut upis, smeće, ne-objekat) se preskaču; ako je poslednji red prekinut, sledeći upis počinje novim redom. Zapisi bez `id` dobijaju stabilan id iz sadržaja reda.
- Skraćivanje: kad zapisa bude više od `5000 + 250`, fajl se prepisuje (privremeni fajl + `os.replace`) sa poslednjih 5000.
- Pretraga ne razlikuje velika/mala slova ni dijakritike („sasic“ nalazi „Šašić“), traži po putanji izvora i rezultata, cilju i grešci.
- „Danas“ = od ponoći, „7 dana“ = od ponoći pre 6 dana.
- Putanja se može promeniti promenljivom okruženja `KONVERTER_ISTORIJA` (čita se pri uvozu modula) — za samotest gotove aplikacije bez diranja prave istorije.

## app.pyw

### Uvoz (uz ostale uvoze posle `sys.path.insert`)

```python
import history  # noqa: E402
import history_window  # noqa: E402
from i18n import t  # noqa: E402   (ako već nije uvezen)
```

### `_work` — upis u istoriju (zameniti telo petlje od `self.dialog_message = None` do `finally`)

```python
                self.dialog_message = None
                self.started_at = t0 = time.time()
                post(("start", it, n, len(todo)))
                mode = ppt_mode if it.target == cv.PPT else None
                try:
                    dst = cv.convert(session, it.path, it.target, out_dir, ppt_mode=ppt_mode,
                                     progress=lambda d, total, it=it: post(("page", it, d, total)))
                    history.record(it.path, it.target, history.DONE, result=dst, mode=mode,
                                   duration=time.time() - t0)
                    post(("done", it, dst))
                except Exception as e:
                    if self.cancel:
                        history.record(it.path, it.target, history.CANCELLED, mode=mode, duration=time.time() - t0)
                        post(("cancelled", it))
                    else:
                        msg = self.dialog_message or str(e) or e.__class__.__name__
                        history.record(it.path, it.target, history.ERROR, mode=mode, duration=time.time() - t0,
                                       error=msg)
                        post(("error", it, msg))
                finally:
                    self.started_at = None
```

Fajlovi koji su otkazani pre nego što su počeli (`if self.cancel: post(("cancelled", it))` na vrhu petlje) se namerno **ne** upisuju.
Ako je integrisana funkcija sa lozinkom (`pdf_password.convert_with_password`) ili izborom strana, upis ide posle tog poziva isto ovako; dodatni podaci mogu kao ključne reči, npr. `strane=it.pages`.

### Dugme „Istorija“ i prečica (u `_build`, odmah posle `self.btn_clear.pack(...)`)

```python
        self.btn_history = FlatButton(bottom, t("Istorija"), self._open_history)
        self.btn_history.pack(side="right", padx=(0, px(8)))
        self.root.bind("<Control-h>", lambda e: self._open_history())
```

(Ako postoji meni iz funkcije 05, tamo dodati stavku `t("Istorija…")` sa `accelerator="Ctrl+H"` i istom komandom; dugme tada može da ostane ili da se ukloni.)

### Nove metode klase `App` (npr. posle `_open_folder`)

```python
    def _open_history(self):
        history_window.open_history(self.root, on_reconvert=self._reconvert_from_history)

    def _reconvert_from_history(self, records: list[dict]) -> int:
        """„Konvertuj ponovo“ iz istorije: izvori idu u listu sa istim ciljem."""
        if self._busy():
            return 0
        by_path = {it.path: it for it in self.items}
        added, ppt_mode = 0, None
        for rec in records:
            src = Path(rec["source"]).resolve()
            kind = cv.kind_of(src)
            if kind is None or not src.exists():
                continue
            target = rec.get("target")
            if kind != cv.PDF:
                target = cv.PDF
            elif target not in (cv.WORD, cv.PPT, cv.EXCEL):  # + cv.IMAGES ako je integrisana funkcija 08
                target = self.pdf_target
            if target == cv.PPT and rec.get("mode") in (cv.PPT_EDITABLE, cv.PPT_IMAGES):
                ppt_mode = rec["mode"]
            it = by_path.get(src)
            if it is None:
                it = Item(path=src, target=target)
                it.iid = self.tree.insert("", "end", values=self._row(it))
                self.items.append(it)
                by_path[src] = it
            else:
                it.target, it.status, it.result, it.message = target, "waiting", None, ""
                self._update_row(it)
            added += 1
        if ppt_mode and ppt_mode != self.ppt_mode:
            self.ppt_seg.select(ppt_mode)  # režim slajdova je zajednički za celu listu
        if added:
            self.status.configure(text=t("Iz istorije dodato u listu: {n}. Klikni „Konvertuj“.", n=added))
            self._refresh_buttons()
            self.root.deiconify()
            self.root.lift()
        return added
```

Napomena: cilj PDF stavke se čuva po stavci (`Item.target`), ali promena „PDF pretvori u“ posle toga (`_on_target_change`) i dalje prebacuje sve PDF stavke na novi cilj — to je postojeće ponašanje.

### CLI (u `main()`, pre `elif args:`)

```python
    elif args[:1] == ["--istorija"]:  # otvori odmah prozor istorije (i za proveru gotove aplikacije)
        root.after(300, app._open_history)
```

### `_self_test` (opciono, za proveru gotove aplikacije)

U listu koja se upisuje u log dodati broj zapisa u istoriji:

```python
        lines.append(f"ISTORIJA: {len(history.load())}")
```

i samotest pokretati sa `KONVERTER_ISTORIJA` postavljenim na privremeni fajl (vidi ispod), da ne puni pravu istoriju.

### Podešavanja

Novi ključevi u `podesavanja.json` (upisuje ih sam prozor, čitajući ceo fajl pre upisa):

| Ključ | Vrednost |
|---|---|
| `istorija_status` | `all` \| `ok` \| `error` — poslednji filter statusa |
| `istorija_period` | `all` \| `today` \| `7d` — poslednji filter perioda |
| `istorija_prozor` | `"ŠxV"` u pikselima — veličina prozora |

**Važno:** `App._save()` trenutno upisuje samo svoja 4 ključa i time briše sve ostale. Treba da spaja:

```python
    def _save(self):
        s = load_settings()
        s.update({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                  "out_mode": self.out_mode.get(), "out_dir": self.out_dir})
        save_settings(s)
```

## Drugi putevi konverzije (opciono)

Prozor alata, slike, OCR i `cli.py` mogu da upisuju u istoriju istim pozivom, npr.
`history.record(src, "pdf", history.DONE, result=dst, duration=…, alat="spoji")`. Prozor prikazuje „Izvor → Cilj“
iz `source_kind`/`target` preko `converter.TARGET_LABELS` (nepoznat cilj: velikim slovima, npr. `PNG`).

## Build (PyInstaller)

Ništa posebno: `history` i `history_window` se uvoze iz `app.pyw`, pa ih PyInstaller sam pakuje. Nema novih paketa ni podataka.
Deinstalacija (ako briše `%APPDATA%\Konverter`) briše i `istorija.jsonl`; ako se briše fajl po fajl, dodati i `istorija.jsonl`, `istorija.jsonl.tmp`.

## Prevodi (i18n_en)

Tekstovi u `history_window.py` za engleski katalog:
`Istorija konverzija`, `Istorija`, `Ranije konverzije. Dvoklik otvara fajl, desni klik nudi još opcija.`,
`Pretraži po imenu fajla, fascikli ili grešci…`, `Prikaži:`, `Period:`, `Sve`, `Uspešne`, `Greške`, `Danas`, `7 dana`,
`VREME`, `FAJL`, `KONVERZIJA`, `STATUS`, `TRAJANJE`, `Zatvori`, `Obriši istoriju`, `Otvori`, `Prikaži u fascikli`,
`Konvertuj ponovo`, `Ukloni iz istorije`, `danas {hm}`, `juče {hm}`, `(slike)`, `Fajl više ne postoji`, `Gotovo`, `Greška`,
`Otkazano`, `Zapisa: {n}`, `Prikazano {shown} od {n} zapisa`, `Izabrano: {n}`, `Izvor`, `Rezultat`,
`{label} više ne postoji: {path}`, `Greška: {err}`, `Konvertovano: {time}   ·   trajanje: {d}`,
`Istorija je prazna. Ovde će se pojaviti fajlovi koje konvertuješ.`, `Nema konverzija za izabrani filter.`,
`Istorija ne može da se pročita: {err}`, `Fajl više ne postoji: {name}`, `Fajl ne može da se otvori: {err}`,
`Ni fajl ni njegova fascikla više ne postoje.`, `Originalni fajl više ne postoji, pa ne može ponovo da se konvertuje.`,
`Fajlovi ne mogu da se dodaju: {err}`, `Dodato u listu za konverziju: {n}`,
`Ništa nije dodato: fajlovi su već na listi ili konverzija još traje.`, `Istorija ne može da se izmeni: {err}`,
`Uklonjeno iz istorije: {n}`, `Obrisati celu istoriju? Broj zapisa: {n}.\n\nKonvertovani fajlovi ostaju gde jesu; briše se samo spisak.`,
`Istorija ne može da se obriše: {err}`, `Istorija je obrisana.`, a iz `app.pyw` isečaka: `Istorija`, `Istorija…`,
`Iz istorije dodato u listu: {n}. Klikni „Konvertuj“.`

## Ponašanje prozora

- Kolone: vreme („danas 14:32“, „juče 09:10“, inače datum), fajl, konverzija („PDF → PowerPoint (slike)“), status, trajanje.
- Boje kao u glavnoj listi: uspešne zeleno, greške crveno, otkazane sivo; uspešna konverzija čiji rezultat više ne postoji je siva sa statusom „Fajl više ne postoji“.
- Ispod tabele: pune putanje izvora i rezultata sa veličinama, vreme i trajanje; crveno ako izvor/rezultat više ne postoji i ceo tekst greške.
- Dvoklik / Enter: otvara rezultat (za grešku i otkazano: izvor); ako fajla nema, poruka u dnu prozora.
- Desni klik (i Shift+F10 / taster Menu): Otvori, Prikaži u fascikli (ako fajla nema, otvara fasciklu), Konvertuj ponovo (samo zapisi čiji izvor postoji; poziva `on_reconvert`), Ukloni iz istorije (radi i za više izabranih redova; i taster Delete).
- „Obriši istoriju“ pita za potvrdu; fajlovi se ne diraju.
- Pretraga (Ctrl+F, Esc briše) i filteri se primenjuju odmah; prozor se sam osvežava kad se istorija promeni (provera na 1,5 s), uz čuvanje izbora.
- `open_history()` ne otvara drugi prozor ako je jedan već otvoren — samo ga podigne.

## Provera u gotovoj aplikaciji

1. Konvertuj nekoliko fajlova (bar jedan sa greškom, npr. PDF bez tabela → Excel), klikni „Istorija“ (ili Ctrl+H): svi su tu, sa trajanjem i statusom.
2. Ostavi prozor istorije otvoren i pokreni novu konverziju: red se pojavljuje sam u roku od ~2 s.
3. Obriši jedan rezultat u Exploreru: red postaje siv („Fajl više ne postoji“), dvoklik javlja da fajla nema, „Prikaži u fascikli“ otvara fasciklu.
4. Desni klik → „Konvertuj ponovo“: fajl je u glavnoj listi sa istim ciljem (i istim režimom slajdova).
5. Pretraga „sasic“ nalazi „Šašić.pdf“; filteri Greške / Danas / 7 dana.
6. Zatvori i ponovo otvori: filteri i veličina prozora su zapamćeni.
7. Samotest bez diranja prave istorije:
   ```powershell
   $env:KONVERTER_ISTORIJA = "$env:TEMP\kf_ist\istorija.jsonl"
   & "$env:LOCALAPPDATA\Programs\Konverter fajlova\Konverter fajlova.exe" --samotest $env:TEMP\kf_ist\log.txt docx a.pdf b.docx
   Get-Content $env:TEMP\kf_ist\istorija.jsonl   # po jedan red za svaki fajl
   ```

## Ograničenja

- Brava je samo unutar jednog procesa. Dva procesa (npr. aplikacija i `cli.py`) mogu da dopisuju istovremeno bez problema, ali ako jedan u tom trenutku skraćuje/briše/uklanja zapise, red koji drugi upravo dopisuje može da se izgubi.
- Upis jednog zapisa traje ~10 ms (Windows Defender skenira fajl pri otvaranju) — zanemarljivo uz konverziju.
- Sa punih 5000 zapisa otvaranje prozora traje ~1–2 s, a osvežavanje ~0,5 s (čitanje celog fajla i provera postojanja svakog fajla); prikazuju se svi zapisi, bez stranica.
- „Konvertuj ponovo“ koristi trenutnu fasciklu za čuvanje i zajednički režim slajdova (menja ga na režim iz istorije), ne posebno po fajlu.
