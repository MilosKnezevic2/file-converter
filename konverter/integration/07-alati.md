# #07 PDF alati — integracija

Novi fajlovi (ne menjaju ničije postojeće fajlove):

- `konverter/pdf_tools.py` — logika (PyMuPDF): `merge`, `split_every`, `split_ranges`, `extract`,
  `delete_pages`, `rotate_pages`, `reorder`, `rebuild`, `compress`, plus `parse_ranges`, `parse_pages`,
  `page_count`, `human_size`, `thumbnail_png`, `unique_path`, izuzeci `ToolError` i `Cancelled`.
- `konverter/tools_window.py` — Toplevel „PDF alati“ (levi meni: Spoji, Podeli, Strane, Smanji veličinu),
  `open_tools()`, `register_tool()`, `ToolsWindow.add_tool()`, `main()` za samostalno pokretanje.
- `konverter/tests/test_alati.py` — `py -I -X utf8 konverter\tests\test_alati.py` → „OK“.

Strane se u celom `pdf_tools` API-ju broje **od 1**. Sve funkcije čuvaju u privremeni fajl pored
cilja pa ga preimenuju (radi i `src == dst`; fajl se otvara iz memorije, pa nije zaključan).
`progress(urađeno, ukupno)`: ako baci izuzetak (npr. `Cancelled`), posao se prekida.

Nove zavisnosti: **nema** (PyMuPDF i Pillow su već instalirani; Pillow dolazi uz pdfplumber).

---

## 1. app.pyw

### 1a. Dugme „PDF alati“ u donjoj traci

U `App._build()`, odmah posle reda `self.btn_clear.pack(side="right", padx=(0, px(8)))`:

```python
        self.btn_tools = FlatButton(bottom, t("PDF alati"), self._open_tools)
        self.btn_tools.pack(side="right", padx=(0, px(8)))
```

(ako `app.pyw` još nema `from i18n import t`, dodati ga uz ostale importe).

Nova metoda u klasi `App` (npr. posle `_open_folder`):

```python
    def _open_tools(self):
        """PDF alati; izabrani (ili svi) PDF-ovi iz liste idu u prozor."""
        import tools_window

        sel = set(self.tree.selection())
        pdfs = [i.path for i in self.items if cv.kind_of(i.path) == cv.PDF and (not sel or i.iid in sel)]
        tools_window.open_tools(self.root, pdfs)
```

`open_tools` sam bira karticu: jedan PDF → „Strane“, više → „Spoji“, bez fajlova → poslednja korišćena.
Prozor je jedan (drugi poziv ga samo podigne i doda fajlove).

### 1b. `App._save()` ne sme da briše tuđe ključeve (OBAVEZNO)

Sadašnji `_save()` prepisuje ceo `podesavanja.json` samo sa svoja 4 ključa, pa bi brisao `alati_*`
(i ključeve drugih funkcija). Zameniti telo sa:

```python
    def _save(self):
        s = load_settings()
        s.update({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                  "out_mode": self.out_mode.get(), "out_dir": self.out_dir})
        save_settings(s)
```

### 1c. CLI: `--alati [fajlovi…]` (za prečicu / meni u Exploreru „PDF alati“)

U `main()`, u grananju posle `--samotest`, pre `elif args:`:

```python
    elif args[:1] == ["--alati"]:  # samo prozor PDF alata, bez glavnog prozora
        import tools_window

        root.withdraw()
        win = tools_window.open_tools(root, args[1:])
        win.bind("<Destroy>", lambda e: e.widget is win and root.destroy())
```

Napomena: `App(root)` se i dalje pravi (samo se ne vidi); ako to smeta, preseliti grananje pre
`app = App(root)`. Isto ponašanje ima i `py konverter\tools_window.py [fajlovi…]`.

## 2. converter.py

Nema izmena. Alati ne koriste Office COM.

## 3. Kartice drugih funkcija (#16: vodeni žig, brojevi strana, zaštita)

Bez menjanja `tools_window.py`:

```python
import tools_window
from i18n import t

class WatermarkTool(tk.Frame):
    def __init__(self, parent, win: tools_window.ToolsWindow):
        super().__init__(parent, bg=C["bg"])
        tools_window.heading(self, t("Vodeni žig"), t("…"))
        tools_window.DropZone(self, win, t("Prevuci PDF-ove ovde"), self.add_files, height=72).pack(fill="x")
        ...
    def add_files(self, paths): ...          # opciono: prozor ga zove kad mu se proslede fajlovi
    def can_close(self) -> bool: ...         # opciono: pitanje pre zatvaranja

tools_window.register_tool("zig", t("Vodeni žig"), WatermarkTool, icon="")   # pre open_tools
# ili na već otvorenom prozoru: win.add_tool("zig", t("Vodeni žig"), WatermarkTool)
```

Mesto registracije: npr. na dnu `app.pyw` pre `main()` ili u modulu #16 (koji `app.pyw` importuje).
Kartice se dodaju u levi meni redom posle ugrađenih; frame se pravi tek kad se kartica prvi put otvori.

Šta kartica dobija preko `win`:

| API | Opis |
|---|---|
| `win.run(work, on_done=None, label=None, on_error=None) -> bool` | `work(job)` u pozadinskom thread-u; `on_done(rezultat)`/`on_error(e)` u glavnom. `False` ako već radi drugi posao. `ToolError` → poruka u statusu, `Cancelled` → „Otkazano.“ |
| `job.progress(d, n, tekst=None)` | traka napretka; baca `pdf_tools.Cancelled` kad korisnik klikne „Otkaži“ — prosledi je kao `progress=` u `pdf_tools` funkcije |
| `job.ui(fn, *args)` / `job.cancelled` | poziv u glavnom thread-u / provera otkazivanja |
| `win.busy()`, `win.set_status(tekst, "muted"/"ok"/"err", reveal=putanja)` | `reveal` pokazuje dugme „Prikaži u fascikli“ |
| `win.ask_pdfs(multiple)`, `win.ask_save(predlog)`, `win.enable_drop(widget, on_files, on_hover)` | dijalozi i prevlačenje (samo PDF-ovi, fascikle se raspakuju) |
| `win.setting(k, default)`, `win.set_setting(k, v)` | čita/upisuje jedan ključ u `podesavanja.json` bez brisanja ostalih |
| `heading`, `DropZone`, `file_tree`, `option_row`, `bold_label` | delovi izgleda kao kod ugrađenih kartica |

## 4. Novi ključevi podešavanja (`%APPDATA%\Konverter\podesavanja.json`)

| Ključ | Vrednosti |
|---|---|
| `alati_tool` | poslednja otvorena kartica (`merge`/`split`/`pages`/`compress`/ključ dodate kartice) |
| `alati_merge_bookmarks` | `true`/`false` — obeleživač za svaki spojeni fajl |
| `alati_split_mode` | `every` / `ranges` / `extract` |
| `alati_split_n` | broj strana po delu |
| `alati_compress_level` | `niska` / `srednja` / `jaka` |

## 5. Build (PyInstaller)

Moduli se nalaze sami ako ih `app.pyw` importuje (i unutar metode), ali radi sigurnosti dodati:

```
--hidden-import tools_window --hidden-import pdf_tools
```

`pymupdf` i `PIL` su već u paketu (koriste ih `pdf_pptx.py` i pdfplumber). tkdnd: Toplevel koristi
isti `TkinterDnD.Tk` root; ako root nije TkinterDnD, `tools_window` pokuša `TkinterDnD._require(root)`,
a bez uspeha radi bez prevlačenja (klik na polje otvara dijalog).

## 6. Kako proveriti u gotovoj aplikaciji

1. Dodaj 2–3 PDF-a u glavni prozor, klikni „PDF alati“ → otvara se „Spoji“ sa tim fajlovima.
   Prevuci red da promeniš redosled, „Spoji i sačuvaj…“ → otvori rezultat: strane redom, u panelu
   obeleživača svaki fajl ima svoj obeleživač.
2. „Podeli“: prevuci jedan PDF. „Na svakih N strana“ = 2 → ispod piše koliko fajlova nastaje;
   „Po opsezima“ `1-2, 5-` → `ime_1-2.pdf`, `ime_5-N.pdf`; „Izdvoji u jedan fajl“ `3, 1` → jedan fajl.
   Pogrešan unos (`1-999`) je crven i dugme je isključeno.
3. „Strane“: sličice se učitavaju uz traku napretka. Klik / Ctrl+klik / Shift+klik bira, prevlačenje
   izabranih menja redosled (plava linija pokazuje mesto), ↺/↻ rotira, „Obriši“ (ili Delete) briše,
   Ctrl+A bira sve, „Izdvoji izabrane…“ pravi novi fajl, „Sačuvaj kao…“ čuva (može i preko originala)
   i mreža zatim prikazuje sačuvani fajl. Zatvaranje sa nesačuvanim izmenama pita.
4. „Smanji veličinu“: PDF sa fotografijama, „Srednja“ → kolona REZULTAT pokazuje novu veličinu i
   procenat; nastaje `ime_smanjeno.pdf` pored originala. Zaštićen PDF dobija crveni „✕ … lozinkom“.
5. Tokom dugog posla „Otkaži“ prekida posao; zatvaranje prozora tokom posla pita za potvrdu.

## 7. Ograničenja

- PDF zaštićen lozinkom (i za otvaranje) se odbija sa porukom; uklanjanje lozinke je posao #16.
- `compress`: slike sa providnošću (SMask) i 1-bitne slike se ne smanjuju; PDF-ovi bez slika dobijaju
  malu uštedu (samo garbage/deflate/subset fontova). Ako rezultat nije manji, kopira se original.
  Slike se smanjuju preko Pillow-a tačno na 150 dpi (srednja) / 96 dpi (jaka); `rewrite_images` je samo
  rezerva jer MuPDF umanjuje isključivo za faktor 2, 4….
- Otkazivanje deljenja ostavlja delove koji su već napravljeni.
- „Strane“ drži ceo PDF u memoriji i crta sve sličice na jednom platnu: za nekoliko stotina strana je
  u redu, za hiljade strana će biti sporo.
- Spajanje PDF-ova sa poljima obrazaca nije posebno testirano (MuPDF `insert_pdf` sa `widgets=1`).
