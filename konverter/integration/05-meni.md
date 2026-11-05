# 05 — Desni klik u Exploreru, jedna instanca, komandna linija

Novi fajlovi (gotovi, ne treba ih menjati):

| Fajl | Šta radi |
|---|---|
| `konverter/shell_integration.py` | `register(exe_path=None, root_key=r"Software\Classes", *, prefix_args, icon, extra_pdf_sources)`, `unregister(root_key)`, `is_registered(root_key)`, `default_launcher()`, `command_line()` |
| `konverter/single_instance.py` | `acquire_or_forward(argv) -> bool`, `start_listener(callback)`, `close()`; klasa `SingleInstance(name, state_dir)` za testove |
| `konverter/cli.py` | `parse(argv, cwd=None) -> Options`, `parse_forwarded(batch) -> list[Options]`, `run_menu_command(opts) -> int`, `CliError` |
| `konverter/tests/test_meni.py` | `py -I -X utf8 konverter\tests\test_meni.py` → „OK“ |

Nove zavisnosti: **nema** (samo standardna biblioteka: `winreg`, `socket`, `ctypes`, `argparse`).
Novi ključevi podešavanja: **nema**.
Novi fajl u `%APPDATA%\Konverter`: `instanca.json` (port, tajni token i PID prvog procesa; briše ga prvi proces pri izlasku).

## Kako radi

**Meni.** Za svaku ekstenziju upisuje se (samo HKCU, bez administratora):

```
HKCU\Software\Classes\SystemFileAssociations\.pdf\shell\KonverterFajlova
    MUIVerb = "Konvertuj"   Icon = "<exe>,0"   SubCommands = ""   MultiSelectModel = "Player"
    shell\01_docx   MUIVerb = "u Word"          command\(default) = "<exe>" --u docx --odmah "%1"
    shell\02_pptx   MUIVerb = "u PowerPoint"    command\(default) = "<exe>" --u pptx --odmah "%1"
    shell\03_xlsx   MUIVerb = "u Excel"         command\(default) = "<exe>" --u xlsx --odmah "%1"
    shell\04_png    MUIVerb = "u slike (PNG)"   command\(default) = "<exe>" --u png --odmah "%1"
...\SystemFileAssociations\.docx|.doc|.docm|.rtf|.odt|.pptx|.ppt|.pptm|.odp|.xlsx|.xls|.xlsm|.csv|.ods\shell\KonverterFajlova
    shell\01_pdf    MUIVerb = "u PDF"           command\(default) = "<exe>" --u pdf --odmah "%1"
```

`SubCommands = ""` + podključ `shell` je samostalan podmeni (ne treba `ExtendedSubCommandsKey`), pa se ceo meni
može upisati pod bilo koji koren — testovi koriste `HKCU\Software\KonverterFajlovaTest\meni\Classes`.
`register()` prvo obriše naš verb sa svih ekstenzija (i onih koje više ne podržavamo), a `unregister()` briše
samo `...\shell\KonverterFajlova` — tuđi verbovi i zajednički ključevi `SystemFileAssociations\<ext>\shell` ostaju.
Posle upisa u prave `Classes` šalje se `SHChangeNotify(SHCNE_ASSOCCHANGED)` pa Explorer odmah vidi meni.
Tekstovi menija idu kroz `t()` u trenutku registracije (na jeziku koji je tada aktivan).

**Windows 11.** Ovo je klasični meni: vidi se pod **„Prikaži više opcija“ / „Show more options“**
(ili odmah sa **Shift + desni klik** / Shift+F10). Novi, kompaktni meni prima samo `IExplorerCommand` COM objekat iz
aplikacije koja ima **identitet paketa** (MSIX, ili „sparse“ paket sa spoljnom lokacijom koji mora biti potpisan
sertifikatom kome sistem veruje). Bez toga nije moguć — samopotpisani sertifikat bi tražio instalaciju u
„Trusted People“ (sistemsko podešavanje), a ARM64 COM DLL za `IExplorerCommand` ne može da se napravi u
PyInstaller-u. Preporuka: ostati na klasičnom meniju; moderan meni tek ako aplikacija jednom bude MSIX.

**Više fajlova.** Explorer za glagol sa `"%1"` pokreće **po jedan proces za svaki izabrani fajl**
(`MultiSelectModel=Player` skida ograničenje od 15 fajlova). Prvi proces postaje vlasnik imenovanog mutex-a
`Local\KonverterFajlova-jedna-instanca`, sluša na `127.0.0.1:<slučajan port>` i upisuje port + token u
`instanca.json`. Ostali procesi pošalju `{"argv", "cwd", "pid", "token"}`, sačekaju „OK“ i izađu (pre toga
`AllowSetForegroundWindow(pid)` da prvi prozor sme da izađe u prvi plan). Prvi skuplja poruke dok ne prođe
**400 ms bez novih** i preda ih aplikaciji odjednom. Veze čekaju u redu (`listen(64)`) i dok se prozor tek otvara,
pa `start_listener` može da krene posle `App(root)`. Zastareo `instanca.json` (mrtav PID) se ignoriše; ako se prva
instanca ugasi dok druga čeka, druga sama postaje prva. Token sprečava da drugi lokalni programi ubacuju fajlove.

## Izmene u `app.pyw` (proverene na kopiji fajla, vidi „Provera integracije“)

1. Uvozi (posle `import converter as cv`):

```python
import cli  # noqa: E402
import converter as cv  # noqa: E402
import single_instance  # noqa: E402
from i18n import t  # noqa: E402
```

2. Konstanta pored `HARD_TIMEOUT`:

```python
AUTOSTART_DELAY = 700       # ms bez novih fajlova iz Explorera pre nego što --odmah krene
```

3. `App.__init__`, posle `self.last_result = None`:

```python
        self.autostart_job = None
        self.autostart_pending = False
```

4. `_add_paths` prima opcije komandne linije (cilj po fajlu iz `--u`):

```python
    def _add_paths(self, paths, opts: cli.Options | None = None):
        ...
                target = opts.target_for(f, self.pdf_target) if opts else cv.target_for(f, self.pdf_target)
```

5. `_row` — cilj koji nije u `TARGET_LABELS` (npr. `png`) ne sme da obori listu:

```python
        conv = f"{src}  →  {cv.TARGET_LABELS.get(it.target, it.target.upper())}"
```

6. Nove metode u `App` (npr. ispred `_remove_selected`):

```python
    def open_request(self, opts: cli.Options):
        """Fajlovi iz komandne linije ili od druge instance (desni klik u Exploreru)."""
        self._add_paths([str(f) for f in opts.files], opts)
        if opts.now:
            self._schedule_autostart()

    def _schedule_autostart(self):
        # Explorer pokreće po jedan proces po fajlu: sačekaj da stignu svi pa kreni jednom
        if self.autostart_job:
            self.root.after_cancel(self.autostart_job)
        self.autostart_job = self.root.after(AUTOSTART_DELAY, self._autostart)

    def _autostart(self):
        self.autostart_job = None
        if self._busy():
            self.autostart_pending = True   # krenuće čim se završi tekuća konverzija
        else:
            self._start_or_cancel()

    def _bring_to_front(self):
        r = self.root
        r.deiconify()
        r.lift()
        r.attributes("-topmost", True)
        r.after(300, lambda: r.attributes("-topmost", False))
        r.focus_force()
```

7. `_poll`, nova grana posle `elif kind == "finished":` (događaj je `("forwarded", None, batch)` — drugi element
   je `None` da postojeći `self._update_row(it)` na kraju petlje ne bi dobio listu):

```python
                elif kind == "forwarded":  # ("forwarded", None, [single_instance.Forwarded…])
                    self._bring_to_front()
                    for opts in cli.parse_forwarded(ev[2]):
                        self.open_request(opts)
```

8. Kraj `_finished` (fajlovi stigli dok je konverzija trajala):

```python
        if self.autostart_pending:
            self.autostart_pending = False
            if not self.cancel:
                self.root.after(200, self._autostart)
```

9. `_on_close`, pre `self.root.destroy()`:

```python
        single_instance.close()
```

10. `main()` — početak i kraj (srednji deo sa DPI, `root`, `setup_display`, ikonicom ostaje isti):

```python
def main():
    try:
        opts = cli.parse(sys.argv[1:])
    except cli.CliError as e:
        _cli_error(str(e))
        return
    if not opts.gui:  # --registruj-meni / --odjavi-meni (instaler): bez prozora
        sys.exit(cli.run_menu_command(opts))
    if opts.selftest is None and not single_instance.acquire_or_forward(sys.argv[1:]):
        return  # fajlovi su predati prozoru koji je već otvoren
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    ...
    app = App(root)
    if opts.selftest:  # --samotest <log> <docx|pptx|xlsx> fajlovi…: za proveru zapakovane aplikacije
        st = opts.selftest
        root.after(500, lambda: _self_test(root, app, st.log, st.target, st.files))
    else:
        single_instance.start_listener(lambda batch: app.events.put(("forwarded", None, batch)))
        if opts.files:  # prevučeno na prečicu, „Pošalji u“ ili desni klik u Exploreru
            root.after(300, lambda: app.open_request(opts))
    root.mainloop()


def _cli_error(message: str):
    r = tk.Tk()
    r.withdraw()
    messagebox.showerror(t("Konverter fajlova"), message, parent=r)
    r.destroy()
```

Napomene za app:
- `--samotest` namerno zaobilazi jednu instancu (test zapakovane aplikacije radi i dok je prozor otvoren).
  `--samotest` sad prima i `word/ppt/excel` kao alias, a relativne putanje vezuje za trenutni folder.
- Novo ponašanje: drugi start aplikacije (dvoklik na prečicu dok je prozor otvoren) više ne otvara drugi prozor —
  postojeći izlazi u prvi plan, a fajlovi se dodaju u njegovu listu.
- `--u` važi po fajlu (`Item.target`). Ako korisnik posle klikne na „PDF pretvori u“, postojeći
  `_on_target_change` prepisuje cilj i tim PDF-ovima — to je prihvatljivo, ali treba znati.
- Fajl koji je već u listi se ne dodaje ponovo (postojeća provera `known`).

## PDF → slike (`--u png` / `--u jpg`)

`cli` prihvata `png` i `jpg` (i `jpeg`), a meni za PDF ima „u slike (PNG)“. `converter.convert` danas **ne zna**
ove ciljeve (vratio bi „Konverzija nije napravila izlazni fajl.“). Kad se integriše funkcija za slike
(`images.py`: cilj `images.IMAGES = "images"`, format `images.FMT_PNG`/`FMT_JPG`), u `open_request`/`_add_paths`
treba preslikati `png`/`jpg` na taj cilj i format, npr.:

```python
                if target in cli.IMAGE_TARGETS:      # "png" | "jpg" iz menija → cilj „Slike“ iz images.py
                    it_fmt, target = target, images.IMAGES
```

i taj format proslediti konverziji (kako to `images` integracija bude predvidela). Ako slike ne uđu u izdanje,
izbaci stavku `("04_png", …)` iz `shell_integration._menus()`. Ako `converter.kind_of` dobije slike kao izvor,
prosledi njihove ekstenzije: `shell_integration.register(extra_pdf_sources=images.IMAGE_EXT)` dodaje im „u PDF“
(to je u `cli.run_menu_command` jedan argument).

## Build i instalacija

- PyInstaller: ništa novo; `cli`, `single_instance` i `shell_integration` se nalaze preko uvoza iz `app.pyw`.
- Instaler (Inno Setup ili sl.): posle instalacije pokrenuti `"{app}\Konverter fajlova.exe" --registruj-meni`
  (proces bez prozora, izlazni kod 0/1), a pri deinstalaciji `"{app}\Konverter fajlova.exe" --odjavi-meni`
  pre brisanja fajlova. Putanja exe-a se uzima iz `sys.executable`, pa meni uvek pokazuje na instalirani exe.
  Ako se aplikacija premesti, ponovo `--registruj-meni`.
- Iz izvornog koda `py konverter\app.pyw --registruj-meni` upisuje `"pythonw.exe" "…\app.pyw" --u … "%1"` i
  ikonicu `ikona.ico` (`default_launcher()`); to piše u pravi registar, pa samo kad se zaista želi.
- Novi tekstovi za prevod (`t()`): „Konvertuj“, „u Word“, „u PowerPoint“, „u Excel“, „u slike (PNG)“, „u PDF“,
  „Neispravan poziv programa: {m}“, „nepoznat format „{v}“ (dozvoljeno: {ok})“,
  „--registruj-meni i --odjavi-meni ne mogu zajedno“, „--samotest prima docx, pptx ili xlsx“, „Konverter fajlova“.

## Komandna linija

```
"Konverter fajlova.exe" [--u docx|pptx|xlsx|pdf|png|jpg] [--odmah] [fajl …]
"Konverter fajlova.exe" --registruj-meni | --odjavi-meni
"Konverter fajlova.exe" --samotest <log.txt> <docx|pptx|xlsx> fajl …
```

`--u` prima i `word`, `ppt`, `powerpoint`, `excel`, `xls`, `jpeg`, `.xlsx` (bez obzira na velika slova).
Nepoznat argument → `CliError` → poruka u prozoru (aplikacija je `--windowed`, nema konzole).
`Options.target_for(path, pdf_target)`: PDF + `--u docx/pptx/xlsx/png/jpg` → taj cilj; Office + `--u pdf` → `pdf`;
besmislena kombinacija (npr. `.docx` sa `--u xlsx`) → `None`, fajl se preskače kao nepodržan; bez `--u` važi
dosadašnje pravilo (`converter.target_for`).

## Testovi

`py -I -X utf8 konverter\tests\test_meni.py` (~4 s):
- komandna linija: ciljevi, alias-i, relativne putanje, `--samotest`, greške, `parse_forwarded`,
  `run_menu_command` (sa zamenjenim `register/unregister`, bez diranja registra);
- registar pod `HKCU\Software\KonverterFajlovaTest\meni\Classes`: struktura, tekstovi, komande, ikonica,
  `extra_pdf_sources`, ponovna registracija bez duplikata, odjava ne dira tuđi verb, ključ se briše na kraju,
  pravi `HKCU\Software\Classes` ostaje nepromenjen;
- jedna instanca: **6 procesa pokrenutih odjednom** (kao višestruki izbor u Exploreru), prvi tek posle 1,5 s
  počinje da prima, uz zastareo `instanca.json` sa mrtvim PID-om → tačno 1 „prvi“, 5 prosleđenih, svi argumenti
  stignu u jednoj grupi, port-fajl se briše; pogrešan token se odbija; posle zatvaranja nova instanca je prva.
  Probni fajlovi su u `%TEMP%\kf_meni` i brišu se.

Provera integracije (urađena na kopiji, ne na pravom `app.pyw`): isečci iz ovog dokumenta primenjeni na kopiju
`app.pyw`, `App` napravljen u skrivenom `TkinterDnD.Tk()`, tri druga procesa prosledila `--u png b.pdf`,
`--u pdf c.docx` i neispravan argument → lista `a.pdf→xlsx, b.pdf→png, c.docx→pdf`, konverzija pokrenuta
**jednom** posle tišine, red za PNG prikazuje „PNG“.

## Kako probati u gotovoj aplikaciji

1. `"%LOCALAPPDATA%\Programs\Konverter fajlova\Konverter fajlova.exe" --registruj-meni`
2. Desni klik na PDF → „Prikaži više opcija“ (ili Shift + desni klik) → **Konvertuj** → **u Word**:
   otvara se prozor, fajl je u listi i konverzija kreće sama.
3. Izaberi 5 PDF-ova → Konvertuj → u Excel: **jedan** prozor sa 5 redova, jedna konverzija.
4. Dok konverzija traje, desni klik na `.docx` → Konvertuj → u PDF: red se doda, konvertuje se posle tekuće.
5. Dvoklik na prečicu na desktopu dok je prozor otvoren: postojeći prozor izlazi u prvi plan.
6. `… --odjavi-meni` → stavka nestaje iz menija.

## Nije provereno / ograničenja

- Pravi Explorer meni nije proban (pravila zabranjuju upis u pravi `Classes`); struktura je standardna
  (`SubCommands=""` + `shell`), ali ponašanje `MultiSelectModel=Player` na podstavkama i izbor mešanih tipova
  (npr. PDF + DOCX zajedno — Explorer tada obično prikaže meni fajla na koji je kliknuto i pozove ga za sve)
  treba proveriti ručno posle instalacije.
- Svaki izabrani fajl i dalje pokreće proces aplikacije (~1 s za PyInstaller onedir) koji samo prosledi
  argumente i izađe; za 50+ fajlova to traje nekoliko sekundi. Brže bi bilo samo sa `IExplorerCommand`/DropTarget.
- Ako prvi prozor visi duže od 10 s pre nego što se veza prihvati, poruka ostaje u redu veze i biće obrađena
  kad prozor proradi; ako prvi proces ne odgovara uopšte (nema porta), drugi otvara svoj prozor.
- PDF → PNG/JPG radi tek kad se integriše funkcija za slike (vidi gore).
