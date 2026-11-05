# 17 — Praćenje fascikle

Novi moduli: `konverter/watch_folder.py` (praćenje, stanje, pokretanje sa Windowsom), `konverter/watch_ui.py`
(sekcija podešavanja, dijalog pravila, ikonica u system tray-u). Test: `py -I -X utf8 konverter\tests\test_pracenje.py`
(~25 s; `$env:KF_KEEP='1'` ostavlja `%TEMP%\kf_pracenje` sa slikama `podesavanja.png` i `pravilo.png`).

Nove obavezne zavisnosti: nema (pywin32 je već tu). Opciono: `pystray` za ikonicu pored sata (vidi „Režim --pozadina“).

## Šta radi

Pravilo: *ulaz* (fascikla) + *filter* ekstenzija + *cilj* (`docx|pptx|xlsx|png|pdf`) + *izlaz* (`""` = pored
originala, ili fascikla) + *posle* (`ostavi` | `premesti` u podfasciklu „Obrađeno“ | `obrisi` = u Korpu) +
`ukljuceno`, `podfascikle`, `postojece`.

- Novi fajlovi: `ReadDirectoryChangesW` (overlapped, thread po pravilu); kad ne radi (neki mrežni diskovi, fascikla
  nestala) — provera na 2 s, a ReadDirectoryChangesW se ponovo pokušava na 30 s. I uz njega, sigurnosna provera na 60 s.
- Fajl je „gotov“ kad mu se veličina i vreme izmene ne menjaju 2 s, nije prazan i može da se otvori ekskluzivno
  (`CreateFile` bez deljenja). Zaključan fajl (kopira se, Office ga čuva) čeka.
- Preskače: `~$…`, `~…`, `.~lock…`, `.tmp .temp .crdownload .part .partial .download .opdownload .!ut .!qb .filepart
  .lock`, skrivene i „temporary“ fajlove, podfasciklu „Obrađeno“ (i prevod), izlaznu fasciklu ako je unutar ulazne.
  Preuzimanje iz pregledača (`x.pdf.crdownload` → `x.pdf`) se hvata na preimenovanju.
- Ne obrađuje dvaput: `%APPDATA%\Konverter\pracenje.json` (parametar `state_file`). Zapis po (pravilo, putanja):
  `pocetno` (bio tu kad je pravilo napravljeno), `u_redu`, `obradjen`, `greska`; naši rezultati i premešteni
  originali su `*|putanja` i nikad se ne obrađuju (ni drugim pravilom). `u_redu` posle ponovnog pokretanja = ponovo u red
  (app zatvorena pre konverzije). `greska` se ne ponavlja dok se fajl ne promeni. Novo ili izmenjeno pravilo (fascikla,
  podfascikle, filter, cilj) ne dira fajlove koji su već tu, osim ako je `postojece`. Fajlovi koji stignu dok
  aplikacija ne radi obrađuju se pri sledećem pokretanju.
- „Obriši“ nikad ne briše trajno: samo u Korpu i samo na lokalnom fiksnom disku; inače (mreža, USB, greška)
  premešta u „Obrađeno“. Dva pravila nad istim fajlom: original se dira tek kad su oba gotova, a `validate_rules`
  ionako ne dozvoljava da takva pravila pomeraju/brišu original.

## API (watch_folder)

| | |
|---|---|
| `Watcher(enqueue, rules=(), *, state_file, settle=2, poll=2, rescan=60, native=True, tick=0.5)` | `enqueue(path: Path, target: str, out_dir: Path \| None)` — zove se **iz pozadinskog thread-a**. `target` je `docx/pptx/xlsx/pdf/png`. `out_dir=None` = pored originala; fascikla se pravi sama. |
| `w.apply_settings(settings)` | Uzme `pracenje_pravila`, pokrene ili zaustavi (zaustavi kad je `pracenje_ukljuceno` False ili nema uključenih pravila). Može se zvati ponovo. |
| `w.finished(path, result=None, ok=True, target=None) -> 'premesten'\|'obrisan'\|None` | App javlja kraj posla iz praćenja (glavni thread je OK). Fajlove koji nisu iz praćenja ignoriše. `result` može biti i lista (PDF → slike). |
| `w.stop()`, `w.start()`, `w.running`, `w.scan_now()` | |
| `w.status() -> {id: {"nacin": native\|poll\|nema\|ceka, "greska": str, "obradjeno": n}}` | Za status traku/tooltip. |
| `Rule`, `rules_from_settings`, `rules_to_settings`, `validate_rule`, `validate_rules`, `parse_filter`, `default_filter`, `source_exts`, `is_temporary`, `can_open_exclusive`, `png_supported()` | |
| `enable_autostart(exe=None, args='--pozadina', *, key=RUN_KEY, name='KonverterFajlova') -> str` | `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`. `exe=None`: zapakovana app → `sys.executable`; iz izvornog koda → `"pythonw.exe" "…\app.pyw" --pozadina`. |
| `disable_autostart()`, `is_autostart_enabled()`, `autostart_command_registered()`, `apply_autostart(settings, exe=None)` | `apply_autostart` usklađuje registar sa `pracenje_autostart`. |

## Ključevi podešavanja (podesavanja.json)

| ključ | tip | podrazumevano |
|---|---|---|
| `pracenje_pravila` | lista `{"id","ulaz","cilj","filter":[".pdf"],"izlaz","posle","ukljuceno","podfascikle","postojece"}` (prazan `filter` = sve što cilj prima) | `[]` |
| `pracenje_ukljuceno` | bool — glavni prekidač | `true` |
| `pracenje_autostart` | bool — upis u Run (radi ga app posle „Sačuvaj“) | `false` |

Stanje (ne podešavanja): `%APPDATA%\Konverter\pracenje.json`.

## app.pyw

1. Uvoz:

```python
import settings_dialog  # noqa: E402
import watch_folder as wf  # noqa: E402
import watch_ui  # noqa: E402
from i18n import t  # noqa: E402   (ako već nije uvezen)
```

2. `Item` — dva nova polja (posao iz praćenja ima svoj izlaz i ne dira korisnikov izbor):

```python
    out_dir: Path | None = None       # samo za praćenje
    watch_target: str | None = None   # cilj iz pravila (docx|pptx|xlsx|pdf|png); None = nije iz praćenja
```

3. `App.__init__` — posle `s = load_settings()` i pre `self._build()`:

```python
        self.tray = None
        self.background = False
        self.watcher = wf.Watcher(enqueue=lambda p, tg, od: self.events.put(("pracenje", p, tg, od)))
        settings_dialog.register_section(t("Praćenje fascikli"), watch_ui.WatchSection)
```

   i na kraju `__init__` (posle `root.after(150, self._poll)`):

```python
        root.after(1000, lambda: self.watcher.apply_settings(load_settings()))
```

4. Gde se otvara dijalog podešavanja (#11), u `on_saved`:

```python
    def _settings_saved(self, s: dict):
        ...                                  # ostalo što već postoji
        self.watcher.apply_settings(s)
        wf.apply_autostart(s)
```

5. `_start_or_cancel` — izdvojiti pokretanje da praćenje može da pokrene samo svoje poslove (ne i fajlove koje je
   korisnik dodao a još nije kliknuo „Konvertuj“):

```python
    def _start_or_cancel(self):
        if self._busy():
            ...                              # postojeće otkazivanje, bez promene
            return
        self._start([i for i in self.items if i.status in ("waiting", "error", "cancelled")])

    def _start(self, todo: list[Item]):
        if not todo:
            return
        out_dir = None
        if self.out_mode.get() == "custom" and any(i.watch_target is None for i in todo):
            ...                              # postojeća provera fascikle (messagebox), bez promene
        ...                                  # ostatak starog _start_or_cancel (reset redova, progress, thread)
```

6. `_work` — izlaz po poslu:

```python
                    folder = it.out_dir if it.watch_target else out_dir
                    dst = cv.convert(session, it.path, it.target, folder, ppt_mode=ppt_mode, ...)
```

   (Ako je #output_options već uveden: poslovi iz praćenja koriste isti šablon imena i pravilo „fajl već postoji“;
   „Pitaj“ bi u pozadini čekao korisnika — za `it.watch_target` je bolje „Dodaj broj“.)

7. `_poll` — novi događaj i javljanje kraja. `ev[1]` je ovde `Path`, ne `Item`, pa `it` mora biti `None`:

```python
                if kind == "pracenje":
                    self._add_watched(ev[1], ev[2], ev[3])
                    continue
                ...
                elif kind == "done":
                    ...                              # postojeće
                    if it.watch_target:
                        self.watcher.finished(it.path, ev[2], True, it.watch_target)
                        if self.tray:
                            self.tray.notify(t("Konvertovano: {f}", f=ev[2].name), t("Praćenje fascikli"))
                elif kind == "error":
                    ...                              # postojeće
                    if it.watch_target:
                        self.watcher.finished(it.path, None, False, it.watch_target)
```

   (`continue` unutar `while True` petlje u `try` je u redu; preskače `_update_row`.)

8. Nove metode:

```python
    def _add_watched(self, path: Path, target: str, out_dir: Path | None):
        watch_target = target
        if target == wf.PNG:                         # PDF -> slike (#08); bez #08 PNG se u UI ni ne nudi
            if not hasattr(cv, "IMAGES"):
                self.watcher.finished(path, None, False, watch_target)
                return
            target = cv.IMAGES                       # format: PNG (podesavanja „slike_fmt“ ili image_opts={"fmt": "png"})
        if any(i.path == path and i.watch_target == watch_target and i.status in ("waiting", "working")
               for i in self.items):
            return
        it = Item(path=Path(path), target=target, out_dir=out_dir, watch_target=watch_target)
        it.iid = self.tree.insert("", "end", values=self._row(it))
        self.items.append(it)
        self._refresh_buttons()
        self.status.configure(text=t("Praćenje: dodat {f}", f=it.path.name))
        if not self._busy():
            self.root.after(300, self._start_watched)

    def _start_watched(self):
        if not self._busy():
            self._start([i for i in self.items if i.watch_target and i.status == "waiting"])
```

   i u `_finished()` na kraju (poslovi iz praćenja koji su stigli dok je konverzija trajala):

```python
        if not self.cancel and any(i.watch_target and i.status == "waiting" for i in self.items):
            self.root.after(500, self._start_watched)
```

9. Uklanjanje iz liste (`_remove_selected`, `_clear`) — posao iz praćenja koji nije urađen se otpisuje (inače bi
   ostao `u_redu` i vratio se pri sledećem pokretanju):

```python
        for it in removed:
            if it.watch_target and it.status != "done":
                self.watcher.finished(it.path, None, False, it.watch_target)
```

10. `_on_close` — pre `self.root.destroy()`:

```python
        if self.tray and not getattr(self, "_quitting", False) and self.watcher.running:
            self.root.withdraw()                     # u pozadini: X samo sakriva prozor, praćenje radi dalje
            return
        self.watcher.stop()
        if self.tray:
            self.tray.stop()
```

## Režim `--pozadina` (pokretanje sa Windowsom)

`enable_autostart()` upisuje `"…\Konverter fajlova.exe" --pozadina` u `HKCU\…\Run` (vrednost `KonverterFajlova`).
Pri prijavi aplikacija se pokreće **bez prozora**, praćenje radi, a prozor se otvara iz ikonice pored sata.

**pystray na ARM64 — provereno:** `pystray-0.19.5-py2.py3-none-any.whl` je čist Python (zavisi od `Pillow` i
`six`, oba ok), a Windows backend (`pystray._win32`) radi preko ctypes. Probao sam ga iz wheel-a bez instalacije
(Python 3.13 ARM64): ikonica se napravi i prikaže (`hwnd` dobijen), `stop()` je uredno ugasi. **Nije instaliran.**
Za ikonicu: `py -m pip install pystray` (povlači `six`). Bez njega `watch_ui.start_tray()` vraća `None` i prozor se
samo minimizuje na traku zadataka (radi i ovo, samo je manje elegantno).

1. `cli.py` (#05) — novi argument (inače `--pozadina` obara parser):

```python
    background: bool = False        # --pozadina           (polje u Options)
    p.add_argument("--pozadina", dest="background", action="store_true")       # u _parser()
    opts = Options(..., background=ns.background)                               # u parse()
```

   Prosleđeni `--pozadina` (druga instanca se pokrene dok prva radi) treba ignorisati; prosleđeni poziv bez fajlova
   (korisnik je kliknuo prečicu dok app radi u pozadini) treba da pozove `app.show_window()`.

2. `main()` — posle `app = App(root)` (ikonica: ista `icon` putanja kao za `iconbitmap`):

```python
    if opts.background:                      # ili "--pozadina" in sys.argv, ako cli još nije integrisan
        app.background = True
        root.withdraw()
        app.tray = watch_ui.start_tray(root, on_open=app.show_window, on_quit=app.quit_app,
                                       on_toggle=app.toggle_watch, is_paused=lambda: not app.watcher.running,
                                       icon_path=icon)
        if app.tray is None:
            root.iconify()                   # bez pystray-a: minimizovan prozor
```

3. Metode u `App`:

```python
    def show_window(self):
        self.root.deiconify()
        self.root.lift()
        self.root.focus_force()

    def quit_app(self):
        self._quitting = True
        self._on_close()

    def toggle_watch(self):
        if self.watcher.running:
            self.watcher.stop()
        else:
            self.watcher.apply_settings(load_settings())
```

   Tray meni: „Otvori“ (podrazumevano, dvoklik), „Pauziraj praćenje“ (štiklirano dok je pauzirano), „Izađi“.
   pystray radi u svom thread-u; klikovi idu kroz queue i `root.after(200)`, pa se metode iznad zovu u glavnom thread-u.
   Ikonica postoji i kad se app pokrene ručno? Ne — samo uz `--pozadina` (po želji se `start_tray` može zvati i kad je
   `pracenje_ukljuceno`, da X sakrije prozor umesto da ugasi praćenje).

## Build (PyInstaller)

- `watch_folder`, `watch_ui` se nalaze same (običan uvoz). pywin32 moduli (`win32file`, `win32event`, `win32con`,
  `pywintypes`, `win32com.shell`) su statički uvezeni unutar funkcija, pa ih PyInstaller vidi; pywin32 hook ih pakuje.
- Ako se doda pystray: `--hidden-import pystray._win32` (backend bira `importlib`-om u vreme izvršavanja).
- Instaler (#06): pri deinstalaciji obrisati vrednost `KonverterFajlova` iz `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`
  (ili pozvati `watch_folder.disable_autostart()`), i po želji `%APPDATA%\Konverter\pracenje.json`.

## Prevodi (i18n_en.MESSAGES) — novi ključevi

```python
    "Praćenje fascikli": "Folder watching",
    "Praćenje fascikli: {err}": "Folder watching: {err}",
    "Kad u praćenu fasciklu stigne nov fajl, sam se konvertuje (npr. sve što stigne u Preuzimanja kao PDF ide u Word).":
        "When a new file arrives in a watched folder, it is converted automatically (e.g. every PDF that lands in Downloads goes to Word).",
    "Prati fascikle dok aplikacija radi": "Watch folders while the app is running",
    "FASCIKLA": "FOLDER",
    "ORIGINAL": "ORIGINAL",
    "Nema pravila. Klikni „Dodaj…“.": "No rules. Click “Add…”.",
    "Dodaj…": "Add…",
    "Izmeni…": "Edit…",
    "Isključi": "Disable",
    "Uključi": "Enable",
    "Pokreni sa Windowsom (u pozadini)": "Start with Windows (in the background)",
    "Aplikacija se pri prijavi pokreće bez prozora i prati fascikle; otvaraš je iz ikonice pored sata.":
        "The app starts without a window when you sign in and watches folders; open it from the icon next to the clock.",
    "Pravilo praćenja": "Watch rule",
    "Novo pravilo praćenja": "New watch rule",
    "Fascikla koju pratim": "Folder to watch",
    "Izaberi…": "Browse…",
    "Izaberi fasciklu": "Choose a folder",
    "Prati i podfascikle": "Include subfolders",
    "Pretvori u": "Convert to",
    "Slike (PNG)": "Images (PNG)",
    "Samo fajlovi sa ekstenzijom": "Only files with extension",
    "Sačuvaj rezultat": "Save result",
    "Pored originala": "Next to the original",
    "U fasciklu": "To a folder",
    "Posle konverzije original": "After conversion, the original",
    "Ostavi": "Keep",
    "Premesti u „Obrađeno“": "Move to “Processed”",
    "Obriši (u Korpu)": "Delete (to Recycle Bin)",
    "Original ostaje gde je; isti fajl se ne konvertuje ponovo.": "The original stays where it is; the same file is not converted again.",
    "Original ide u podfasciklu „Obrađeno“ pored sebe.": "The original is moved to a “Processed” subfolder next to it.",
    "Original ide u Korpu. Na disku bez Korpe (mreža, USB) premešta se u „Obrađeno“.":
        "The original goes to the Recycle Bin. On drives without one (network, USB) it is moved to “Processed”.",
    "Obradi i fajlove koji su već u fascikli": "Also convert files already in the folder",
    "Inače se obrađuju samo fajlovi koji stignu posle čuvanja pravila.": "Otherwise only files that arrive after the rule is saved are converted.",
    "Izaberi izlaznu fasciklu ili „Pored originala“.": "Choose an output folder or “Next to the original”.",
    "u {f}": "to {f}",
    "Obrađeno": "Processed",
    "Izaberi fasciklu koju treba pratiti.": "Choose the folder to watch.",
    "Fascikla „{f}“ ne postoji.": "Folder “{f}” does not exist.",
    "Nepoznat cilj „{c}“.": "Unknown target “{c}”.",
    "{c} ne može da se napravi od: {ext}": "{c} cannot be made from: {ext}",
    "Izlazna fascikla mora da bude puna putanja (npr. C:\\Rezultati).": "The output folder must be a full path (e.g. C:\\Results).",
    "Nepoznata radnja posle konverzije.": "Unknown after-conversion action.",
    "Dva pravila obrađuju iste fajlove u „{f}“; tada oba moraju da ostave original.":
        "Two rules handle the same files in “{f}”; both must then keep the original.",
    "Fascikla ne postoji ili nije dostupna.": "The folder does not exist or is not available.",
    "Izlazna fascikla nije dostupna: {e}": "The output folder is not available: {e}",
    "Pauziraj praćenje": "Pause watching",
    "Izađi": "Quit",
    "Konvertovano: {f}": "Converted: {f}",
    "Praćenje: dodat {f}": "Watching: added {f}",
```

(„Sačuvaj“, „Otkaži“, „Otvori“, „Ukloni“, „KONVERZIJA“ već postoje.) Ako se doda „Obrađeno“ → „Processed“, nova
podfascikla na engleskom je „Processed“; praćenje preskače oba imena.

## Provera u gotovoj aplikaciji

1. Podešavanja → „Praćenje fascikli“ → „Dodaj…“: fascikla `C:\Test\Ulaz`, „Pretvori u: Word“, „Pored originala“,
   „Premesti u „Obrađeno““ → Sačuvaj → Sačuvaj.
2. Kopiraj PDF u `C:\Test\Ulaz`: za ~2–3 s pojavi se u listi, sam se konvertuje, `.docx` je u `C:\Test\Ulaz`,
   a PDF u `C:\Test\Ulaz\Obrađeno`. Ponovo pokreni app: ništa se ne ponavlja.
3. Preuzmi PDF iz Edge-a/Chrome-a direktno u praćenu fasciklu: konvertuje se tek kad se preuzimanje završi.
4. Dok app radi, korisnik dodaje fajlove ručno i ne klikne „Konvertuj“: praćenje pokreće samo svoje poslove.
5. Ugasi app, ubaci PDF, pokreni app: fajl se obradi pri pokretanju.
6. Uključi „Pokreni sa Windowsom (u pozadini)“ → Sačuvaj: u `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`
   je `KonverterFajlova = "…\Konverter fajlova.exe" --pozadina`. Odjavi se i prijavi: nema prozora, ikonica je pored
   sata (sa pystray-om) ili je app minimizovana; ubaci PDF → konvertuje se. Isključi opciju → vrednost nestaje.
7. Pravilo nad nepostojećom fasciklom (npr. odspojen USB): app ne pada, `watcher.status()` daje `nacin: "nema"`;
   kad se disk vrati, praćenje se samo nastavlja.

## Ograničenja

- Praćenje radi samo dok aplikacija radi (u prozoru ili `--pozadina`); nema Windows servisa.
- `posle` se radi tek kad app javi `finished(...)`. Ako korisnik otkaže posao iz praćenja, fajl ostaje `u_redu` i
  vraća se pri sledećem pokretanju (ili kad korisnik ponovo klikne „Konvertuj“ u istoj sesiji).
- Izmena već obrađenog fajla (isto ime, `posle = ostavi`) se ne obrađuje ponovo; ako je original premešten/obrisan,
  novi fajl istog imena jeste nov i obrađuje se.
- ReadDirectoryChangesW nad mrežnim diskom ume da ne javlja sve; tada pomaže provera na 60 s (ili 2 s kad API ne radi).
- PNG cilj se u dijalogu nudi tek kad `converter` ima `IMAGES` (#08); rezultat više slika — `finished` prima listu.
