# 19 — Dnevnik grešaka

Fajlovi: `konverter/applog.py` (prošireno, `from applog import log` radi kao i pre), novi `konverter/error_dialog.py`.
Test: `py -I -X utf8 konverter\tests\test_dnevnik.py` (probni fajlovi u `%TEMP%\kf_dnevnik`, brišu se; test
privremeno koristi clipboard i vraća tekst koji je bio u njemu; dijalozi se otvaraju van ekrana bez krađe fokusa).
Nema novih pip paketa (`win32clipboard` je deo pywin32).

## Šta nudi

| | |
|---|---|
| `applog.setup_logging(dir=None, level=None, max_bytes=1 MB, backups=5) -> Path` | `%APPDATA%\Konverter\logs\konverter.log`, UTF-8, rotacija 1 MB × 5 (`konverter.log.1` … `.5`). Format: `2026-11-05 11:23:52.563 ERROR   [24940 Thread-1 (_work)] app: poruka` (vreme, nivo, PID + thread, modul). Nivo iz podešavanja `dnevnik_nivo`. Može da se pozove više puta (stari handler se zameni). Hvata i `warnings` (logger `py.warnings`). Ako je fajl zauzet drugim procesom, rotacija se preskoči i pokuša ponovo za 30 s — upis ne staje. |
| `applog.install_excepthooks(root=None, show=True)` | Prvi poziv postavlja `sys.excepthook` i `threading.excepthook`; poziv sa `root` dodaje `root.report_callback_exception` i mali poller (`root.after`) koji prikazuje greške iz pozadinskih thread-ova u glavnom thread-u. Sve se upisuje u dnevnik, pa se prikaže `error_dialog` umesto tihog pada. `show=False` = samo dnevnik; `show=funkcija(parent, message, exc)` = sopstveni prikaz. Najviše jedan dijalog odjednom; ista greška ponovljena u roku od 3 s se samo beleži. Greška u glavnom thread-u pre Tk-a/posle `mainloop` prikazuje dijalog u privremenom skrivenom root-u (`wait=True`). |
| `applog.system_info(root=None) -> dict` | Ključevi `app, windows, arch, python, office, language, dpi`. Office se čita iz registra (ClickToRun\Configuration, pa `Word.Application\CurVer`) bez pokretanja Office-a. Primer: `Windows 11 Home 25H2 (10.0.26200.9711)`, `ARM64, Python win-arm64`, `Click-to-Run 16.0.20527.20112 (x64, O365HomePremRetail,…)`, `sr; Windows en-US, format en-US`, `144 (150 %), awareness 1`. |
| `applog.recent_lines(n=50)` | Poslednjih n linija (posle rotacije dopunjava iz `.1`, `.2`…). |
| `applog.log_file()`, `applog.log_dir()`, `applog.open_log_folder()`, `applog.format_exception(exc)`, `applog.level_from_settings(settings=None)`, `applog.shutdown_logging()`, `applog.uninstall_excepthooks()` | |
| `error_dialog.show_error(parent, message, exc=None, details=None, title=None, wait=False)` | Dijalog „Došlo je do greške“: kratka poruka, „▸ Detalji“ (proširivo: traceback + sistem + poslednjih 50 linija dnevnika), dugmad „Otvori fasciklu dnevnika“, „Kopiraj detalje“, „Zatvori“. Esc/Enter zatvara. Sam ne piše u dnevnik — to radi onaj ko je uhvatio grešku (`log.exception`). Samo iz glavnog thread-a. |
| `error_dialog.friendly_message(exc)` | Razumljiva poruka: memorija, `PermissionError` (fajl otvoren u drugom programu), `FileNotFoundError`, pun disk, ostalo = opšta poruka. |
| `error_dialog.bind_row_menu(tree, find_item, parent, fallback=None)` | Desni klik / Shift+F10 / taster Menu na red čija je stavka `status == "error"` → meni „Kopiraj detalje greške“, „Prikaži detalje greške…“. Za ostale redove zove `fallback(event)`. Vraća funkciju koja otvara meni za red u fokusu. |
| `error_dialog.item_details(item)`, `copy_item_details(widget, item)`, `add_error_items(menu, item, parent)` | Detalji reda: fajl, cilj, poruka, `item.trace` (ako postoji), sistem, dnevnik. `add_error_items` dodaje iste dve stavke u postojeći meni. |
| `error_dialog.copy_to_clipboard(widget, text)` | Sistemski clipboard preko `win32clipboard` (ostaje i posle zatvaranja aplikacije), Tk kao rezerva. |
| `error_dialog.raise_test_error(root, "tk"\|"thread"\|"glavni")` | Namerna greška za proveru celog puta (CLI `--probna-greska`). |

## app.pyw

Isečci su provereni na kopiji trenutnog `app.pyw` (primenjeni skriptom, konverzija pokvarenog PDF-a → red u grešci,
traceback u `Item.trace`, desni klik nudi meni, greška je u dnevniku).

1. Uvoz — standardni `import traceback`, a posle `from ui_common import …`:

```python
import applog  # noqa: E402
import error_dialog  # noqa: E402
from applog import log  # noqa: E402
```

2. `Item` — novo polje:

```python
    message: str = ""
    trace: str = ""          # traceback greške, za „Kopiraj detalje greške“
```

3. `_build` — posle `self.tree.bind("<<TreeviewSelect>>", self._show_detail)`:

```python
        error_dialog.bind_row_menu(self.tree, self._item_by_iid, self.root)
```

   **Ako je integrisan #03 (PagesCellEditor)**: on vezuje `<Button-3>` bez `add`, pa `bind_row_menu` mora da se
   pozove POSLE pravljenja editora i da mu prosledi njegov meni, da se opcije za strane ne izgube:

```python
        error_dialog.bind_row_menu(self.tree, self._item_by_iid, self.root, fallback=self.pages_editor._menu)
```

   (red u grešci → meni greške; svi ostali redovi → meni za strane.) Isto važi za svaki budući desni klik na listi.

   Nova metoda (pored `_selected_item`):

```python
    def _item_by_iid(self, iid: str) -> Item | None:
        return next((i for i in self.items if i.iid == iid), None)
```

4. `_work` — u `except` grani (umesto dosadašnje dve linije za poruku):

```python
                    else:
                        log.exception("Konverzija nije uspela: %s -> %s", it.path, it.target)
                        msg = self.dialog_message or str(e) or e.__class__.__name__
                        post(("error", it, msg, traceback.format_exc()))
```

5. `_poll` — grana `"error"`:

```python
                elif kind == "error":
                    it.status, it.message = "error", ev[2]
                    it.trace = ev[3] if len(ev) > 3 else ""
```

6. `_start_or_cancel` — reset pri ponovnom pokretanju:

```python
            it.status, it.message, it.result, it.trace = "waiting", "", None, ""
```

7. `main()` — dnevnik pre svega ostalog (ako postoji `multiprocessing.freeze_support()`, ono ostaje prvo):

```python
def main():
    applog.setup_logging()
    applog.install_excepthooks()          # greške pre nego što Tk postoji
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    ...
    setup_display(root)
    applog.install_excepthooks(root)      # + Tk callback-ovi i prikaz grešaka iz thread-ova
    log.info("Pokrenuto: %s", applog.system_info(root))
```

   i CLI prekidač za proveru u gotovoj aplikaciji (pre `elif args:`):

```python
    elif args[:1] == ["--probna-greska"]:  # provera dnevnika i dijaloga greške u gotovoj aplikaciji
        root.after(800, lambda: error_dialog.raise_test_error(root, args[1] if len(args) > 1 else "tk"))
```

   Ako postoji #05 (cli.py / jedna instanca), `--probna-greska` treba propustiti kao i `--samotest` (ne prosleđivati
   prvoj instanci).

8. (opciono) `_finished` — tekst kad ima grešaka:
   `t("Završeno: {done} uspešno, {errors} sa greškom. Klikni na red sa greškom za detalje; desni klik kopira detalje.", …)`.

Napomena: greška u samom `_poll` (posle koje se `root.after(150, self._poll)` ne bi ponovo zakazao) sada se vidi u
dijalogu i u dnevniku, ali red događaja i dalje staje. Ako se želi otpornost, telo `_poll` umotati u
`try/finally: self.root.after(150, self._poll)`.

## batch_runner.py (#15), ako je integrisan

Pomoćni procesi (`spawn`) ne nasleđuju handler, pa njihovi `log.exception(...)` sada nigde ne idu. U `_child_init`
dodati na početak:

```python
    import applog
    applog.setup_logging()
```

Pišu u isti `konverter.log` (PID je u svakoj liniji). Dok pool radi, glavni proces možda ne može da rotira fajl
(Windows ne da preimenovanje otvorenog fajla) — tada se rotacija odloži, ništa se ne gubi. Događaj `('error', item,
poruka)` iz batch_runner-a nema traceback; `it.trace` ostaje prazan, a traceback je u dnevniku (detalji reda ga
sadrže kroz „poslednjih 50 linija“). Ako se želi i u redu: u `_child_convert` vratiti `traceback.format_exc()` kao
4. element događaja — `_poll` iz tačke 5 ga već prihvata.

## Podešavanja

| ključ | vrednosti | podrazumevano |
|---|---|---|
| `dnevnik_nivo` | `DEBUG` \| `INFO` \| `WARNING` \| `ERROR` | `INFO` |

Promenljiva okruženja `KONVERTER_DNEVNIK_NIVO` ima prednost (za dijagnostiku kod korisnika). Promena važi od sledećeg
pokretanja, ili odmah: `applog.log.setLevel(applog.level_from_settings())`.

Za prozor podešavanja (#settings_dialog, opciono): Segmented „Dnevnik: Uobičajen / Detaljan“ → `INFO` / `DEBUG`
(čuvati čitanjem celog JSON-a i dopisivanjem samo `dnevnik_nivo`) i FlatButton „Otvori fasciklu dnevnika“ →
`applog.open_log_folder()`.

## Prevodi (i18n_en.py, MESSAGES)

```python
    "Aplikacija": "Application",
    "Arhitektura": "Architecture",
    "Jezik": "Language",
    "nije pronađen": "not found",
    "Došlo je do greške": "An error occurred",
    "Nema dovoljno memorije. Zatvori druge programe i pokušaj ponovo.":
        "Not enough memory. Close other programs and try again.",
    "Pristup fajlu nije dozvoljen. Proveri da fajl nije otvoren u drugom programu i da možeš da pišeš u tu fasciklu.":
        "Access to the file was denied. Make sure the file is not open in another program and that you can write to that folder.",
    "Fajl ili fascikla ne postoji. Možda je premeštena ili obrisana.":
        "The file or folder does not exist. It may have been moved or deleted.",
    "Na disku nema dovoljno mesta.": "There is not enough space on the disk.",
    "Nešto nije u redu u aplikaciji. Greška je zapisana u dnevnik; ako se ponavlja, kopiraj detalje i pošalji ih autoru.":
        "Something went wrong in the application. The error was written to the log; if it keeps happening, copy the details and send them to the author.",
    "Poruka: {msg}": "Message: {msg}",
    "Sistem": "System",
    "Dnevnik (poslednjih {n} linija)": "Log (last {n} lines)",
    "Detalji": "Details",
    "Kopiraj detalje": "Copy details",
    "Kopirano": "Copied",
    "Otvori fasciklu dnevnika": "Open log folder",
    "Fajl": "File",
    "Cilj": "Target",
    "Kopiraj detalje greške": "Copy error details",
    "Prikaži detalje greške…": "Show error details…",
```

(`Greška` i `Zatvori` već postoje.) `applog.py` namerno nema `t()` — samo `error_dialog.py`, pa `test_jezik.py`
(koji kopira `applog.py`) nije pogođen. `tools\i18n_check.py` za nova dva modula ne nalazi neumotan tekst; nedostaju
samo gornji prevodi.

## Build / instalacija

- PyInstaller: `error_dialog` i `win32clipboard` se otkrivaju sami (app.pyw uvozi `error_dialog`; pywin32 hook već
  postoji). Ako bi `win32clipboard` nedostajao: `--hidden-import win32clipboard`.
- `--windowed` build nema `stderr`: `sys.excepthook` tada samo beleži i prikazuje dijalog (podrazumevani ispis se preskače).
- Deinstalacija (#06): fascikla `%APPDATA%\Konverter\logs` pripada aplikaciji — brisati je zajedno sa `podesavanja.json`
  ako instaler briše korisničke podatke.

## Provera u gotovoj aplikaciji

1. `"%LOCALAPPDATA%\Programs\Konverter fajlova\Konverter fajlova.exe" --probna-greska thread` (i `tk`, `glavni`) →
   pojavi se „Došlo je do greške“; „Detalji“ prikazuje `ProbnaGreska: Probna greška (thread)`, podatke o sistemu i
   linije dnevnika; „Kopiraj detalje“ → nalepiti u Notepad; „Otvori fasciklu dnevnika“ otvara
   `%APPDATA%\Konverter\logs`. Kod `glavni` se aplikacija posle zatvaranja dijaloga gasi (to je neuhvaćena greška u glavnom thread-u).
2. Konvertovati pokvaren fajl (npr. tekstualni fajl preimenovan u `.pdf`, cilj Excel) → red u grešci → desni klik →
   „Kopiraj detalje greške“ → u clipboard-u su putanja, cilj, poruka, traceback, sistem i dnevnik.
3. `konverter.log` sadrži `Pokrenuto: {...}` i `ERROR … Konverzija nije uspela: …` sa traceback-om.
4. `set KONVERTER_DNEVNIK_NIVO=DEBUG` pre pokretanja → u dnevniku se pojavljuju i DEBUG linije.
