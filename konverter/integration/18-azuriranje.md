# 18 — Automatsko ažuriranje

Novi fajlovi (samo ovi): `konverter\updater.py`, `konverter\update_ui.py`, `konverter\tests\test_azuriranje.py`.
Nema novih zavisnosti (samo `urllib`, `hashlib`, `subprocess` iz standardne biblioteke). Build ne traži izmenu
(`installer\build.py` sam dodaje nove module iz `konverter\`).

## Kako radi

1. Na adresi iz podešavanja (`azuriranje_url`) stoji manifest:
   ```json
   {"version": "1.2.0", "url": "https://…/KonverterFajlova-setup-1.2.0.exe",
    "sha256": "<64 hex>", "notes": "Šta je novo…", "min_version": null}
   ```
   - `notes` može biti i lista stringova (prikazuje se kao nabrajanje).
   - `min_version`: ako je trenutna verzija **starija** od nje, ažuriranje je obavezno — nema dugmeta
     „Preskoči ovu verziju“, a ranije preskakanje se ne poštuje („Kasnije“ i dalje postoji).
   - SHA-256 se pravi sa `(Get-FileHash dist\KonverterFajlova-setup-1.2.0.exe -Algorithm SHA256).Hash`.
2. `updater.check()` — semver poređenje (`1.2` = `1.2.0`, `1.2.0-beta.2 < 1.2.0-rc < 1.2.0`, `+build` se
   zanemaruje), timeout 8 s, manifest najviše 256 KB. Bez interneta / greška servera / loš manifest → `None`
   (i red u dnevniku); sa `raise_errors=True` → `updater.UpdateError` sa porukom za korisnika.
3. `updater.download()` — u `%TEMP%\KonverterFajlova-azuriranje\`, preko `.part` fajla, SHA-256 se računa
   tokom preuzimanja; pogrešan heš, prekid, prevelik fajl (> 1 GB) ili otkazivanje → `.part` se briše, greška.
   Već preuzet ispravan fajl se ne preuzima ponovo.
4. `updater.install(path, sha256, quit_app)` — **ponovo proveri heš** (pa tek onda pokreće), pokrene
   `setup.exe --tiho --pokreni --dnevnik %TEMP%\KonverterFajlova-azuriranje\setup-dnevnik.txt`
   (`DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP`, `close_fds`) — ugovor sa instalerom #06 — pa pozove
   `quit_app()` koji zatvara aplikaciju. Setup čeka zatvaranje (WM_CLOSE, posle 10 s na silu), instalira u
   istu fasciklu i ponovo pokrene aplikaciju.
5. Samo `https`; `http` je dozvoljen samo za `localhost`/`127.0.0.1`/`::1` (testovi). Isto važi za adresu
   instalera u manifestu i za svako HTTP preusmerenje (npr. https → http se odbija).

## Ključevi podešavanja (`podesavanja.json`)

| Ključ | Podrazumevano | Značenje |
|---|---|---|
| `azuriranje_url` | `""` | adresa manifesta; prazno = ažuriranje isključeno |
| `azuriranje_auto` | `true` | provera pri pokretanju, najviše jednom u 24 h |
| `azuriranje_poslednja_provera` | — | unix vreme poslednje automatske provere (sat vraćen unazad → proverava) |
| `azuriranje_preskocena` | — | verzija za koju je izabrano „Preskoči ovu verziju“ (novija verzija se opet nudi) |

`updater` upisuje svoje ključeve tako što učita ceo fajl, promeni svoje i sačuva (tuđi ključevi ostaju).
**Ali** `App._save()` u app.pyw i dalje prepisuje ceo fajl sa svoja 4 ključa i tako briše `azuriranje_*`
— isto kao u belešci 07/12: `_save()` mora da spaja (`s = load_settings(); s.update({...}); save_settings(s)`).
Bez toga se adresa za ažuriranje gubi pri svakom zatvaranju aplikacije.

## Šta treba dodati u app.pyw

### 1. Import (gore, uz ostale)

```python
import update_ui
```

### 2. Da li sme da se instalira (metoda klase `App`)

```python
    def _update_blocker(self) -> str | None:
        """Za update_ui: ažuriranje zatvara aplikaciju, pa ne sme usred konverzije."""
        return t("Sačekaj da se konverzija završi, pa pokušaj ponovo.") if self._busy() else None
```

`quit_app` je `self._on_close`: pošto `_update_blocker` sprečava instalaciju dok konverzija traje,
`_on_close` ne pita ništa — samo sačuva podešavanja i uradi `root.destroy()`. Ako se `_on_close` kasnije
promeni (npr. tray ili single-instance koji samo sakriva prozor), za `quit_app` dati funkciju koja stvarno
zatvara aplikaciju (`self._save(); self.root.destroy()`), jer bi setup posle 10 s ugasio proces na silu.

### 3. Automatska provera i sekcija u podešavanjima (na kraju `App.__init__`)

```python
        update_ui.start_auto_check(root, quit_app=self._on_close, can_install=self._update_blocker)
        try:
            import settings_dialog
            settings_dialog.register_section(t("Ažuriranje"),
                                             update_ui.section_factory(self._on_close, self._update_blocker))
        except ImportError:
            pass
```

`start_auto_check` ništa ne radi ako adresa nije podešena, ako je automatska provera isključena ili ako je
provera već bila u poslednja 24 h; inače posle 4 s u pozadinskom thread-u proveri (i obriše stare preuzete
instalere) i, ako postoji novija nepreskočena verzija, otvori dijalog. Bez interneta ćuti.
U `--samotest` režimu provera ne smeta (adresa u testnom `APPDATA` je prazna), ali može da se preskoči:
`if args[:1] != ["--samotest"]: update_ui.start_auto_check(...)` — tada poziv premestiti u `main()` posle
`app = App(root)`.

### 4. Ručna provera iz menija (ako postoji meni „Pomoć“ / „O aplikaciji“, beleška 05)

```python
    update_ui.check_now(self.root, quit_app=self._on_close, can_install=self._update_blocker)
```
Bez podešene adrese prikazuje poruku „Adresa za ažuriranje nije podešena.“; nema novije → „Imaš najnoviju
verziju (1.0.0).“; novija → dijalog.

### 5. (Opciono) poruka posle ažuriranja

`updater.last_install_result()` vraća poslednji red dnevnika setup-a kao `("OK", "1.2.0 C:\…")` ili
`("GREŠKA", "<poruka>")`. Npr. u statusnoj traci pri pokretanju, ako je `OK` i verzija jednaka `__version__`:
`t("Ažurirano na verziju {v}.", v=__version__)`, pa obrisati dnevnik (`updater.install_log().unlink(missing_ok=True)`).

## API (za druge module)

| Poziv | Šta radi |
|---|---|
| `updater.check(current=__version__, url=None, timeout=8, raise_errors=False) -> UpdateInfo \| None` | `url=None` = iz podešavanja |
| `updater.auto_check(now=None)` | provera „jednom dnevno“, upisuje vreme, poštuje preskočenu verziju |
| `updater.download(info, progress=None, cancel=None, dest_dir=None) -> Path` | `progress(primljeno, ukupno\|None)`, `cancel` = `threading.Event` ili funkcija |
| `updater.install(path, sha256=None, quit_app=None, runner=None)` | `runner` zamena za `subprocess.Popen` (testovi) |
| `updater.UpdateInfo` | `version, url, sha256, notes, min_version, current`, svojstvo `mandatory` |
| `updater.UpdateError`, `updater.UpdateCancelled` | poruke su već prevedene (`t()`) |
| `update_ui.UpdateDialog(parent, info, quit_app, can_install).run()` / `show_update(...)` | modalno; `result`: `install`/`later`/`skip`/`None` |
| `update_ui.start_auto_check(root, quit_app, can_install, delay_ms=4000)` | vidi gore |
| `update_ui.check_now(parent, quit_app, can_install, url=None, on_result=None)` | ručna provera |
| `update_ui.section_factory(quit_app, can_install)` | sekcija za `settings_dialog.register_section` |

## Prevodi (i18n_en.MESSAGES)

```python
    "Ažuriranje": "Updates",
    "Dostupna je nova verzija {v}": "Version {v} is available",
    "Trenutna verzija: {v}": "Current version: {v}",
    "Ovo ažuriranje je obavezno.": "This update is required.",
    "Šta je novo": "What's new",
    "Nema beleški uz ovo izdanje.": "No release notes for this version.",
    "Preuzmi i instaliraj": "Download and install",
    "Kasnije": "Later",
    "Preskoči ovu verziju": "Skip this version",
    "Otkazujem…": "Cancelling…",
    "Preuzimam…": "Downloading…",
    "Preuzimanje nije uspelo: {err}": "Download failed: {err}",
    "Preuzimanje je otkazano.": "Download cancelled.",
    "Preuzeto {a} od {b}": "Downloaded {a} of {b}",
    "Preuzeto {a}": "Downloaded {a}",
    "Pokušaj ponovo": "Try again",
    "Pokrećem instalaciju… Aplikacija će se zatvoriti i ponovo otvoriti.":
        "Starting the installer… The app will close and reopen.",
    "Dostupna je verzija {v}.": "Version {v} is available.",
    "Imaš najnoviju verziju ({v}).": "You have the latest version ({v}).",
    "Adresa za proveru (manifest)": "Update address (manifest)",
    "Prazno = ažuriranje je isključeno. Dozvoljene su samo https adrese.":
        "Empty = updates are off. Only https addresses are allowed.",
    "Proveri automatski pri pokretanju (najviše jednom dnevno)": "Check automatically at startup (at most once a day)",
    "Poslednja automatska provera: {when}": "Last automatic check: {when}",
    "Proveri sada": "Check now",
    "Ažuriranje: {err}": "Updates: {err}",
    "Prvo upiši adresu za proveru.": "Enter the update address first.",
    "Proveravam…": "Checking…",
    "Adresa nije ispravna: {url}": "Invalid address: {url}",
    "Dozvoljene su samo https adrese: {url}": "Only https addresses are allowed: {url}",
    "Server je vratio grešku {code}.": "The server returned error {code}.",
    "Server ne odgovara (isteklo vreme).": "The server is not responding (timed out).",
    "Server za ažuriranje nije dostupan. Proveri internet vezu.":
        "The update server is unreachable. Check your internet connection.",
    "Manifest ažuriranja nije ispravan.": "The update manifest is invalid.",
    "Adresa za ažuriranje nije podešena.": "The update address is not set.",
    "Provera ažuriranja nije uspela: {err}": "Update check failed: {err}",
    "Fajl za ažuriranje je prevelik.": "The update file is too large.",
    "Preuzimanje je prekinuto pre kraja. Pokušaj ponovo.": "The download stopped before the end. Try again.",
    "Preuzeti fajl nije ispravan (SHA-256 se ne poklapa) i obrisan je.":
        "The downloaded file is invalid (SHA-256 mismatch) and was deleted.",
    "Instaler nije pronađen: {path}": "Installer not found: {path}",
    "Instaler ne može da se pokrene: {err}": "The installer cannot be started: {err}",
    "Sačekaj da se konverzija završi, pa pokušaj ponovo.": "Wait for the conversion to finish, then try again.",
    "Ažurirano na verziju {v}.": "Updated to version {v}.",
```

## CLI

Nema novih argumenata aplikacije. Koristi se postojeći `setup.exe --tiho --pokreni --dnevnik <fajl>` (#06).

## Objavljivanje nove verzije (za autora)

1. Podići `__version__` u `version.py`, `py -I -X utf8 installer\build.py`.
2. Postaviti `dist\KonverterFajlova-setup-<v>.exe` na https server (npr. GitHub Releases).
3. Ažurirati manifest (`version`, `url`, `sha256`, `notes`) i postaviti ga na stalnu adresu koja se upisuje
   u `azuriranje_url` (npr. `https://…/konverter/manifest.json`). Manifest postaviti **posle** instalera.
4. Podrazumevanu adresu za sve korisnike (umesto praznog) moguće je dodati kasnije, npr. konstantom
   `UPDATE_URL` u version.py i `configured_url()` da je koristi kad ključ ne postoji — sada nije urađeno jer
   adresa još ne postoji.

## Kako se testira

- Automatski: `py -I -X utf8 konverter\tests\test_azuriranje.py` (manje od minut; `KF_KEEP=1` ostavlja snimke prozora
  u `%TEMP%\kf_azuriranje`). Lokalni `http.server` na 127.0.0.1: semver poređenje, dozvoljene adrese,
  manifest (novija/ista/starija, obavezna, BOM, lista beleški, 6 vrsta neispravnih), 404, preusmerenje na
  http (odbijeno) i relativno (radi), nedostupan server i server koji ne odgovara (timeout 1 s), preuzimanje
  (napredak, dobar heš, loš heš → obrisan, keš, ime bez .exe, otkazivanje, prekid veze), install sa lažnim
  pokretačem (tačni argumenti i flagovi, izmenjen fajl se ne pokreće, greška pokretanja), dnevnik setup-a,
  podešavanja (24 h, preskočena/obavezna verzija, tuđi ključevi ostaju), dijalog (preuzimanje → instalacija,
  loš heš, otkazivanje, konverzija u toku, preskakanje, obavezno), sekcija podešavanja i automatska provera.
  Podešavanja idu u `%TEMP%\kf_azuriranje\podesavanja.json` — pravi fajl se ne dira.
- Ručno u gotovoj aplikaciji (posle integracije i build-a):
  ```powershell
  mkdir $env:TEMP\kf_upd; cd $env:TEMP\kf_upd
  copy <putanja>\dist\KonverterFajlova-setup-1.0.1.exe setup.exe   # build sa podignutom verzijom
  $h = (Get-FileHash setup.exe -Algorithm SHA256).Hash.ToLower()
  '{"version":"1.0.1","url":"http://127.0.0.1:8765/setup.exe","sha256":"' + $h + '","notes":"Probno."}' | Set-Content manifest.json -Encoding utf8
  py -m http.server 8765 --bind 127.0.0.1
  ```
  U aplikaciji: Podešavanja → Ažuriranje → adresa `http://127.0.0.1:8765/manifest.json` → „Proveri sada“ →
  dijalog „Dostupna je nova verzija 1.0.1“ → „Preuzmi i instaliraj“ → aplikacija se zatvara, posle nekoliko
  sekundi se otvara nova (proveriti `DisplayVersion` u „Instalirane aplikacije“ i
  `%TEMP%\KonverterFajlova-azuriranje\setup-dnevnik.txt`). Automatsku proveru isprobati brisanjem ključa
  `azuriranje_poslednja_provera` iz `%APPDATA%\Konverter\podesavanja.json` i ponovnim pokretanjem.
  Pogrešan heš: promeniti jedan znak u `sha256` u manifestu → „Preuzeti fajl nije ispravan…“.

## Ograničenja

- Pravi `setup.exe --tiho` nije pokretan iz ovog testa (install je testiran lažnim pokretačem); celu petlju
  sa pravim instalerom treba proveriti ručno po uputstvu gore, jer bi zamenio instaliranu aplikaciju.
- Nema potpisa instalera: integritet se oslanja na https + SHA-256 iz manifesta sa istog servera (ko
  kontroliše server, kontroliše i heš). Za jaču zaštitu trebalo bi potpisati manifest (npr. Ed25519) —
  to bi tražilo dodatni paket ili ručnu implementaciju.
- Proxy: koristi se sistemski proxy (urllib ga čita iz registra); proxy sa autentikacijom nije podržan.
