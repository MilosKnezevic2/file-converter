# 06 — Pravi instaler

Novi fajlovi (samo ovi): `installer\build.py`, `installer\setup_main.py`, `installer\deinstalacija_main.py`,
`installer\instalacija.py`, `installer\prozor.py`, `installer\README.md`, `konverter\tests\test_instaler.py`.
Detalji argumenata i ponašanja su u `installer\README.md`.

## Build

```powershell
py -I -X utf8 installer\build.py     # ~2 min; rezultat: dist\KonverterFajlova-setup-<verzija>.exe (~84 MB)
```

- Radi u `%TEMP%\kf_build` (PyInstaller keš ostaje tu za brži sledeći build; slobodno obrisati).
- Moduli iz `konverter\*.py` i paketi (`konverter\<x>\__init__.py`) se **automatski** dodaju kao
  `--hidden-import`; `.ico/.png/.gif/.json` iz `konverter\` kao podaci (ista relativna putanja u `_internal`).
  Novi moduli ne traže izmenu build-a. Novi spoljni paket koji se uvozi lenjo i ima podatke/DLL-ove:
  dodati ga u `COLLECT` ili `OPTIONAL_COLLECT` u `installer\build.py`.
- Nema novih zavisnosti za aplikaciju. Za build: `pyinstaller` (već instaliran, 6.22.3). Predlog:
  `requirements-build.txt` sa `pyinstaller==6.22.3` (nisam pravio jer nije moj fajl).

## Šta treba u tuđim fajlovima

### app.pyw — `--registruj-meni` / `--odjavi-meni` (obavezno da bi instaler registrovao meni)

Instaler posle instalacije poziva `"<exe>" --registruj-meni`, a deinstalacija `"<exe>" --odjavi-meni`
(timeout 60 s). Aplikacija mora to da obradi **pre pravljenja Tk prozora** i odmah izađe. `cli.py`
(funkcija za meni) to već ima; u `main()` u app.pyw, na samom početku:

```python
def main():
    args = sys.argv[1:]
    if args[:1] in (["--registruj-meni"], ["--odjavi-meni"]):
        import cli
        sys.exit(cli.run_menu_command(cli.parse(args)))   # bez prozora; vraća izlazni kod
    ...
```

`build.py` sam prepoznaje podršku (`"registruj-meni"`, `import cli` ili `from cli ` u app.pyw) i upisuje
`"menu": true` u `paket.json`; trenutni build je urađen kad app.pyw to još nije imao, pa je
`menu: false` i instaler meni **ne** poziva. Posle integracije samo ponovo pokrenuti build
(ili `build.py --meni da`). Ako aplikacija ne izađe u roku, instaler je ugasi i nastavi bez menija.

### version.py (opciono)

```python
PUBLISHER = "Konverter fajlova"   # ili ime autora; ide u „Instalirane aplikacije“ i u svojstva exe-a
```
Bez toga se koristi `APP_NAME`.

### Automatsko ažuriranje (za funkciju ažuriranja)

```python
subprocess.Popen([str(setup_exe), "--tiho", "--pokreni", "--dnevnik", str(log)],
                 creationflags=0x00000008, close_fds=True)   # DETACHED_PROCESS
root.destroy()   # pa izaći; inače setup pošalje WM_CLOSE i posle 10 s ugasi aplikaciju na silu
```
Izlazni kod setup-a: 0 uspeh, 1 greška, 2 nema paketa. Dnevnik dobija red
`… setup OK <verzija> <fascikla>` ili `… setup GREŠKA <poruka>`. Instalacija ide u istu fasciklu
(čita se iz `InstallLocation` u registru), a izbor prečice na radnoj površini se zadržava.
Gde je aplikacija instalirana: `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\KonverterFajlova`
→ `InstallLocation`, `DisplayVersion`; ili `instalacija.json` pored exe-a.

### Zatvaranje aplikacije tokom nadogradnje

Instaler šalje `WM_CLOSE` prozorima procesa čiji je exe u instaliranoj fascikli (samo njima), čeka 10 s,
pa ih gasi. Kod `_on_close` koji pita „Konverzija u toku…“ to znači da će se posle 10 s aplikacija
ugasiti i bez odgovora. Ako se doda single-instance ili tray, neka WM_CLOSE i dalje zatvara aplikaciju.

## Podešavanja, registar, CLI

- Nema novih ključeva u `podesavanja.json`.
- Registar (prava instalacija): `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\<APP_ID>`.
- `setup.exe`: `--tiho`, `--bez-desktop-precice`, `--putanja <dir>`, `--pokreni`, `--dnevnik <fajl>`
  (+ skriveni za testove: `--paket`, `--app-id`, `--naziv`, `--start-meni-dir`, `--desktop-dir`,
  `--reg-koren`, `--podesavanja-dir`, `--bez-menija`).
- `Deinstaliraj.exe`: `--tiho`, `--obrisi-podesavanja`, `--dnevnik <fajl>` (+ skriveni `--putanja`).

## Postojeća ručna instalacija

`%LOCALAPPDATA%\Programs\Konverter fajlova` (bez `instalacija.json`) se prepoznaje po
`Konverter fajlova.exe` + `_internal` i zamenjuje; prečica `Konverter fajlova.lnk` na radnoj površini se
prepisuje istom. Posle toga postoji i stavka u „Instalirane aplikacije“.

## Kako se testira

- Automatski: `py -I -X utf8 konverter\tests\test_instaler.py` — jezgro na lažnom paketu (instalacija,
  nadogradnja dok aplikacija radi, odbijanje tuđe fascikle, premeštanje, deinstalacija), setup/deinstalacija
  iz komandne linije, prozor instalera, pa (ako postoji `dist\…setup….exe`) pravi setup.exe `--tiho` kao
  „KonverterFajlovaTest“ u `%TEMP%\kf_instaler`, samotest instalirane aplikacije (PDF→Excel, PDF→PowerPoint
  izmenjivi, sa `APPDATA` u %TEMP%), pravi `Deinstaliraj.exe --tiho --obrisi-podesavanja` i provera da je
  sve očišćeno. Registar testa je pod `HKCU\Software\KonverterFajlovaTest` i briše se.
- Ručno (prava instalacija): dvoklik na `dist\KonverterFajlova-setup-1.0.0.exe` → „Instaliraj“ →
  „Pokreni“. Proveriti Start meni („Konverter fajlova“), radnu površinu, „Podešavanja > Aplikacije >
  Instalirane aplikacije“ (naziv, verzija, ikona, veličina), pa „Deinstaliraj“ odatle (kvačica za
  podešavanja). Ponovno pokretanje setup-a dok aplikacija radi → pita pa zatvara i zamenjuje.
- `setup.exe` nije potpisan: kad se preuzme sa interneta, SmartScreen će prikazati upozorenje.
