# Instaler Konvertera fajlova

Samoraspakujući `setup.exe` napravljen PyInstaller-om (bez Inno Setup-a). Instalacija je po
korisniku, bez administratorskih prava.

## Build

```powershell
py -I -X utf8 installer\build.py            # pun build (nekoliko minuta)
py -I -X utf8 installer\build.py --clean    # i bez PyInstaller keša
py -I -X utf8 installer\build.py --meni ne  # paket ne poziva --registruj-meni
```

Radi u `%TEMP%\kf_build` (kratka putanja), a rezultat je
`dist\FileConverter-Setup-<verzija>-<arm64|x64>.exe` (npr. `dist\FileConverter-Setup-1.4.0-arm64.exe`).

Koraci:
1. aplikacija: PyInstaller onedir, `--windowed`, ikona, `--paths konverter`, `--hidden-import` za
   **svaki** modul/paket iz `konverter\` (skenira se automatski, osim `tests`, `integration`),
   ikone/slike/JSON iz `konverter\` kao podaci; pymupdf bez `mupdf-devel`, fontTools.subset, win32crypt,
   PIL.ImageTk, tkinterdnd2 (hook samo za win-arm64), winrt i pillow_heif ako su instalirani, pystray ako
   je instaliran; isključeni su Pythonwin, nekorišćeni delovi lxml-a/stdlib-a i pdfplumber/pdfminer/
   cryptography (`EXCLUDE`); posle build-a se brišu Tcl vremenske zone, poruke i suvišne kodne strane
   (`PRUNE`) — vidi `konverter\integration\15-brzina.md`, odeljak 5;
2. `Deinstaliraj.exe` (onefile, mali);
3. `paket.zip` = `paket.json` (naziv, APP_ID, verzija, ime exe-a, da li aplikacija zna `--registruj-meni`)
   + `app/` (onedir fascikla + `Deinstaliraj.exe`);
4. `setup.exe` (onefile) sa ugrađenim `paket.zip`.

Da li se posle instalacije poziva `"<exe>" --registruj-meni` određuje se automatski: samo ako
`app.pyw` obrađuje taj argument (sam ili preko `cli.py`).

## setup.exe

| Argument | Značenje |
|---|---|
| (ništa) | prozor: dobrodošlica, fascikla, prečica na radnoj površini, napredak, „Pokreni“ |
| `--tiho` | bez prozora (automatsko ažuriranje); izlazni kod 0 = uspeh, 1 = greška, 2 = nema paketa |
| `--bez-desktop-precice` | ne pravi (i ukloni postojeću) prečicu na radnoj površini |
| `--putanja <dir>` | druga fascikla (podrazumevano prethodna lokacija ili `%LOCALAPPDATA%\Programs\File Converter`) |
| `--pokreni` | posle instalacije pokreni aplikaciju (korisno uz `--tiho`) |
| `--dnevnik <fajl>` | dopiši `OK <verzija> <fascikla>` ili `GREŠKA <poruka>` |

Instalacija:
- raspakuje u `<fascikla>.novo`, pa staru verziju premešta u `<fascikla>.staro` i novu na njeno mesto;
  ako neki fajl ne može da se pomeri (drži ga antivirus ili drugi program), sve se vraća i stara
  verzija ostaje cela (pokvaren paket ili zaključan fajl ne kvare instalaciju);
- fascikla iz registra bez `instalacija.json` (ostatak prekinute instalacije) prihvata se kao naša;
- kad je nova fascikla drugačija od stare, pita i za aplikaciju koja radi iz stare fascikle;
- ako aplikacija iz te fascikle radi, zatvara je (WM_CLOSE, pa posle 10 s na silu) — samo procese
  čiji je exe u toj fascikli;
- briše samo fajlove koje je sama instalirala (`instalacija.json`); stara ručna instalacija
  (`File Converter.exe` + `_internal`) se prepoznaje i zamenjuje; u tuđu fasciklu koja nije prazna
  ne instalira;
- Start meni prečica, prečica na radnoj površini (pri nadogradnji samo ako je korisnik nije obrisao);
- `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\<APP_ID>`: DisplayName, DisplayVersion,
  DisplayIcon, Publisher, InstallLocation, UninstallString, QuietUninstallString, InstallDate,
  EstimatedSize, NoModify, NoRepair;
- `"<exe>" --registruj-meni` (ako ga aplikacija podržava; neuspeh ne obara instalaciju).

Skriveni argumenti za testove: `--paket <zip>`, `--app-id`, `--naziv`, `--start-meni-dir`,
`--desktop-dir`, `--reg-koren`, `--podesavanja-dir`, `--bez-menija`.

## Deinstaliraj.exe

U instaliranoj fascikli; poziva ga „Aplikacije > Instalirane aplikacije“. Kopira se u `%TEMP%` i
nastavlja odatle, pa obriše i samog sebe. Zatvara aplikaciju, poziva `--odjavi-meni`, briše prečice,
svoje fajlove i ključ u registru. Podešavanja i istorija (`%APPDATA%\Konverter`) ostaju, osim uz
kvačicu „Obriši i podešavanja i istoriju“ ili `--obrisi-podesavanja`. Ostali argumenti: `--tiho`,
`--dnevnik <fajl>`.

## Fajlovi

- `instalacija.py` — jezgro bez prozora (install, uninstall, prečice, registar, procesi)
- `setup_main.py` — ulaz za setup.exe
- `deinstalacija_main.py` — ulaz za Deinstaliraj.exe
- `prozor.py` — mali Tk prozor u stilu aplikacije (ui_common)
- `build.py` — build

Test: `py -I -X utf8 konverter\tests\test_instaler.py` (instalira kao „KonverterFajlovaTest“ u
`%TEMP%\kf_instaler`; deo sa pravim setup.exe radi samo posle build-a).
