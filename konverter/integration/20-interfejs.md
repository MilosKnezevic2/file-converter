# 20 — Integracija, korak 2: interfejs

## Glavni prozor (app.pyw)

| Mesto | Šta je tu |
|---|---|
| Zaglavlje desno | traka: PDF alati (Ctrl+T), Istorija (Ctrl+H), Podešavanja (Ctrl+,), „?“ = spisak prečica (F1) |
| Red „PDF pretvori u“ | Word · PowerPoint · Excel · Slike (Ctrl+1…4); desno polje „Strane:“ (#03), kratka poruka levo od polja, duga greška ide u red sa savetom (crveno) |
| Red opcija cilja | PowerPoint: Slajdovi; Excel: Tabele (svaka u svoj list / sve u jedan / biram koje, #09); Slike: Format + Rezolucija (#08). Za Word red ne postoji |
| Red „Slike u PDF“ | samo kad su u listi slike: veličina strane + „Spoji u jedan PDF“ |
| Ispod saveta | oznaka „Posle konverzije u PDF: …  Podesi“ kad je uključen žig/brojevi/zaštita (#16) |
| Lista | kolone FAJL · KONVERZIJA · STRANE · STATUS. Dvoklik = pregled (#04), dvoklik na STRANE/F2 = izmena strana, Enter = otvori fajl, razmak = pregled, desni klik / Shift+F10 = meni (detalji greške #19, pregled, otvori, fascikla, strane, ukloni) |
| Dno | Pregled · Očisti listu · Otvori fasciklu · Konvertuj |

Lista, „Sačuvaj“ i dno se pakuju tako da se na najmanjem prozoru (720×620 pt) skuplja samo lista.

Opcije iz glavnog prozora odmah se upisuju u `podesavanja.json` (`excel_mode`, `slike_*`), a konverzija ih čita iz
fajla na početku serije (isto kao i opcije iz Podešavanja).

## Podešavanja

Izlaz · PDF · Posle konverzije (#11) · Konverzija (veličina slajda #10, broj procesa i topli proces #15) ·
OCR (#01) · Izgled (tema #13 sa pregledom uživo, „Otkaži“ vraća staru; jezik #14 — čuvanje ponovo otvara prozor) ·
Praćenje fascikli (#17) · Ažuriranje (#18) · Dnevnik (#19). Sekcije aplikacije su u `settings_sections.py`.
Posle „Sačuvaj“: praćenje se primenjuje, registar za pokretanje sa Windowsom se dira samo kad se izbor promeni,
nivo dnevnika važi odmah.

## Ostalo

- Vodeni žig/brojevi/zaštita posle konverzije: `batch_runner.Options.post = pdf_stamp.after_convert_post` (radi i u
  pomoćnim procesima i za spojene slike).
- Praćenje fascikli: poslovi idu u listu sa `Item.watch_target`, svojim izlazom i bez pitanja „Fajl već postoji“.
- CLI (cli.py): `--pozadina`, `--istorija`, `--alati [pdf…]`, `--pregled original [rezultat]`,
  `--probna-greska tk|thread|glavni` (zaobilazi jednu instancu kao i `--samotest`).
- Provera ažuriranja pri pokretanju (`update_ui.start_auto_check`), osim u samotestu.
- Pregled podržava i slike (privremeni PDF bez Office-a).
- `theme.configure_styles` boji i `H.*` stilove (prozor istorije).

## Build (za korak 3)

Novi modul `settings_sections.py` (običan uvoz). Preporuke iz beleški: `--hidden-import` za `tools_window`,
`pdf_tools`, `stamp_ui`, `pdf_stamp`, `win32crypt`, `pillow_heif`, `_pillow_heif`, `PIL.ImageTk`;
`--collect-submodules fontTools.subset fontTools.ttLib.tables`. `pystray` nije instaliran (bez njega `--pozadina`
samo minimizuje prozor).
