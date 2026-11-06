# Konverter fajlova

Desktop aplikacija za Windows 11 (ARM64 i x64) koja pretvara fajlove lokalno, bez slanja na internet:

- **PDF → Word, PowerPoint (izmenjivi ili kao slike), Excel (tabele), slike (PNG/JPG)**
- **Word, PowerPoint, Excel, slike → PDF** (kvalitet, PDF/A, spajanje slika u jedan PDF)
- OCR za skenirane PDF-ove (PP-OCR: latinica i ćirilica, podebljano/kurziv; rezerva Windows OCR) sa
  strukturom strane: prave tabele (i bez ivica, sa spojenim ćelijama) u Wordu, Excelu i PowerPointu,
  formule kao prave Word jednačine, naslovi, liste i slike na svom mestu,
  automatska kontrola kvaliteta posle konverzije, izbor strana, PDF i Office fajlovi sa lozinkom
- PDF alati (spajanje, deljenje, smanjivanje, rotacija i redosled strana), vodeni žig, brojevi
  strana, zaštita PDF-a lozinkom
- pregled pre i posle, istorija konverzija, praćenje fascikli, meni desnog klika u Exploreru,
  tamni režim, srpski i engleski interfejs, automatsko ažuriranje, dnevnik grešaka

Office konverzije koriste instalirani Microsoft Word, Excel i PowerPoint (skrivene instance preko
COM-a); ostalo radi u Pythonu (PyMuPDF, pypdfium2, python-pptx, openpyxl, Pillow).

## Pokretanje iz izvora

Potreban je Python 3.13 za Windows ARM64 (komanda `py`).

```powershell
py -m pip install -r konverter\requirements.txt
py -I -X utf8 konverter\ocr_models.py   # OCR i struktura strane (~300 MB, jednom; bez njih Windows OCR)
# model formula (~330 MB) pravi tools\formule_onnx.py (uputstvo u zaglavlju); bez njega formule ostaju slike
py konverter\app.pyw                 # ili dvoklik na „Pokreni konverter.bat“
```

Argumenti komandne linije su opisani u `konverter\cli.py` (`--u docx --odmah fajl.pdf`, `--alati`,
`--istorija`, `--pozadina`, `--samotest …`).

## Testovi

Svaka funkcija ima samostalnu skriptu koja na kraju ispisuje „OK“:

```powershell
py -I -X utf8 konverter\tests\test_integracija.py
py -I -X utf8 tools\i18n_check.py    # svi tekstovi imaju engleski prevod (nalaza: 0)
```

Testovi koji pokreću Word, Excel ili PowerPoint rade samo uz `KF_WORD=1` ili `--office`.

## Instaler

```powershell
py -m pip install pyinstaller
py -I -X utf8 installer\build.py      # nekoliko minuta; radi u %TEMP%\kf_build
```

Arhitektura instalera je ona Pythona koji pokreće build: `py` daje ARM64, a Python 3.13 x64
(`%LOCALAPPDATA%\Programs\Python\Python313-x64\python.exe`) daje `…-setup-<verzija>-x64.exe`.
Build preuzima PP-OCR modele (uz SHA-256 proveru) i potpisuje fajlove ako je podešen `KF_SIGN_PFX`
ili `KF_SIGN_THUMB`.

Rezultat je `dist\KonverterFajlova-setup-<verzija>.exe`: instalacija za trenutnog korisnika, bez
administratorskih prava, sa prečicama, stavkom u „Instalirane aplikacije“ i menijem desnog klika.
Detalji (argumenti `setup.exe`, deinstalacija, šta build pakuje) su u `installer\README.md`.
Proveru instalera sa probnim imenom u `%TEMP%` radi `konverter\tests\test_instaler.py`.

## Struktura

- `konverter\` — aplikacija (`app.pyw` je ulaz, `converter.py` jezgro konverzije, ostali moduli
  po funkciji), `konverter\tests\` testovi, `konverter\integration\` beleške o funkcijama
- `installer\` — build i instaler
- `tools\i18n_check.py` — provera prevoda
