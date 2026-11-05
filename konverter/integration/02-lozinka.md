# 02 — PDF i Office fajlovi sa lozinkom

Kad fajl traži lozinku, aplikacija otvori mali dijalog („Fajl je zaštićen lozinkom“), korisnik
upiše lozinku (3 pokušaja), a „Primeni na sve preostale fajlove“ pamti lozinku do kraja serije.
Lozinke se **nigde ne čuvaju** (ni u podešavanjima, ni u dnevniku).

Novi fajlovi (gotovi, ništa u njima ne treba menjati):

| Fajl | Sadržaj |
|---|---|
| `konverter/pdf_password.py` | prepoznavanje šifrovanja, otključavanje PDF-a, otvaranje Office fajlova sa lozinkom, tok sa pitanjem |
| `konverter/password_dialog.py` | modalni Tk dijalog + most između pozadinskog i glavnog thread-a |
| `konverter/tests/test_lozinka.py` | testovi (PDF, tok, dijalog, pravi Word/Excel/PowerPoint); `--bez-office` preskače Office |

Nove zavisnosti: **nema** (PyMuPDF i pywin32 su već tu; OLE kontejner čita mali čitač u Pythonu).
Novi ključevi podešavanja: **nema** (namerno — lozinka se ne pamti između pokretanja).

## Šta je isprobano na ovom računaru (Microsoft 365, ARM64)

Šifrovani fajlovi napravljeni kroz Office COM (`.docx .doc .xlsx .xls .pptx .ppt`):

| Program | Kako se pravi šifrovan fajl | Kako se otvara sa lozinkom | Bez lozinke / pogrešna |
|---|---|---|---|
| Word | `doc.Password = "x"` pa `SaveAs2(...)`. **`SaveAs2(Password=...)` Word preko pywin32 tiho ignoriše** (fajl ostane nešifrovan). | `Documents.Open(..., PasswordDocument="x")` | `PasswordDocument=""` → **skriveni prozor „Password“, instanca visi**. Pogrešna → odmah greška „The password is incorrect…“ (scode -2146822880). |
| Excel | `wb.SaveAs(path, fmt, "x")` | **`Workbooks.Open(path, 0, True, pythoncom.Empty, "x")` — lozinka MORA kao 5. pozicioni argument.** Imenovani `Password="x"` (i tačan!) Excel ignoriše i otvori prozor „Password“. `pythoncom.Missing` na mestu `Format` pomeri argumente (opet prozor). | Prazna ili pogrešna (pozicijski) → odmah greška „The password you supplied is not correct…“. |
| PowerPoint | `pres.Password = "x"` pa `SaveAs` | `Presentations.Open("C:\\…\\fajl.pptx::x", ReadOnly=True, Untitled=False, WithWindow=False)` | `"fajl.pptx::"` (prazna) → prozor „Password“, visi. Pogrešna → odmah greška „Reenter the password…“ (E_FAIL). |

Zaključak: Office-u se **uvek šalje neka lozinka**. Kad je nemamo, šalje se lažna
`pdf_password.NO_PASSWORD` („kv-bez-lozinke“): nešifrovani fajlovi se normalno otvore (Office
je ignoriše), a šifrovani odmah bace grešku umesto da otvore nevidljiv prozor. Zato je izmena
ispod korisna i bez dijaloga: **trenutni `converter.py` na šifrovanom Word/Excel/PowerPoint fajlu
visi** dok ga watchdog ne prekine („Excel je otvorio prozor „Password“…“), jer šalje
`PasswordDocument=""` i imenovani `Password=""`.

Greška pri otvaranju se prepoznaje kao „pogrešna lozinka“ po tome što je fajl šifrovan
(`is_encrypted`), a ne po tekstu poruke — tekst zavisi od jezika Office-a.

`.xls` sa zaštićenom strukturom radne sveske (`wb.Protect("abc", True)`) Excel šifruje
podrazumevanom lozinkom („VelvetSweatshop“): `is_encrypted` vraća True, ali se fajl otvara bez
pitanja. Zato tok uvek **prvo proba bez lozinke**, a pita tek kad to ne uspe (isprobano).

PDF: PyMuPDF `needs_pass`, `authenticate(lozinka)` (radi i korisnička i vlasnička lozinka),
`save(encryption=PDF_ENCRYPT_NONE)`. PDF sa samo vlasničkom lozinkom (zabrana štampe/kopiranja)
otvara se praznom lozinkom: ne pita se ništa, ali se svejedno pravi nešifrovana kopija da Word ne
bi odbio fajl.

## API — `pdf_password.py`

| Funkcija | Šta radi |
|---|---|
| `is_encrypted(path, include_restricted=False) -> bool` | PDF: `needs_pass` (sa `include_restricted=True` i PDF koji ima samo vlasničku lozinku). `.docx/.xlsx/.pptx/.docm/…`: OLE kontejner sa tokom `EncryptedPackage`. `.doc`: FIB zastavica `fEncrypted`. `.xls`: zapis `FILEPASS`. `.ppt`: `CurrentUserAtom.headerToken == 0xF3D1C4DF`. `.odt/.ods/.odp`: `encryption-data` u manifestu. Nikad ne baca izuzetak (greška → `False` + `log.exception`). |
| `unlock_pdf(src, password, dst) -> Path` | Dešifrovana kopija. Prvo proba praznu lozinku. Bez lozinke → `PasswordError("PDF je zaštićen lozinkom.")`, pogrešna → `PasswordError("Lozinka nije tačna.")`. |
| `unlocked_pdf(src, password)` | Context manager: kopija sa **istim imenom** u `%TEMP%\konv_pw_*` (pa izlaz dobija ime originala), briše se na izlazu. |
| `open_word(word, path, password=None, **extra)` / `open_excel(excel, path, password=None)` / `open_powerpoint(ppt, path, password=None)` | Otvaranje preko COM-a kroz `converter.retry`. Šifrovan fajl + greška → `PasswordError` („Fajl je zaštićen lozinkom.“ / „Lozinka nije tačna.“). Pad RPC-a (watchdog ubio instancu) se ne prijavljuje kao lozinka. |
| `with_password(attempt, ask, known=None, tries=3) -> (rezultat, lozinka)` | Proba `attempt(known)`, pa pita `ask(poruka|None) -> lozinka|None` najviše 3 puta. Odustajanje → `PasswordCancelled`, 3 pogrešne → `PasswordError("Lozinka nije tačna (3 pokušaja).")`. |
| `convert_protected(session, src, target, out_dir=None, ask=None, known=None, convert=None, **kw) -> (Path, lozinka|None)` | `converter.convert` sa lozinkom. Nešifrovan fajl ide pravo u `convert` (bez `password=`). PDF: otključa se u privremenu kopiju pa se konvertuje kopija; izlaz ide u `out_dir` ili **pored originala**. Office: `convert(..., password=...)`. `**kw` (`progress`, `ppt_mode`, `pages` iz beleške 03…) prolazi u `convert`. |

Izuzeci: `PasswordError(converter.ConversionError)` i `PasswordCancelled(PasswordError)` — pošto
su podklase `ConversionError`, `convert()` ih propušta nepromenjene.

## API — `password_dialog.py`

| | |
|---|---|
| `ask_password(parent, filename, error=None, apply_all=False) -> (lozinka|None, apply_all)` | Modalni dijalog, **samo iz glavnog thread-a**. Polje sa maskom „•“, „Prikaži lozinku“, „Primeni na sve preostale fajlove“, crvena poruka `error`, dugmad „Preskoči fajl“ / „Otvori“, Enter = Otvori, Esc / X = Preskoči. Prazno polje ne zatvara dijalog. Dugačko ime fajla se skraćuje u sredini. |
| `PasswordRequest(filename, error, apply_all)` | `.show(root)` (glavni thread) / `.wait(cancelled)` (pozadinski thread). |
| `ask_from_thread(post, filename, error=None, apply_all=False, cancelled=None)` | Iz pozadinskog thread-a: `post(("password", req))` i čekanje na `threading.Event`. |

**Mehanizam:** Tk se ne sme dirati iz pozadinskog thread-a. `_work` zato ne otvara dijalog nego
pošalje `("password", PasswordRequest)` u postojeći `self.events` red i čeka na `threading.Event`
(svakih 0,2 s proverava `self.cancel`). `_poll` (glavni thread, `root.after`) izvadi događaj i
pozove `req.show(self.root)`; modalni dijalog vrti svoju petlju (`wait_window`), a po zatvaranju
`show` postavi Event i pozadinski thread nastavlja. Dok je dijalog otvoren `_poll` se ne poziva
ponovo (sledeći `after` se zakazuje tek po povratku), pa watchdog ne radi — a `_work` i sam
gasi `self.started_at` dok čeka.

## Izmene u `converter.py` (isprobane na kopiji fajla sa pravim Office-om)

Sve izmene su proverene skriptom koja je zakrpila kopiju `converter.py` tačno ovim isečcima i
konvertovala `.docx .doc .xlsx .xls .pptx .ppt` sa lozinkom, `.xls` sa zaštićenom strukturom,
nešifrovan `.docx`, i šifrovan PDF → Word / PowerPoint (oba režima) / PDF sa vlasničkom lozinkom →
Word. Direktan `convert()` na šifrovanom fajlu bez lozinke sada za 2–3 s vraća
„Fajl je zaštićen lozinkom.“ umesto da visi.

1. `word_to_pdf` — zameni potpis i `Documents.Open` (ostatak funkcije ostaje):

```python
def word_to_pdf(session: OfficeSession, src: Path, dst: Path, password: str | None = None):
    import pdf_password

    doc = pdf_password.open_word(session.app("Word"), src, password)
```

2. `ppt_to_pdf`:

```python
def ppt_to_pdf(session: OfficeSession, src: Path, dst: Path, password: str | None = None):
    import pdf_password

    pres = pdf_password.open_powerpoint(session.app("PowerPoint"), src, password)
```

3. `excel_to_pdf`:

```python
def excel_to_pdf(session: OfficeSession, src: Path, dst: Path, password: str | None = None):
    import pdf_password

    excel = session.app("Excel")
    wb = pdf_password.open_excel(excel, src, password)
```

4. `convert` — novi parametar na kraju potpisa:

```python
def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, password: str | None = None) -> Path:
```

5. `convert` — odmah ispred `folder = Path(out_dir).resolve() if out_dir else src.parent`
(šifrovan PDF koji niko nije otključao: jasna greška umesto da Word otvori prozor za lozinku):

```python
    if kind == PDF:
        import pdf_password

        if pdf_password.is_encrypted(src):  # app ga prvo otključa (pdf_password.convert_protected)
            raise pdf_password.PasswordError("PDF je zaštićen lozinkom.")
```

6. `convert` — Office → PDF prosleđuje lozinku:

```python
            _via_temp_copy(session, lambda s, a, b: fn(s, a, b, password), src, dst)
```

`pdf_password` se uvozi **unutar funkcija** (kao `pdf_pptx`), jer `pdf_password` na vrhu uvozi
`converter` (zbog `ConversionError`).

Ako je beleška 03 (strane) već ugrađena: `convert_protected` prosleđuje `pages=` kroz `**kw`, a
`selected_copy` tada radi nad već otključanom kopijom — ništa dodatno ne treba.

## Izmene u `app.pyw`

1. Uvoz, uz ostale (posle `import converter as cv`):

```python
import pdf_password  # noqa: E402
from password_dialog import ask_from_thread  # noqa: E402
```

2. `App.__init__` — za samotest (vidi CLI ispod):

```python
        self.test_password: str | None = None   # --lozinka u --samotest režimu
```

3. `_work` — posle `self.session = session` (pre spoljnog `try:`):

```python
        remembered = self.test_password   # lozinka sa „Primeni na sve preostale fajlove“
        apply_all = False
```

a umesto postojeća tri reda `dst = cv.convert(...)` / `progress=...` / `post(("done", it, dst))`
u unutrašnjem `try:` bloku (uvučeno 20 razmaka, kao i original):

```python
                    def ask(error, it=it):
                        nonlocal apply_all
                        if self.test_password is not None:  # samotest: nema ko da kuca
                            return None
                        self.started_at = None  # watchdog ne meri vreme dok korisnik kuca
                        password, apply_all = ask_from_thread(post, it.path.name, error, apply_all,
                                                              cancelled=lambda: self.cancel)
                        self.started_at = time.time()
                        return password

                    dst, used = pdf_password.convert_protected(
                        session, it.path, it.target, out_dir, ask=ask, known=remembered, ppt_mode=ppt_mode,
                        progress=lambda d, total, it=it: post(("page", it, d, total)))
                    if used and apply_all:
                        remembered = used
                    post(("done", it, dst))
```

Postojeći `except Exception as e:` ostaje kakav jeste: odustajanje (`PasswordCancelled`) i
3 pogrešne lozinke dolaze kao greška sa porukom („Preskočeno: fajl je zaštićen lozinkom.“,
„Lozinka nije tačna (3 pokušaja).“), pa je red crven i „Konvertuj“ ga može ponoviti; ako je
korisnik kliknuo „Otkaži“ dok je dijalog čekao, grana `if self.cancel` ga označi kao otkazan.

4. `_poll` — na početak `while True:` petlje, odmah posle `ev = self.events.get_nowait()`:

```python
                if ev[0] == "password":
                    ev[1].show(self.root)   # modalni dijalog; pozadinski thread čeka odgovor
                    continue
```

(mora pre `kind, it = ...`, jer drugi element nije `Item`, pa `_update_row` ne sme da ga dobije).

5. (Opciono) u listi označi šifrovane fajlove u `_row`, za status `"waiting"`:
`t("Čeka · zaštićen lozinkom")` kada je `pdf_password.is_encrypted(it.path)` (rezultat keširaj u
`Item`, npr. novo polje `locked: bool | None = None`, jer se `_row` zove često).

### CLI (samotest)

`--samotest <log> <cilj> [--lozinka <lozinka>] fajl1 fajl2…` — u `_self_test` pre `_add_paths`:

```python
    if files[:1] == ["--lozinka"]:
        app.test_password, files = files[1], files[2:]
```

Sa `--lozinka` se ta lozinka proba za svaki šifrovan fajl i dijalog se nikad ne otvara (pogrešna
lozinka → status `error` u logu). Bez `--lozinka` šifrovan fajl u samotestu otvara dijalog —
zato ga u automatskim proverama uvek navedi.

## Build

Ništa posebno: `pdf_password` i `password_dialog` se uvoze iz `app.pyw`, pa ih PyInstaller sam
pakuje; PyMuPDF i pywin32 su već u buildu.

## i18n ključevi (za `i18n_en.py`)

„Fajl je zaštićen lozinkom“, „Upiši lozinku da bi fajl mogao da se konvertuje.“, „Prikaži lozinku“,
„Primeni na sve preostale fajlove“, „Otvori“, „Preskoči fajl“,
„Upiši lozinku ili klikni „Preskoči fajl“.“, „PDF je zaštićen lozinkom.“, „Lozinka nije tačna.“,
„Fajl je zaštićen lozinkom.“, „Ne mogu da otvorim PDF: {e}“,
„Zapamćena lozinka ne odgovara ovom fajlu.“, „Lozinka nije tačna. Preostalo pokušaja: {n}.“,
„Lozinka nije tačna ({n} pokušaja).“, „Preskočeno: fajl je zaštićen lozinkom.“,
(opciono) „Čeka · zaštićen lozinkom“.

## Kako testirati

Automatski: `py -I -X utf8 konverter\tests\test_lozinka.py` (≈2–4 min sa Office-om;
`--bez-office` za brzu proveru). Pravi fajlove u `%TEMP%\kf_lozinka` i briše ih.

U gotovoj aplikaciji:

1. Napravi probne fajlove (lozinka `Tajna123`): u Wordu *File → Info → Protect Document →
   Encrypt with Password*, isto u Excelu i PowerPointu; za PDF npr.
   `py -c "import pymupdf; d=pymupdf.open(); d.new_page().insert_text((72,72),'x'); d.save('z.pdf', encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw='Tajna123', owner_pw='o')"`.
2. Prevuci sve u aplikaciju → „Konvertuj“. Za prvi šifrovan fajl iskoči dijalog sa imenom fajla.
3. Upiši pogrešnu lozinku → dijalog se vrati sa „Lozinka nije tačna. Preostalo pokušaja: 2.“;
   posle 3 pogrešne red je crven sa „Lozinka nije tačna (3 pokušaja).“.
4. Upiši tačnu i štikliraj „Primeni na sve preostale fajlove“ → ostali fajlovi sa istom lozinkom
   prolaze bez pitanja; fajl sa drugom lozinkom pita ponovo („Zapamćena lozinka ne odgovara…“).
5. „Preskoči fajl“ / Esc → red „Preskočeno: fajl je zaštićen lozinkom.“, ostali se konvertuju.
6. Izlazni fajl ima ime originala (`ugovor.pdf` → `ugovor.docx`) i **nije** šifrovan.
7. Samotest: `"Konverter fajlova.exe" --samotest log.txt docx --lozinka Tajna123 z.pdf w.docx`.

## Poznata ograničenja

- PowerPoint lozinka ide u ime fajla (`fajl::lozinka`): lozinka koja sadrži `::` ne radi.
- `.xls` sa zaštićenom strukturom se prijavljuje kao šifrovan (`is_encrypted` = True), ali se
  otvara bez pitanja jer tok prvo proba bez lozinke.
- Šifrovani `.odt/.ods/.odp` se prepoznaju, ali otvaranje kroz Office sa lozinkom nije
  isprobano (Office ovde ne pravi šifrovan ODF).
- IRM/RMS zaštićeni Office fajlovi takođe imaju `EncryptedPackage`: biće prijavljeni kao fajlovi
  sa lozinkom, a nijedna lozinka ih neće otvoriti (posle 3 pokušaja greška).
- Lozinka za izmenu („write reservation“) se ne traži: fajlovi se otvaraju samo za čitanje.
