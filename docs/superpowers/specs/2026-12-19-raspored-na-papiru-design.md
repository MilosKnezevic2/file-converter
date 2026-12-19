# Raspored slika na papiru: dizajn

Status: vlasnik ga je odobrio 2026-12-19 („Pomeram mišem“, zatim „Odgovara“). Zamenjuje dizajn `2026-12-19-vise-slika-po-strani-design.md`. Taj rad ostaje na grani `slike-po-strani` i ne spaja se.

## Namera i zašto
Vlasnik pravi PDF od slika za štampu. Pomoću dve vizitkarte (85 × 55 mm) na jednom A4 listu, na primer, hoće da sam odredi:
- **tačnu veličinu** svake slike u milimetrima;
- **gde** na papiru stoji svaka slika, pomerajući je mišem u **pregledu**;
- **papir**: A4 ili Letter, **uspravno ili položeno**.

Danas aplikacija ne dopušta ništa od toga: slika se samo smanji i centrira, jedna slika ide na jednu stranu, a orijentacija nije izložena u prozoru. Vlasnik kaže: „nisam fleksibilan… to mi je sada najvažnije“.

## Ciljevi
- Prozor **„Rasporedi na papiru“** sa pregledom papira u razmeri. Pregled prikazuje tačno ono što ide u PDF.
- Svaka slika ima veličinu u mm sa zaključanim odnosom stranica, brze mere, „Okreni 90°“ i broj kopija.
- Slike se pomeraju mišem i strelicama, uz lepljenje za ivice i upozorenje na preklapanje.
- Raspored može imati više strana: slika koja ne stane prelazi na sledeću stranu, a postoji i dugme za praznu stranu.
- „Napravi PDF“ pravi tačno taj raspored kroz uobičajenu konverziju: isto imenovanje, fascikla, istorija i traka sa rezultatom.

## Van obima
- Sečenje slika.
- Linije za sečenje.
- Tekst ili oblici na papiru.
- Papir drugih veličina (A5, A3, po meri).
- Pamćenje položaja između pokretanja aplikacije.
- Isti prozor u Qt redizajnu. To dolazi kasnije, kroz zajedničko jezgro.

## Šta ne sme da se desi
- PDF se razlikuje od pregleda, makar i za milimetar.
- Slika je razvučena ili isečena.
- Postojeća konverzija slika u PDF se menja za korisnika koji ne otvara novi prozor.
- Slika se uvećava iznad prirodne veličine bez znanja korisnika. Tačna mera u mm je izričit zahtev, pa je uvećanje tada dozvoljeno, ali sa napomenom (vidi Pravila).

## Pristupi (kako se gradi)
1. **Tk prozor u sadašnjoj aplikaciji, uz zajedničko jezgro rasporeda** (izabrano, moja odluka). Vlasniku ovo treba odmah, a sadašnja aplikacija je ona koju koristi. Model rasporeda i pravljenje PDF-a su bez Tk-a, pa Qt redizajn kasnije dobija samo novi prozor nad istim jezgrom.
2. **Qt prozor u redizajnu.** Odbačeno: redizajn nije objavljen, pa vlasnik ne bi mogao da ga koristi uskoro.
3. **Qt prozor koji sadašnja aplikacija pokreće kao zaseban proces.** Odbačeno: instaler bi narastao za PySide6, dodao bi se međuprocesni protokol, a prozor bi izgledao drugačije od ostatka aplikacije.

## Delovi i odgovornosti
- **`konverter/paper_layout.py`** (novo, bez Tk-a): model i pravila.
  - Papir: `"A4"`/`"Letter"` × `"portrait"`/`"landscape"`, mere u mm iz postojećih `images.PAGE_SIZES`.
  - `Placement`: izvorna slika (putanja i indeks okvira za TIFF), x, y, širina i visina u mm, `turned` (0/90) i indeks strane.
  - Početno slaganje, provera preklapanja, lepljenje i ograničenje na papir.
  - Brze mere i uklapanje slike u meru.
  - Ništa ne zna o prozoru; testovi ga koriste direktno.
- **`images.layout_to_pdf(layout, dst, progress=None, title=None) -> Path`**: pravi PDF tačno po modelu, sa istim ubacivanjem slika kao `images_to_pdf`.
  - JPEG ide bez ponovnog kodiranja, EXIF okretanje se poštuje, a providni delovi postaju beli.
  - Ista slika u više kopija ulazi u PDF samo jednom (deljeni objekat).
- **`konverter/layout_dialog.py`** (novo, Tk): prozor sa pregledom (Canvas) i listom. Vraća `PaperLayout` ili `None`.
- **`app.pyw`**:
  - dugme „Rasporedi na papiru…“ u redu „Slike u PDF“;
  - čuvanje rasporeda za trenutni skup slika;
  - pokretanje konverzije sa rasporedom.
- **`converter.merge_images`**: prima `image_opts["layout"]` i tada koristi `layout_to_pdf`.

## Pravila

### Papir
- **Veličine:** A4 je 210 × 297 mm, Letter 215,9 × 279,4 mm. Položeno samo zamenjuje širinu i visinu.
- **Sigurna ivica:** 5 mm. Pregled je crta isprekidano, jer većina štampača ne štampa bliže ivici.
- **Ograničenje:** slika sme da pređe sigurnu ivicu, ali ne sme izaći sa papira.
- **Promena papira:** sve slike se ponovo slože. Prethodni ručni položaji se gube, a pre toga se pita da li je to u redu, ako je nešto bilo pomereno rukom. Mere koje je korisnik zadao ostaju tačne; smanjuje se samo mera veća od novog papira, a slika na „Cela strana“ prati novi papir. Slika na početnoj (prirodnoj) veličini koja ne staje u sigurnu oblast novog papira prelazi na „Cela strana“.

### Veličina slike
- Širina i visina se upisuju u mm, sa korakom 0,5 mm, u rasponu od 5 mm do mere papira.
- Odnos stranica je uvek zaključan na odnos slike (posle EXIF okretanja i „Okreni 90°“). Upis širine računa visinu i obrnuto, pa se slika ne razvlači.
- **Brze mere** (u mm, uspravno):

  | Mera | mm |
  |---|---|
  | Vizitkarta | 85 × 55 |
  | Pasoš | 35 × 45 |
  | 9×13 | 90 × 130 |
  | 10×15 | 100 × 150 |
  | 13×18 | 130 × 180 |
  | Cela strana | papir minus 2 × 5 mm |

  Mera se okreće da prati orijentaciju slike: za položenu sliku 10×15 postaje 150 × 100. Slika se zatim **uklapa cela** u tu meru uz svoj odnos stranica: jedna dimenzija je tačna, druga je manja ili jednaka.
- **Početna veličina:** ako je poslednja izabrana brza mera zapamćena (vidi Pamćenje), sve slike počinju na njoj. Inače svaka slika počinje u svojoj prirodnoj veličini (iz dpi; bez dpi se uzima 96), ako staje u sigurnu površinu papira; ako ne staje, počinje na „Cela strana“. Vizitkarta skenirana na 300 dpi tako odmah ima 85 × 55 mm, bez napomene o uvećanju.
- **Uvećanje:** ako mera traži uvećanje preko prirodne veličine slike (izračunate iz dpi; bez dpi se uzima 96), pored slike u listi piše „uvećano, može biti mutno“. Uvećanje se ne zabranjuje.
- **Primeni na sve:** dugme u redu daje svim slikama meru tog reda: brzu meru, ili, kad je mera po meri, isti okvir (okrenut da prati svaku sliku), pa svaka slika zadržava svoj odnos stranica.
- Polja mera pokazuju decimalni zarez (srpski, nemački, španski) ili tačku (engleski); prihvata se i jedno i drugo.

### Kopije
- Broj kopija je od 1 do 50.
- Svaka kopija je zaseban `Placement` koji se pomera nezavisno. Veličina i „Okreni 90°“ se postavljaju po slici i važe za sve njene kopije.
- **Povećanje broja:** nove kopije se slažu u prvi slobodan prostor (vidi Slaganje).
- **Smanjenje broja:** uklanjaju se poslednje dodate kopije.

### Okreni 90°
- Okreće sliku u smeru kazaljke, menja odnos stranica i zadržava gornji levi ugao.
- Ako tada slika izlazi sa papira, pomera se nazad unutra.
- Slika na „Cela strana“ ostaje na „Cela strana“ (posle okretanja uklapa se u stranu u novom smeru).

### Slaganje („Složi ponovo“ i početni raspored)
- Slike i kopije idu redom iz liste: sleva nadesno, pa red po red odozgo, od gornjeg levog ugla sigurne ivice, sa razmakom od 5 mm (police: visina reda je najviša slika u redu).
- Kada slika ne stane na stranu, prelazi na novu stranu.
- Slika čija je **početna veličina** (korisnik je nije zadao) veća od sigurne površine papira smanjuje se na „Cela strana“ i stavlja na svoju stranu.
- Mera koju je korisnik zadao (upis, strelice, brza mera, „Primeni na sve“) ostaje tačno takva, ograničena samo merom papira, i posle „Složi ponovo“, promene papira i ponovnog slaganja. Ako je veća od sigurne površine, slika se slaže kao ostale, a zatim pomera do ivice papira tako da ostane na papiru; ne preklapa druge slike, a na novu stranu ide samo ako ne stane.
- Posle promene mere (i „Primeni na sve“), okretanja ili broja kopija raspored se ponovo složi, kao pri promeni papira, ali samo ako ništa nije pomereno rukom; inače ručni položaji ostaju.

### Pomeranje
- **Mišem:** prevlačenje premešta sliku. Položaj se zaokružuje na 1 mm.
- **Lepljenje:** kad je ivica slike na manje od 2 mm od ivice druge slike na istoj strani, od sigurne ivice ili od središnje linije papira, postavlja se tačno uz nju. Može biti i na razmak od 5 mm do druge slike. Dok se lepi, prikazuje se tanka vodilica. Alt dok se vuče isključuje lepljenje.
- **Tastaturom:** izabrana slika se pomera strelicama za 1 mm, a sa Shift za 10 mm. Tab prelazi na sledeću sliku. Delete smanjuje broj kopija te slike za jedan (poslednja kopija ostaje).
- **Ograničenje:** slika uvek ostaje unutar papira.
- **Preklapanje:** dozvoljeno je, ali se slike koje se preklapaju crtaju crvenim okvirom. Ispod pregleda piše „Slike se preklapaju“, a „Napravi PDF“ i dalje radi.
- **Druga strana:** slika se prebacuje desnim klikom (meni „Premesti na stranu…“), ili prevlačenjem na dugme ◀ ili ▶.

### Strane
- Pregled pokazuje jednu stranu. ◀ ▶ menjaju stranu, a „+“ dodaje praznu stranu na kraj.
- Prazna strana na kraju se ne upisuje u PDF. Prazna strana u sredini se upisuje, jer je korisnik tako uredio.

### Izbor i lista
- Klik na sliku u pregledu bira njen red u listi, i obrnuto.
- Red u listi sadrži:
  - sličicu i ime;
  - polja širina i visina;
  - brze mere;
  - kopije;
  - „Okreni 90°“;
  - napomenu o uvećanju.

### Pregled
- Papir se crta u razmeri, tako da staje u prozor, sa senkom.
- Slike su umanjene verzije. Pravi ih nit u pozadini, a dok ne stignu prikazuje se siv okvir sa imenom.
- Ispod pregleda su papir i strana („A4 uspravno · strana 1 od 2“) i stalna napomena: „Za tačnu veličinu štampaj na 100 % (isključi ‘Prilagodi papiru’).“

### Prozor i tok rada
- Dugme „Rasporedi na papiru…“ stoji u redu „Slike u PDF“. Vidi se kad su u listi slike koje se konvertuju u PDF.
- Prozor otvara sve takve slike iz liste, redom kao u listi. TIFF sa više strana daje jedan red po strani.
- **„Napravi PDF“:**
  - zatvara prozor;
  - pamti raspored za taj tačan skup slika;
  - pokreće konverziju samo tih slika u jedan PDF, sa uobičajenim imenom („<prva slika> (spojeno N slika)“ za više slika, inače ime slike), fasciklom, pitanjem kad fajl postoji, istorijom i trakom sa rezultatom.
  - Ostale stavke u listi se ne konvertuju tim klikom.
  - Raspored važi i kad je „Spoji u jedan PDF“ isključeno, kao i za jednu sliku sa više kopija.
- **„Otkaži“** zatvara prozor bez promena.
- **Zapamćen raspored:**
  - Ako se prozor ponovo otvori za isti skup slika, prikazuje zapamćeni raspored.
  - Promena liste (dodavanje ili uklanjanje slike) briše zapamćeni raspored.
  - Obična konverzija (dugme Konvertuj) ne koristi zapamćeni raspored; on se primenjuje samo kroz „Napravi PDF“.
- **Tokom konverzije** dugme je isključeno, kao i ostale opcije.

### Pamćenje (podešavanja)
- `raspored_papir` (`"A4"`/`"Letter"`), `raspored_orijentacija` (`"portrait"`/`"landscape"`), `raspored_mera` (ključ brze mere ili `""`).
- Neispravna vrednost znači podrazumevano: A4, uspravno, bez mere.

### PDF
- Strana je tačno veličine papira u tačkama: 1 mm = 72/25,4 pt.
- Svaka slika se upisuje u svoj pravougaonik.
- „Okreni 90°“ se primenjuje kroz rotaciju slike, kao EXIF.
- Metapodaci i naslov su kao kod `merge_images`.

### Tekstovi
- Svi novi tekstovi idu kroz `t()`, sa prevodima na en/es/de. `tools/i18n_check.py` mora da prijavi `nalaza: 0`.

### Pristupačnost
- Sve radnje postoje i sa tastature: Tab kroz listu i pregled, strelice, Enter za „Napravi PDF“, Esc za „Otkaži“.

## Odluke graditelja (posle provere dizajna)
- **Veličine se čuvaju kao realni brojevi.** Korak 0,5 mm važi samo za polje za unos, a zaokruživanje položaja na 1 mm ne menja odnos stranica.
- **„Prvi slobodan prostor“ za nove kopije.** Traži se prazno mesto na stranama redom, uz razmak od 5 mm. Ako mesta nema, primenjuje se pravilo polica na novoj strani.
- **Veoma izdužena slika.** Kad slika ne može da poštuje i najmanju meru od 5 mm i meru papira, primenjuje se granica koja prva važi (papir ima prednost).
- **Ručna mera se pamti po slici** (`Picture.user_size`). Postavljaju je upis, strelice, brza mera i „Primeni na sve“; početna veličina, zapamćena brza mera i „Cela strana“ koja prati papir ili okretanje je ne postavljaju, a okretanje je ne menja. Slaganje smanjuje na „Cela strana“ samo sliku bez ručne mere.
- **Raspored ima prednost nad opcijama iz glavnog prozora.** Kad se PDF pravi iz rasporeda, „Veličina slike / A4 / Letter“ iz glavnog prozora se ne koristi.

## Ostavljeno graditelju
- Tačan raspored kontrola u prozoru, uz stil postojećih Tk prozora (`ui_common`, boje iz teme).
- Najmanja i podrazumevana veličina prozora (pregled se širi s prozorom).
- Strukture podataka u `paper_layout.py`, ako zadovoljavaju gornja pravila i mogu se testirati bez Tk-a.
- Kako se crtaju vodilice i crveni okvir.
