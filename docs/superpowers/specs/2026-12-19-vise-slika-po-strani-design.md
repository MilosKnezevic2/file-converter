# Više slika na jednoj strani PDF-a — dizajn

Status: odobren 2026-12-19 (vlasnik je izabrao „Broj po strani“).

## Namera
Kad slike postaju PDF, svaka danas dobija svoju stranu. Vlasnik hoće da na jedan A4 (ili Letter) list stane 2, 3 ili više fotografija, da bi štampao bez trošenja celog lista po fotografiji. Veličinu fotografija bira posredno, preko broja slika po strani.

## Ciljevi
- Nova opcija **„Po strani: 1 · 2 · 3 · 4 · 6 · 9“** u redu „Slike u PDF“.
- Podrazumevana vrednost je 1, pa je ponašanje isto kao u 1.7.1.

## Van obima
- Stvarne fotografske veličine u cm (10×15 i slično).
- Sečenje slika da popune polje.
- Linije za sečenje.
- Različite veličine slika na istoj strani.
- Ručno raspoređivanje slika.

## Šta ne sme da se desi
- Ne sme da se promeni izlaz za korisnike koji ne diraju opciju.
- Slika ne sme biti odsečena ni razvučena.
- Slika ne sme biti uvećana iznad svoje prirodne veličine. Isto pravilo važi i danas.

## Pristupi
1. **Broj po strani** (izabran): papir se deli na jednaka polja, svaka slika je što veća može u svom polju. Jednostavno i koristi ceo papir, ali veličine nisu standardne fotografske.
2. **Stvarna veličina u cm** (odbačen): lepo za isečene fotografije, ali je tačna samo ako štampač štampa na 100 %, a 3 slike 10×15 na A4 traže mešane uspravne i položene.

## Pravila
- **Kad opcija važi.** Samo za A4/Letter uz uključeno „Spoji u jedan PDF“. U drugim slučajevima (izbor „Veličina slike“ ili poseban PDF po slici) izbor se ne vidi i ne primenjuje se. Sačuvana vrednost ostaje.
- **Mreže na uspravnoj strani:**

  | Slika po strani | Kolone × redovi |
  |---|---|
  | 2 | 1 × 2 |
  | 3 | 1 × 3 |
  | 4 | 2 × 2 |
  | 6 | 2 × 3 |
  | 9 | 3 × 3 |

  Kod 2 i više slika strana je uvek uspravna; podešavanje orijentacije tada ne važi.
- **Ivice i razmaci.** Spoljna ivica papira je 10 mm (štampači ne štampaju do ivice), a razmak između polja 5 mm. Kod 1 slike po strani ostaje današnje ponašanje: margina 0, a strana je položena za široke slike.
- **Smeštanje u polje.** Slike idu redom iz liste, sleva nadesno pa nadole. Svaka se smanji da stane cela i centrira se u svom polju.
- **Okretanje.** Slika se okreće za 90° ako tako ispadne veća, kao kod Windowsove štampe slika. EXIF okretanje se primenjuje kao i danas, pre toga.
- **Poslednja strana.** Ako nije puna, prazna polja ostaju prazna, a slike zadržavaju veličinu polja.
- **TIFF sa više strana.** Svaka strana TIFF-a zauzima jedno polje.
- **Podešavanje.** Pamti se kao `slike_po_strani` (int, jedna od vrednosti 1, 2, 3, 4, 6, 9; sve drugo znači 1). U `image_opts` ide kao `per_page`, a `images.images_to_pdf(..., per_page=1)` ga prima.
- **Tekstovi.** „Po strani:“ prolazi kroz `t()`, sa prevodima na en/es/de.

## Gde
1. Prvo u postojeću aplikaciju na `main` (Tk prozor i jezgro u `images.py` / `converter.py`) kao verzija **1.8.0**. Objavljuje se tek na vlasnikov poziv.
2. Zatim se `main` spaja u granu `redizajn-qt` i ista opcija dodaje u Qt panel.

## Ostavljeno graditelju
- Tačan izgled kontrole u redu „Slike u PDF“ (Segmented kao ostale opcije).
- Testovi: raspored polja (dimenzije, redosled, okretanje, poslednja strana), `per_page=1` daje bajt-ekvivalentan raspored kao ranije, i podešavanje van dozvoljenih vrednosti.
