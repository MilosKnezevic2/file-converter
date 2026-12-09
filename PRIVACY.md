# Privacy notice — File Converter

*(Srpski prevod je [ispod](#obaveštenje-o-privatnosti-srpski).)*

File Converter converts your documents **on your own computer**. Your documents are never uploaded
anywhere. To use the official installer you sign in with your name and e-mail address once; this notice
explains what is stored and why.

**Who is responsible:** Milos Knezevic, the author of File Converter
([github.com/MilosKnezevic2](https://github.com/MilosKnezevic2)).

## What is stored

When you sign in, and at most once a day while you use the app, File Converter sends:

| Data | Example | Why |
|---|---|---|
| your name | `Ana Petrović` | to know who uses the app |
| your e-mail address | `name@example.com` | to know who uses the app |
| a random installation ID | `3f2a…-…` | to tell your computers apart and to let you delete your data |
| app version | `1.5.0` | to see which versions are in use |
| processor type | `arm64` / `x64` | to know which installers are needed |
| interface language | `en` / `sr` | to know which translations matter |
| date of sign-in and of last use | `2026-12-05` | to see whether the app is still used |

Nothing else is sent: no documents, no file names, no conversion history, no IP address is stored
by the app (Google, which hosts the list, may log technical access data on its servers).

## Where and for how long

The list is a Google Sheet in the author's Google account (Google LLC acts as the hosting
provider). Only the author can open it. Your entry is kept until you delete it or until File
Converter is discontinued. Your name and e-mail are **never shared, sold or used for advertising or
newsletters**.

## Legal basis

Your consent (GDPR Art. 6(1)(a)), given with the check box when you sign in. You can withdraw it at
any time by deleting your data.

## Your rights

- **Delete your data:** in File Converter open **Settings → Account → Delete my data**. Your entry
  is removed from the list immediately and the app closes (it can be used again after signing in
  again).
- For any other request (access, correction, questions), open an issue on
  [GitHub](https://github.com/MilosKnezevic2/file-converter/issues) — without posting your e-mail
  address there — and the author will reply.
- You may also complain to your data protection authority.

The source code is public, so anyone can check exactly what is sent:
`konverter/account.py` (the app) and `tools/korisnici_apps_script.gs` (the list).

---

## Obaveštenje o privatnosti (srpski)

File Converter konvertuje dokumente **na tvom računaru**; dokumenti se nikad nigde ne šalju. Uz
zvanični instaler prijavljuješ se jednom e-mail adresom.

- **Šta se čuva:** ime, e-mail, nasumični broj instalacije, verzija aplikacije, vrsta procesora
  (arm64/x64), jezik interfejsa, datum prijave i poslednjeg korišćenja (javljanje najviše jednom
  dnevno). Ništa drugo: ni dokumenti, ni imena fajlova, ni istorija.
- **Gde:** u Google tabeli autora (Miloš Knežević); samo autor može da je otvori. E-mail se nikad
  ne deli, ne prodaje i ne koristi za reklame.
- **Osnov:** tvoja saglasnost (polje za potvrdu pri prijavi); možeš je povući kad god želiš.
- **Brisanje:** u aplikaciji **Settings → Account → Delete my data** (na srpskom: Podešavanja →
  Nalog → Obriši moje podatke); zapis se odmah briše iz tabele.
- **Ostala pitanja:** preko [GitHub-a](https://github.com/MilosKnezevic2/file-converter/issues),
  bez objavljivanja svog e-maila.
