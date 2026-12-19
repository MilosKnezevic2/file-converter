"""Engleski prevodi. Ključ je tačan srpski tekst iz t("…"); za tn() je ključ srpska
jednina, a vrednost par (jednina, množina). Placeholder-i ({n}, {name}…) moraju biti isti.
Proveru radi `py -I -X utf8 tools\\i18n_check.py`.
"""

MESSAGES: dict[str, str | tuple[str, str]] = {
    # ------------------------------------------------------------ app.pyw (glavni prozor)
    "Konverter fajlova": "File Converter",
    "PDF ⇄ Word · PowerPoint · Excel  —  sve se radi lokalno, na tvom računaru":
        "PDF ⇄ Word · PowerPoint · Excel  —  everything runs locally, on your computer",
    "PDF pretvori u:": "Convert PDF to:",
    "Slajdovi:": "Slides:",
    "Izmenjivi": "Editable",
    "Kao slike": "As images",
    "FAJL": "FILE",
    "KONVERZIJA": "CONVERSION",
    "STATUS": "STATUS",
    "Još nema fajlova. Prevuci ih gore ili klikni na polje.": "No files yet. Drag them above or click the box.",
    "Sačuvaj:": "Save:",
    "pored originala": "next to the original",
    "u fasciklu": "to a folder",
    "Spremno.": "Ready.",
    "Konvertuj": "Convert",
    "Otvori fasciklu": "Open folder",
    "Očisti listu": "Clear list",
    "Prevuci fajlove ovde ili klikni da ih izabereš": "Drag files here or click to choose them",
    "PDF · Word · PowerPoint · Excel  (može i cela fascikla)": "PDF · Word · PowerPoint · Excel  (a whole folder works too)",
    "Word prepoznaje pasuse, naslove, oblike i tabele, pa sve odmah možeš da menjaš.":
        "Word recognizes paragraphs, headings, shapes and tables, so you can edit everything right away.",
    "Svaka tabela ide u poseban list, a brojevi postaju pravi brojevi (i „1.234,56“ i „1,234.56“).":
        "Each table goes to its own sheet, and numbers become real numbers (both “1.234,56” and “1,234.56”).",
    "Tekst, oblici, strelice i tabele postaju pravi PowerPoint elementi koje možeš da menjaš; slike i prelivi ostaju slike.":
        "Text, shapes, arrows and tables become real PowerPoint elements you can edit; pictures and gradients stay pictures.",
    "Svaka strana postaje slika na slajdu: izgleda identično, ali se ne može menjati.":
        "Each page becomes a picture on a slide: it looks identical but can't be edited.",
    "Word, PowerPoint i Excel fajlovi uvek idu u PDF.": "Word, PowerPoint and Excel files always go to PDF.",
    "Izaberi fajlove": "Choose files",
    "Podržani fajlovi": "Supported files",
    "Preskočen je {n} nepodržan fajl.": ("Skipped {n} unsupported file.", "Skipped {n} unsupported files."),
    "Čeka": "Waiting",
    "Konvertujem…": "Converting…",
    "✓ Gotovo — {name}": "✓ Done — {name}",
    "✓ Gotovo": "✓ Done",
    "Otkazano": "Cancelled",
    "Gde da sačuvam konvertovane fajlove?": "Where should the converted files be saved?",
    "Sačuvano: {path}   (dvoklik otvara fajl)": "Saved: {path}   (double-click opens the file)",
    "Otkaži": "Cancel",
    "Otkazujem…": "Cancelling…",
    "Fascikla ne postoji": "Folder not found",
    "Fascikla „{path}“ ne postoji. Izaberi drugu.": "The folder “{path}” does not exist. Choose another one.",
    "Konverzija je trajala predugo pa je prekinuta.": "The conversion took too long and was stopped.",
    "Konvertujem {n} od {total}: {name}": "Converting {n} of {total}: {name}",
    "Strana {page} od {total}…": "Page {page} of {total}…",
    "Otkazano.": "Cancelled.",
    "Završeno: {done} uspešno, {errors} sa greškom. Klikni na red sa greškom za detalje.":
        "Finished: {done} succeeded, {errors} failed. Click a failed row for details.",
    "Gotovo! Konvertovano: {done}. Dvoklik na red otvara fajl.":
        "Done! Converted: {done}. Double-click a row to open the file.",
    "Konverzija u toku": "Conversion in progress",
    "Konverzija još traje. Da prekinem i zatvorim?": "The conversion is still running. Stop it and close?",

    # ------------------------------------------------------------ izbor jezika (i18n.py, beleška 14)
    "Jezik:": "Language:",
    "Jezik ne može da se promeni dok traje konverzija.": "The language can't be changed while a conversion is running.",

    # ------------------------------------------------------------ converter.py
    "{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} jednom ručno, klikni „Accept“ i pokušaj ponovo.":
        "{app} wants you to accept the Microsoft 365 license agreement. Open {app} once manually, click “Accept” and try again.",
    "{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo.":
        "{app} needs you to sign in or activate it. Open {app} manually, finish that and try again.",
    "{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u {app}-u da vidiš o čemu se radi.":
        "{app} opened the window “{title}” and is waiting for an answer. Open this file manually in {app} to see what it is about.",
    "Ne mogu da pokrenem {app}: {error}": "Can't start {app}: {error}",
    "Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.":
        "Excel can't reach the printer, and without one it won't create a PDF. Turn on the default printer or choose another one, then try again.",
    "PDF nema nijednu stranu.": "The PDF has no pages.",
    "PDF je zaštićen lozinkom.": "The PDF is password-protected.",
    "Ne mogu da otvorim PDF: {e}": "Can't open the PDF: {e}",
    "Ne mogu da otvorim PDF: {err}": "Can't open the PDF: {err}",
    "Strana {p} - T{n}": "Page {p} - T{n}",
    "Strana {p} - tekst": "Page {p} - text",
    "Strana {p}": "Page {p}",
    "PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel.":
        "The PDF contains no text (it was probably scanned as an image), so there is nothing to put into Excel.",
    "Fajl ne postoji.": "The file does not exist.",
    "Format {ext} nije podržan.": "The {ext} format is not supported.",
    "Konverzija {src} → {dst} nije podržana.": "Converting {src} → {dst} is not supported.",
    "Konverzija nije napravila izlazni fajl.": "The conversion did not produce an output file.",
    "Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]":
        "Usage: py converter.py docx|pptx|xlsx|pdf file1 [file2 ...]",
    "GREŠKA": "ERROR",

    # ------------------------------------------------------------ cli.py
    "Neispravan poziv programa: {m}": "Invalid program arguments: {m}",
    "nepoznat format „{v}“ (dozvoljeno: {ok})": "unknown format “{v}” (allowed: {ok})",
    "--registruj-meni i --odjavi-meni ne mogu zajedno": "--registruj-meni and --odjavi-meni can't be used together",
    "--samotest prima docx, pptx, xlsx, pdf ili images": "--samotest accepts docx, pptx, xlsx, pdf or images",

    # ------------------------------------------------------------ history_window.py
    "danas {hm}": "today {hm}",
    "juče {hm}": "yesterday {hm}",
    "(slike)": "(images)",
    "Istorija konverzija": "Conversion history",
    "Istorija": "History",
    "Ranije konverzije. Dvoklik otvara fajl, desni klik nudi još opcija.":
        "Earlier conversions. Double-click opens the file, right-click offers more options.",
    "Pretraži po imenu fajla, fascikli ili grešci…": "Search by file name, folder or error…",
    "Prikaži:": "Show:",
    "Sve": "All",
    "Uspešne": "Successful",
    "Greške": "Errors",
    "Period:": "Period:",
    "Danas": "Today",
    "7 dana": "7 days",
    "VREME": "TIME",
    "TRAJANJE": "DURATION",
    "Zatvori": "Close",
    "Obriši istoriju": "Clear history",
    "Otvori": "Open",
    "Prikaži u fascikli": "Show in folder",
    "Konvertuj ponovo": "Convert again",
    "Ukloni iz istorije": "Remove from history",
    "Istorija ne može da se pročita: {err}": "The history can't be read: {err}",
    "Istorija je prazna. Ovde će se pojaviti fajlovi koje konvertuješ.":
        "The history is empty. Files you convert will appear here.",
    "Nema konverzija za izabrani filter.": "No conversions match the selected filter.",
    "Gotovo": "Done",
    "Fajl više ne postoji": "File no longer exists",
    "Greška": "Error",
    "Zapisa: {n}": "Records: {n}",
    "Prikazano {shown} od {n} zapisa": "Showing {shown} of {n} records",
    "Izabrano: {n}": "Selected: {n}",
    "Izvor": "Source",
    "Rezultat": "Result",
    "{label} više ne postoji: {path}": "{label} no longer exists: {path}",
    "Greška: {err}": "Error: {err}",
    "Konvertovano: {time}   ·   trajanje: {d}": "Converted: {time}   ·   duration: {d}",
    "Fajl više ne postoji: {name}": "The file no longer exists: {name}",
    "Fajl ne može da se otvori: {err}": "The file can't be opened: {err}",
    "Ni fajl ni njegova fascikla više ne postoje.": "Neither the file nor its folder exists anymore.",
    "Originalni fajl više ne postoji, pa ne može ponovo da se konvertuje.":
        "The original file no longer exists, so it can't be converted again.",
    "Fajlovi ne mogu da se dodaju: {err}": "The files can't be added: {err}",
    "Dodato u listu za konverziju: {n}": "Added to the conversion list: {n}",
    "Ništa nije dodato: fajlovi su već na listi ili konverzija još traje.":
        "Nothing was added: the files are already on the list or a conversion is still running.",
    "Istorija ne može da se izmeni: {err}": "The history can't be changed: {err}",
    "Uklonjeno iz istorije: {n}": "Removed from history: {n}",
    "Obrisati celu istoriju? Broj zapisa: {n}.\n\nKonvertovani fajlovi ostaju gde jesu; briše se samo spisak.":
        "Clear the entire history? Records: {n}.\n\nConverted files stay where they are; only the list is deleted.",
    "Istorija ne može da se obriše: {err}": "The history can't be cleared: {err}",
    "Istorija je obrisana.": "History cleared.",

    # ------------------------------------------------------------ images.py
    "HEIC/HEIF slike ne mogu da se otvore jer nedostaje dodatak pillow-heif.":
        "HEIC/HEIF images can't be opened because the pillow-heif add-on is missing.",
    "Ne mogu da pročitam „{name}“: {err}": "Can't read “{name}”: {err}",
    "Slika „{name}“ je prevelika.": "The image “{name}” is too large.",
    "„{name}“ nije ispravna slika ili format nije podržan.": "“{name}” is not a valid image or its format is not supported.",
    "Nije izabrana nijedna slika.": "No image is selected.",
    "Margine su prevelike za izabranu veličinu strane.": "The margins are too large for the selected page size.",
    "Slika „{name}“ ne može da se ubaci u PDF: {err}": "The image “{name}” can't be added to the PDF: {err}",
    "Ne mogu da sačuvam „{name}“: {err}": "Can't save “{name}”: {err}",
    "{name} (spojeno {n} sliku)": ("{name} ({n} image merged)", "{name} ({n} images merged)"),
    "Neispravan opseg strana: „{opseg}“.": "Invalid page range: “{opseg}”.",
    "PDF ima {n} strana, a traženo je „{opseg}“.": "The PDF has {n} pages, but “{opseg}” was requested.",
    "Ne mogu da napravim slike iz PDF-a: {err}": "Can't create images from the PDF: {err}",

    # ------------------------------------------------------------ ocr.py
    "Windows OCR nije dostupan na ovom računaru, pa skenirani PDF ne može da se pretvori u tekst.":
        "Windows OCR is not available on this computer, so a scanned PDF can't be turned into text.",
    "OCR jezik „{lang}“ nije instaliran u Windowsu. Dodaj ga u Settings → Time & language → Language (opcija „Optical character recognition“).":
        "The OCR language “{lang}” is not installed in Windows. Add it in Settings → Time & language → Language "
        "(the “Optical character recognition” option).",
    "U Windowsu nije instaliran nijedan OCR jezik. Dodaj jezik u Settings → Time & language → Language (opcija „Optical character recognition“).":
        "No OCR language is installed in Windows. Add a language in Settings → Time & language → Language "
        "(the “Optical character recognition” option).",
    "Windows OCR nije uspeo da prepozna stranu.": "Windows OCR could not recognize the page.",

    # ------------------------------------------------------------ output_options.py ({ime}, {brojac}, {vreme} su imena polja)
    "Šablon imena ne sme biti prazan.": "The name template can't be empty.",
    "Nepoznato polje {{{name}}}. Dozvoljena su: {fields}.": "Unknown field {{{name}}}. Allowed: {fields}.",
    "Za {polje} je dozvoljen samo broj cifara, npr. {primer}.":
        "Only the number of digits is allowed for {polje}, e.g. {primer}.",
    "Polje {{{name}}} nema dodatna podešavanja posle dvotačke.": "The field {{{name}}} has no extra settings after a colon.",
    "Vitičaste zagrade moraju da okružuju ime polja, npr. {primer}.":
        "Curly braces must surround a field name, e.g. {primer}.",
    "Šablon bez {a}, {b} ili {c} daje isto ime svim fajlovima.":
        "A template without {a}, {b} or {c} gives every file the same name.",

    # ------------------------------------------------------------ page_range.py, page_range_ui.py
    "sve": "all",
    "Upiši strane, npr. 1-5, 8, 10-": "Enter pages, e.g. 1-5, 8, 10-",
    "„{part}“ nije broj strane ni opseg. Primer: 1-5, 8, 10-": "“{part}” is not a page number or range. Example: 1-5, 8, 10-",
    "Strane se broje od 1.": "Pages are numbered from 1.",
    "Opseg „{part}“ je obrnut. Napiši „{b}-{a}“.": "The range “{part}” is reversed. Write “{b}-{a}”.",
    "Strana {n} ne postoji, poslednja je {count}.": "Page {n} does not exist; the last one is {count}.",
    "Dokument nema nijednu stranu.": "The document has no pages.",
    "Nije izabrana nijedna strana.": "No page is selected.",
    "npr. 1-5, 8, 10-": "e.g. 1-5, 8, 10-",
    "izabrano: {k} od {n}": "selected: {k} of {n}",
    "Strane:": "Pages:",
    "Izaberi strane…": "Choose pages…",
    "Sve strane": "All pages",
    "Enter potvrđuje, Esc odustaje": "Enter confirms, Esc cancels",
    "STRANE": "PAGES",

    # ------------------------------------------------------------ password_dialog.py, pdf_password.py
    "Fajl je zaštićen lozinkom": "The file is password-protected",
    "Upiši lozinku da bi fajl mogao da se konvertuje.": "Enter the password so the file can be converted.",
    "Prikaži lozinku": "Show password",
    "Primeni na sve preostale fajlove": "Apply to all remaining files",
    "Preskoči fajl": "Skip file",
    "Upiši lozinku ili klikni „Preskoči fajl“.": "Enter the password or click “Skip file”.",
    "Lozinka nije tačna.": "Wrong password.",
    "Fajl je zaštićen lozinkom.": "The file is password-protected.",
    "Zapamćena lozinka ne odgovara ovom fajlu.": "The remembered password doesn't match this file.",
    "Preskočeno: fajl je zaštićen lozinkom.": "Skipped: the file is password-protected.",
    "Lozinka nije tačna. Preostalo pokušaja: {n}.": "Wrong password. Attempts left: {n}.",
    "Lozinka nije tačna ({n} pokušaja).": "Wrong password ({n} attempts).",

    # ------------------------------------------------------------ pdf_excel.py, table_picker.py
    "Nije izabrana nijedna tabela.": "No table is selected.",
    "strana {p}": "page {p}",
    "strane {a}–{b}": "pages {a}–{b}",
    "Strane {a}-{b} - T{n}": "Pages {a}-{b} - T{n}",
    "Tabele": "Tables",
    "Tabela {n} — {gde}": "Table {n} — {gde}",
    "Izbor tabela": "Choose tables",
    "Pronađene tabele": "Tables found",
    "Izaberi koje tabele idu u Excel.": "Choose which tables go to Excel.",
    "Izaberi sve": "Select all",
    "Poništi izbor": "Clear selection",
    "Sve izabrane tabele u jedan list (naslov i prazan red između)":
        "All selected tables on one sheet (a title and an empty row between them)",
    "Izvezi u Excel": "Export to Excel",
    "Tabela {n}": "Table {n}",
    "bez linija": "no lines",
    "… i još {n}": "… and {n} more",
    "Izabrano: {n} od {total}": "Selected: {n} of {total}",
    # table_picker._plural (bolje: i18n.tn sa ključem jednine)
    "{n} red": ("{n} row", "{n} rows"),
    "{n} reda": "{n} rows",
    "{n} redova": "{n} rows",
    "{n} kolona": ("{n} column", "{n} columns"),
    "{n} kolone": "{n} columns",

    # ------------------------------------------------------------ pdf_tools.py
    "Ne mogu da otvorim „{name}“: {err}": "Can't open “{name}”: {err}",
    "„{name}“ nije PDF.": "“{name}” is not a PDF.",
    "„{name}“ je zaštićen lozinkom. Prvo ukloni lozinku.": "“{name}” is password-protected. Remove the password first.",
    "Ne mogu da sačuvam „{name}“. Da li je fajl otvoren u drugom programu?":
        "Can't save “{name}”. Is the file open in another program?",
    "Strana {page} ne postoji (dokument ima {count}).": "Page {page} does not exist (the document has {count}).",
    "Ne razumem „{part}“. Primer: 1-3, 5, 8-": "I don't understand “{part}”. Example: 1-3, 5, 8-",
    "Opseg „{part}“ izlazi iz dokumenta (strane 1–{count}).": "The range “{part}” is outside the document (pages 1–{count}).",
    "Upiši strane, npr. 1-3, 5, 8-": "Enter pages, e.g. 1-3, 5, 8-",
    "Za spajanje izaberi bar dva PDF-a.": "Choose at least two PDFs to merge.",
    "Broj strana po delu mora biti bar 1.": "The number of pages per part must be at least 1.",
    "Ne mogu da obrišem sve strane.": "Can't delete all pages.",
    "Rotacija mora biti umnožak od 90°.": "Rotation must be a multiple of 90°.",
    "Nepoznat nivo smanjivanja: {level}": "Unknown compression level: {level}",

    # ------------------------------------------------------------ pdf_pptx.py (grafikoni)
    "Serija {n}": "Series {n}",

    # ------------------------------------------------------------ settings_dialog.py
    "Ime izlaznog fajla": "Output file name",
    "{a} ime originala · {b} PDF, Word… · {c} ekstenzija originala · {d} · {e} · {f} redni broj u seriji (npr. {g})":
        "{a} original name · {b} PDF, Word… · {c} original extension · {d} date · {e} time · "
        "{f} number in the batch (e.g. {g})",
    "Ako fajl sa tim imenom već postoji": "If a file with that name already exists",
    "Dodaj broj": "Add a number",
    "Prepiši": "Overwrite",
    "Preskoči": "Skip",
    "Pitaj": "Ask",
    "Primer: {a} → {b}": "Example: {a} → {b}",
    "Novi fajl dobija broj: „Izveštaj (1).pdf“. Postojeći ostaje.":
        "The new file gets a number: “Report (1).pdf”. The existing one stays.",
    "Postojeći fajl se zamenjuje novim tek kad je novi uspešno napravljen.":
        "The existing file is replaced only after the new one has been created successfully.",
    "Fajl se ne konvertuje i u listi piše „Preskočeno“.": "The file is not converted and the list shows “Skipped”.",
    "Za svaki takav fajl pita šta da radi.": "Asks what to do for each such file.",
    "Ime izlaznog fajla: {err}": "Output file name: {err}",
    "Važi kad Word, PowerPoint ili Excel fajl pretvaraš u PDF.": "Applies when you convert a Word, PowerPoint or Excel file to PDF.",
    "Kvalitet": "Quality",
    "Za štampu": "For printing",
    "Manja veličina": "Smaller size",
    "Arhiviranje": "Archiving",
    "Pravi PDF/A (za dugoročno čuvanje)": "Create PDF/A (for long-term storage)",
    "PDF/A ugrađuje sve fontove i boje, pa fajl izgleda isto i za mnogo godina; obično je nešto veći. Word i PowerPoint prave PDF/A sami, a za Excel se oznaka dodaje posle izvoza (ako neki font ne može da se ugradi, ostaje običan PDF).":
        "PDF/A embeds all fonts and colors, so the file looks the same for many years; it is usually a bit larger. "
        "Word and PowerPoint create PDF/A themselves, and for Excel the marking is added after export "
        "(if a font can't be embedded, it stays a regular PDF).",
    "Slike u punoj rezoluciji, najbolje za štampu.": "Images at full resolution, best for printing.",
    "Slike se smanjuju, pa je fajl mnogo manji: zgodno za slanje mejlom.":
        "Images are downsampled, so the file is much smaller: handy for email.",
    "Otvori konvertovani fajl": "Open the converted file",
    "Kad je u seriji više od 5 fajlova, umesto njih se otvara fascikla.":
        "When a batch has more than 5 files, the folder opens instead.",
    "Otvori fasciklu sa rezultatima": "Open the results folder",
    "Explorer se otvara sa označenim poslednjim fajlom.": "Explorer opens with the last file selected.",
    "Zadrži datum originala": "Keep the original's date",
    "Novi fajl dobija datum izmene i nastanka originalnog fajla, pa se sortira kao on.":
        "The new file gets the original's modified and created dates, so it sorts like the original.",
    "Sačuvaj": "Save",
    "Izlaz": "Output",
    "PDF": "PDF",
    "Posle konverzije": "After conversion",
    "Fajl već postoji": "File already exists",
    "u fascikli {f}": "in folder {f}",

    # ------------------------------------------------------------ batch_runner.py
    "Neočekivana greška: konverzija je prekinuta.": "Unexpected error: the conversion was stopped.",
    "Konverzija ovog fajla je srušila pomoćni proces.": "Converting this file crashed the helper process.",

    # ------------------------------------------------------------ ocr_ui.py
    "Skenirani PDF:": "Scanned PDF:",
    "Prepoznaj tekst (OCR)": "Recognize text (OCR)",
    "Ostavi kao sliku": "Keep as image",
    "Jezik sistema": "System language",
    "Windows OCR nije dostupan, pa se skenirane strane ne pretvaraju u tekst.":
        "Windows OCR is not available, so scanned pages are not turned into text.",
    "Prepoznajem tekst (OCR): strana {n} od {total}…": "Recognizing text (OCR): page {n} of {total}…",

    # ------------------------------------------------------------ update_ui.py, updater.py
    "Ažuriranje": "Update",
    "Dostupna je nova verzija {v}": "A new version {v} is available",
    "Trenutna verzija: {v}": "Current version: {v}",
    "Ovo ažuriranje je obavezno.": "This update is required.",
    "Šta je novo": "What's new",
    "Nema beleški uz ovo izdanje.": "There are no notes for this release.",
    "Preuzmi i instaliraj": "Download and install",
    "Kasnije": "Later",
    "Preskoči ovu verziju": "Skip this version",
    "Preuzimam…": "Downloading…",
    "Preuzimanje nije uspelo: {err}": "The download failed: {err}",
    "Preuzimanje je otkazano.": "The download was cancelled.",
    "Preuzeto {a} od {b}": "Downloaded {a} of {b}",
    "Preuzeto {a}": "Downloaded {a}",
    "Pokušaj ponovo": "Try again",
    "Pokrećem instalaciju… Aplikacija će se zatvoriti i ponovo otvoriti.":
        "Starting the installation… The app will close and open again.",
    "Dostupna je verzija {v}.": "Version {v} is available.",
    "Imaš najnoviju verziju ({v}).": "You have the latest version ({v}).",
    "Adresa za proveru (manifest)": "Update check address (manifest)",
    "Prazno = ažuriranje je isključeno. Dozvoljene su samo https adrese.":
        "Empty = updates are turned off. Only https addresses are allowed.",
    "Proveri automatski pri pokretanju (najviše jednom dnevno)": "Check automatically at startup (at most once a day)",
    "Poslednja automatska provera: {when}": "Last automatic check: {when}",
    "Proveri sada": "Check now",
    "Ažuriranje: {err}": "Update: {err}",
    "Prvo upiši adresu za proveru.": "Enter the check address first.",
    "Proveravam…": "Checking…",
    "Adresa nije ispravna: {url}": "The address is not valid: {url}",
    "Dozvoljene su samo https adrese: {url}": "Only https addresses are allowed: {url}",
    "Server je vratio grešku {code}.": "The server returned error {code}.",
    "Server ne odgovara (isteklo vreme).": "The server is not responding (timed out).",
    "Server za ažuriranje nije dostupan. Proveri internet vezu.":
        "The update server is not reachable. Check your internet connection.",
    "Manifest ažuriranja nije ispravan.": "The update manifest is not valid.",
    "Adresa za ažuriranje nije podešena.": "The update address is not set.",
    "Provera ažuriranja nije uspela: {err}": "The update check failed: {err}",
    "Fajl za ažuriranje je prevelik.": "The update file is too large.",
    "Preuzimanje je prekinuto pre kraja. Pokušaj ponovo.": "The download stopped before it finished. Try again.",
    "Instaler nije pronađen: {path}": "The installer was not found: {path}",
    "Preuzeti fajl nije ispravan (SHA-256 se ne poklapa) i obrisan je.":
        "The downloaded file is not valid (SHA-256 does not match) and was deleted.",
    "Instaler ne može da se pokrene: {err}": "The installer can't be started: {err}",

    # ------------------------------------------------------------ pdf_stamp.py
    "brojevi strana": "page numbers",
    "vodeni žig": "watermark",
    "zaštita lozinkom": "password protection",
    "Nepoznata boja: {c}": "Unknown color: {c}",
    "„{name}“ ne dozvoljava izmene (zaštićen je). Prvo ukloni zaštitu.":
        "“{name}” does not allow changes (it is protected). Remove the protection first.",
    "Nepoznata pozicija: {p}": "Unknown position: {p}",
    "Upiši tekst vodenog žiga.": "Enter the watermark text.",
    "Ne mogu da otvorim sliku: {e}": "Can't open the image: {e}",
    "Početni broj mora biti ceo broj.": "The starting number must be a whole number.",
    "Format sme da sadrži samo {n} (broj strane) i {N} (ukupno).":
        "The format may contain only {n} (page number) and {N} (total).",
    "Upiši lozinku vlasnika (za dozvole).": "Enter the owner password (for permissions).",
    "Lozinka za otvaranje i lozinka vlasnika moraju biti različite.":
        "The open password and the owner password must be different.",
    "„{name}“ je već zaštićen. Prvo ukloni zaštitu.": "“{name}” is already protected. Remove the protection first.",
    "„{name}“ nije zaštićen.": "“{name}” is not protected.",
    "Upiši lozinku.": "Enter the password.",
    "Ova lozinka otvara PDF, ali za uklanjanje ograničenja treba lozinka vlasnika.":
        "This password opens the PDF, but removing the restrictions needs the owner password.",

    # ------------------------------------------------------------ watch_folder.py
    "Izaberi fasciklu koju treba pratiti.": "Choose the folder to watch.",
    "Fascikla „{f}“ ne postoji.": "The folder “{f}” does not exist.",
    "Nepoznat cilj „{c}“.": "Unknown target “{c}”.",
    "{c} ne može da se napravi od: {ext}": "{c} can't be made from: {ext}",
    "Izlazna fascikla mora da bude puna putanja (npr. C:\\Rezultati).":
        "The output folder must be a full path (e.g. C:\\Results).",
    "Nepoznata radnja posle konverzije.": "Unknown action after conversion.",
    "Dva pravila obrađuju iste fajlove u „{f}“; tada oba moraju da ostave original.":
        "Two rules process the same files in “{f}”; in that case both must keep the original.",
    "Fascikla ne postoji ili nije dostupna.": "The folder does not exist or is not available.",
    "Izlazna fascikla nije dostupna: {e}": "The output folder is not available: {e}",

    # ------------------------------------------------------------ preview.py
    "{app} pravi privremeni PDF ({s} s).": "{app} is creating a temporary PDF ({s} s).",
    "Pregled — {name}": "Preview — {name}",
    "Pregled": "Preview",
    "Strana": "Page",
    "Cela strana": "Whole page",
    "Prilagodi širini": "Fit width",
    "← →  ili  PgUp / PgDn: strane   ·   Ctrl + točkić: zum   ·   Esc: zatvori":
        "← →  or  PgUp / PgDn: pages   ·   Ctrl + wheel: zoom   ·   Esc: close",
    "Otvori rezultat": "Open result",
    "Otvori original": "Open original",
    "ORIGINAL": "ORIGINAL",
    "REZULTAT": "RESULT",
    "Fajl više ne postoji.": "The file no longer exists.",
    "Pregled ovog formata nije podržan.": "Preview of this format is not supported.",
    "Priprema pregleda je trajala predugo pa je prekinuta.": "Preparing the preview took too long and was stopped.",
    "{n} str.": "{n} pp.",
    "Pripremam pregled…": "Preparing preview…",
    "{app} pravi privremeni PDF.": "{app} is creating a temporary PDF.",
    "Pregled nije moguć.": "Preview is not possible.",
    "Ovaj dokument nema stranu {p}.\nUkupno strana: {n}.": "This document has no page {p}.\nTotal pages: {n}.",
    "Učitavam…": "Loading…",
    "Ne mogu da otvorim fajl: {e}": "Can't open the file: {e}",

    # ------------------------------------------------------------ shell_integration.py (meni u Exploreru)
    "u Word": "to Word",
    "u PowerPoint": "to PowerPoint",
    "u Excel": "to Excel",
    "u slike (PNG)": "to images (PNG)",
    "u PDF": "to PDF",

    # ------------------------------------------------------------ shortcuts.py (oznake se prevode pri prikazu)
    "Prečice na tastaturi": "Keyboard shortcuts",
    "Dok kucaš u polje za unos, radi samo F1.": "While you type in an input field, only F1 works.",
    "PDF u: {cilj}": "PDF to: {cilj}",
    "Fajlovi": "Files",
    "Konverzija": "Conversion",
    "Cilj za PDF": "PDF target",
    "Prozori": "Windows",
    "Dodaj fajlove": "Add files",
    "Dodaj fasciklu": "Add folder",
    "Ukloni izabrane": "Remove selected",
    "Pregled izabranog fajla": "Preview the selected file",
    "Otkaži konverziju": "Cancel conversion",
    "Slike": "Images",
    "PDF alati": "PDF tools",
    "Podešavanja": "Settings",
    "Spisak prečica": "Shortcut list",
    "Razmak": "Space",

    # ------------------------------------------------------------ theme.py
    "Kao sistem": "Same as system",
    "Svetla": "Light",
    "Tamna": "Dark",

    # ------------------------------------------------------------ tools_window.py
    "Spoji": "Merge",
    "Podeli": "Split",
    "Strane": "Pages",
    "Smanji veličinu": "Reduce size",
    "Radim…": "Working…",
    "Izaberi PDF": "Choose a PDF",
    "Sačuvaj kao": "Save as",
    "Sačuvaj kao…": "Save as…",
    "Posao u toku": "Task in progress",
    "Posao još traje. Da ga prekinem i zatvorim?": "The task is still running. Stop it and close?",
    "ili klikni da izabereš": "or click to choose",
    "Spoji PDF-ove": "Merge PDFs",
    "Fajlovi se spajaju redom iz liste. Redosled menjaš prevlačenjem redova ili dugmadima.":
        "Files are merged in list order. Change the order by dragging rows or with the buttons.",
    "Prevuci PDF-ove ovde": "Drag PDFs here",
    "STRANA": "PAGES",
    "FASCIKLA": "FOLDER",
    "Obeleživač za svaki fajl": "A bookmark for each file",
    "Spoji i sačuvaj…": "Merge and save…",
    "Ukloni": "Remove",
    "Dole": "Down",
    "Gore": "Up",
    "Spojeno": "Merged",
    "Spajam {d} od {n}…": "Merging {d} of {n}…",
    "Gotovo! Spojeni fajlovi ({n}) su u „{name}“.": "Done! The merged files ({n}) are in “{name}”.",
    "Spajam…": "Merging…",
    "Podeli PDF": "Split PDF",
    "Napravi više manjih fajlova od jednog PDF-a. Novi fajlovi dobijaju ime originala i opseg strana, npr. „Ugovor_1-3.pdf“.":
        "Make several smaller files from one PDF. The new files get the original's name and the page range, "
        "e.g. “Contract_1-3.pdf”.",
    "Prevuci jedan PDF ovde": "Drag one PDF here",
    "Fajl nije izabran.": "No file is selected.",
    "Način:": "Mode:",
    "Na svakih N strana": "Every N pages",
    "Po opsezima": "By ranges",
    "Izdvoji u jedan fajl": "Extract to one file",
    "Sačuvaj u:": "Save to:",
    "{name}  ·  {n} strana": "{name}  ·  {n} pages",
    "Strana po fajlu:": "Pages per file:",
    "Upiši broj strana po fajlu.": "Enter the number of pages per file.",
    "Izaberi PDF koji deliš.": "Choose the PDF to split.",
    "Primer: 1-3, 5, 8-   (8- znači od 8. strane do kraja)": "Example: 1-3, 5, 8-   (8- means from page 8 to the end)",
    "Nastaje jedan fajl; strana u njemu: {n}.": "One file will be created; pages in it: {n}.",
    "Novih fajlova: {n}  ({list})": "New files: {n}  ({list})",
    "Gde da sačuvam delove?": "Where should the parts be saved?",
    "Pravim deo {d} od {n}…": "Creating part {d} of {n}…",
    "Gotovo! Napravljeno fajlova: {n}, u „{dir}“.": "Done! Files created: {n}, in “{dir}”.",
    "Delim…": "Splitting…",
    "Otvori PDF…": "Open PDF…",
    "↺ Levo": "↺ Left",
    "↻ Desno": "↻ Right",
    "Obriši": "Delete",
    "Izdvoji izabrane…": "Extract selected…",
    "Vrati sve": "Restore all",
    "Prevuci PDF ovde ili klikni na „Otvori PDF…“.": "Drag a PDF here or click “Open PDF…”.",
    "Klik bira stranu, Ctrl+klik dodaje, Shift+klik bira opseg. Prevuci izabrane strane da promeniš redosled.":
        "Click selects a page, Ctrl+click adds, Shift+click selects a range. Drag the selected pages to change the order.",
    "Učitavam strane {d} od {n}…": "Loading pages {d} of {n}…",
    "Učitano strana: {n}.": "Pages loaded: {n}.",
    "Učitavam strane…": "Loading pages…",
    "  ·  izabrano {s} od {n}": "  ·  selected {s} of {n}",
    "  ·  {n} strana": "  ·  {n} pages",
    "nesačuvane izmene": "unsaved changes",
    "izdvojeno": "extracted",
    "izmenjeno": "edited",
    "Gotovo! Sačuvano: {name}": "Done! Saved: {name}",
    "Čuvam…": "Saving…",
    "Nesačuvane izmene": "Unsaved changes",
    "Izmene strana u „{name}“ nisu sačuvane. Da ih odbacim?": "The page changes in “{name}” are not saved. Discard them?",
    "Bez gubitka kvaliteta: samo čisti i bolje pakuje sadržaj. Najmanja ušteda.":
        "No quality loss: only cleans up and packs the content better. Smallest savings.",
    "Slike se smanjuju na 150 dpi. Dobro za slanje mejlom; razlika se retko primeti.":
        "Images are downsampled to 150 dpi. Good for email; the difference is rarely noticeable.",
    "Slike se smanjuju na 96 dpi uz jaču kompresiju. Najmanji fajl, za čitanje na ekranu.":
        "Images are downsampled to 96 dpi with stronger compression. Smallest file, for reading on screen.",
    "Novi fajl dobija nastavak „_smanjeno“ i čuva se pored originala. Original se ne menja.":
        "The new file gets the suffix “_compressed” and is saved next to the original. The original is not changed.",
    "VELIČINA": "SIZE",
    "Jačina:": "Strength:",
    "Niska": "Low",
    "Srednja": "Medium",
    "Jaka": "Strong",
    "Smanji": "Compress",
    "Smanjujem {d} od {n}: {name}": "Compressing {d} of {n}: {name}",
    "Smanjujem…": "Compressing…",
    "smanjeno": "compressed",
    "✓ Već je optimalan, kopiran bez izmena": "✓ Already optimal, copied unchanged",
    "Gotovo! Ušteđeno ukupno {size}. Dvoklik na red otvara fasciklu.":
        "Done! Saved {size} in total. Double-click a row to open the folder.",
    # integracija: pozadina
    "Slika": "Image",
    "Svaka strana PDF-a postaje posebna slika (ime_str-001.png …) u izabranoj rezoluciji.":
        "Each PDF page becomes a separate image (name_str-001.png …) at the chosen resolution.",
    "Preskočeno — {name} već postoji": "Skipped — {name} already exists",
    "Preskočeno": "Skipped",
    "{n} preskočeno": "{n} skipped",

    # integracija: interfejs (glavni prozor)
    "Praćenje fascikli": "Folder watching",
    "PDF ⇄ Word · PowerPoint · Excel · slike  —  sve se radi lokalno, na tvom računaru":
        "PDF ⇄ Word · PowerPoint · Excel · images  —  everything runs locally, on your computer",
    "PDF · Word · PowerPoint · Excel · slike  (može i cela fascikla)":
        "PDF · Word · PowerPoint · Excel · images  (a whole folder works too)",
    "Tabele:": "Tables:",
    "Svaka u svoj list": "Each on its own sheet",
    "Sve u jedan list": "All on one sheet",
    "Biram koje": "Let me choose",
    "Format:": "Format:",
    "Rezolucija:": "Resolution:",
    "Slike u PDF:": "Images to PDF:",
    "Veličina slike": "Image size",
    "Spoji u jedan PDF": "Merge into one PDF",
    "Tekst, oblici, spojnice, tabele i stubičasti grafikoni postaju pravi PowerPoint elementi koje možeš da menjaš; slike i prelivi ostaju slike.":
        "Text, shapes, connectors, tables and column charts become real PowerPoint elements you can edit; images and gradients stay images.",
    "Sve tabele idu u jedan list, sa naslovom i praznim redom između. Brojevi postaju pravi brojevi.":
        "All tables go to one sheet, each with a title and an empty row in between. Numbers become real numbers.",
    "Posle klika na „Konvertuj“ dobijaš spisak pronađenih tabela i biraš koje idu u Excel.":
        "After you click “Convert” you get a list of the tables found and choose which ones go to Excel.",
    "Strane: {err}": "Pages: {err}",
    "Word, PowerPoint, Excel i slike uvek idu u PDF.": "Word, PowerPoint, Excel and images always go to PDF.",
    "Izaberi fasciklu sa fajlovima": "Choose a folder with files",
    "{name}: {msg}   (desni klik: detalji greške)": "{name}: {msg}   (right-click: error details)",
    "Sačuvano: {path}   (dvoklik: pregled, Enter: otvori fajl)":
        "Saved: {path}   (double-click: preview, Enter: open file)",
    "Otvori fajl": "Open file",
    "Ukloni sa liste": "Remove from list",
    "Iz istorije dodato u listu: {n}. Klikni „Konvertuj“.": "Added to the list from history: {n}. Click “Convert”.",
    "Novi jezik važi od sledećeg pokretanja aplikacije.": "The new language takes effect the next time the app starts.",
    "Praćenje: dodat {f}": "Watching: added {f}",
    "Konvertovano: {f}": "Converted: {f}",
    "Gotovo! Konvertovano: {done}. Dvoklik na red otvara pregled.":
        "Done! Converted: {done}. Double-click a row to open the preview.",
    "Sačekaj da se konverzija završi, pa pokušaj ponovo.": "Wait for the conversion to finish, then try again.",
    "PDF je napravljen, ali dorada nije uspela: {e}": "The PDF was created, but the finishing step failed: {e}",
    # podešavanja: Konverzija, OCR, Izgled, Dnevnik
    "Veličina slajda": "Slide size",
    "PDF → PowerPoint, izmenjivi slajdovi.": "PDF → PowerPoint, editable slides.",
    "Automatski": "Automatic",
    "Kao prva strana": "Like the first page",
    "Najčešća veličina strane u PDF-u.": "The most common page size in the PDF.",
    "Veličina prve strane; strane druge veličine se umanje i centriraju.":
        "The size of the first page; pages of other sizes are scaled down and centered.",
    "Stalna veličina; strane se umanje i centriraju.": "A fixed size; pages are scaled down and centered.",
    "Istovremene konverzije": "Simultaneous conversions",
    "PDF u PowerPoint, Excel i slike radi se u više procesa odjednom. Word i Office → PDF uvek idu jedan po jedan.":
        "PDF to PowerPoint, Excel and images runs in several processes at once. Word and Office → PDF always go one at a time.",
    "Drži pomoćni proces spreman (prva konverzija kreće odmah, oko 80 MB memorije)":
        "Keep a helper process ready (the first conversion starts right away, about 80 MB of memory)",
    "Skenirani PDF (strana je samo slika) pre konverzije prolazi kroz prepoznavanje teksta ugrađeno u Windows, pa Word, Excel i PowerPoint dobijaju pravi tekst. Sve se radi lokalno.":
        "A scanned PDF (the page is only an image) first goes through the text recognition built into Windows, so Word, Excel and PowerPoint get real text. Everything runs locally.",
    "Ako jezika nema na spisku, dodaj ga u Windowsu: Settings → Time & language → Language (opcija „Optical character recognition“).":
        "If a language is missing from the list, add it in Windows: Settings → Time & language → Language (“Optical character recognition” option).",
    "OCR": "OCR",
    "Izgled": "Appearance",
    "Tema": "Theme",
    "„Kao sistem“ prati svetli ili tamni režim Windowsa.": "“Same as system” follows the Windows light or dark mode.",
    "Jezik": "Language",
    "Posle čuvanja prozor se ponovo otvara na izabranom jeziku, sa istom listom fajlova.":
        "After saving, the window reopens in the chosen language with the same list of files.",
    "„Kao sistem“ bira srpski ako je Windows na srpskom, inače engleski.":
        "“Same as system” picks Serbian if Windows is in Serbian, otherwise English.",
    "Dnevnik": "Log",
    "Dnevnik beleži šta aplikacija radi i greške, da bi se problem lakše pronašao. Ostaje samo na ovom računaru.":
        "The log records what the app does and any errors, so problems are easier to find. It stays on this computer only.",
    "Nivo zapisa": "Log level",
    "Uobičajen": "Normal",
    "Detaljan": "Detailed",
    "Detaljan zapis pomaže pri traženju greške, ali dnevnik brže raste.":
        "Detailed logging helps track down errors, but the log grows faster.",
    "Fajl dnevnika": "Log file",
    # dnevnik grešaka (error_dialog)
    "Aplikacija": "Application",
    "Arhitektura": "Architecture",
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
    # vodeni žig, brojevi strana, zaštita (stamp_ui, pdf_stamp)
    "Vodeni žig": "Watermark",
    "Brojevi strana": "Page numbers",
    "Zaštita": "Protection",
    "Dodaj žig": "Add watermark",
    "žig": "watermark",
    "Tekst ili slika preko svake strane. Novi fajl dobija nastavak „_žig“; original se ne menja.":
        "Text or an image over every page. The new file gets the suffix “_watermark”; the original is not changed.",
    "Numeriši": "Number pages",
    "numerisano": "numbered",
    "Broj na svakoj strani; {n} je broj strane, {N} ukupan broj. Novi fajl dobija nastavak „_numerisano“.":
        "A number on every page; {n} is the page number, {N} the total. The new file gets the suffix “_numbered”.",
    "Zaštita lozinkom": "Password protection",
    "AES-256. Lozinka vlasnika služi za kasniju promenu dozvola ili uklanjanje zaštite.":
        "AES-256. The owner password is used later to change permissions or remove the protection.",
    "Strana {n}": "Page {n}",
    "Strana {n} od {N}": "Page {n} of {N}",
    "PREGLED": "PREVIEW",
    "Primeni i posle konverzije u PDF": "Also apply after converting to PDF",
    "Uključeno: posle svake konverzije u PDF.": "On: after every conversion to PDF.",
    "Isključeno za konverziju u PDF.": "Off for conversions to PDF.",
    "Dodaj PDF da vidiš pregled.": "Add a PDF to see a preview.",
    "Pregled nije dostupan.": "Preview not available.",
    "Obrađujem {d} od {n}: {name}": "Processing {d} of {n}: {name}",
    "Gotovo! Novi fajlovi su pored originala. Dvoklik na red otvara fasciklu.":
        "Done! The new files are next to the originals. Double-click a row to open the folder.",
    "Završeno: {ok} od {n}. Za greške vidi kolonu REZULTAT.": "Finished: {ok} of {n}. See the RESULT column for errors.",
    "Vrsta:": "Type:",
    "Tekst": "Text",
    "Izaberi sliku…": "Choose image…",
    "Veličina:": "Size:",
    "Providnost:": "Transparency:",
    "Položaj:": "Position:",
    "Centar": "Center",
    "Dijagonalno": "Diagonal",
    "Ponovljeno": "Repeated",
    "Ponovi po celoj strani": "Repeat across the page",
    "Iza sadržaja strane": "Behind the page content",
    "Slika:": "Image:",
    "Tekst:": "Text:",
    "Slika nije izabrana.": "No image chosen.",
    "automatski": "automatic",
    "Boja žiga": "Watermark color",
    "Izaberi sliku za žig": "Choose a watermark image",
    "Izaberi sliku za žig.": "Choose a watermark image.",
    "Počni od:": "Start at:",
    "Bez broja na prvoj strani": "No number on the first page",
    "Radnja:": "Action:",
    "Zaštiti lozinkom": "Protect with a password",
    "Ukloni zaštitu": "Remove protection",
    "Lozinka za otvaranje:": "Open password:",
    "opciono": "optional",
    "Lozinka vlasnika:": "Owner password:",
    "Prikaži": "Show",
    "Dozvoli štampu": "Allow printing",
    "Dozvoli kopiranje teksta": "Allow copying text",
    "Dozvoli izmene": "Allow changes",
    "Lozinka:": "Password:",
    "Ako PDF ima ograničenja (štampa, kopiranje), upiši lozinku vlasnika.":
        "If the PDF has restrictions (printing, copying), enter the owner password.",
    "Zaštiti": "Protect",
    "Uključeno: posle svake konverzije u PDF. Lozinke su sačuvane šifrovane za tvoj Windows nalog.":
        "On: after every conversion to PDF. The passwords are stored encrypted for your Windows account.",
    "zaštićeno": "protected",
    "otključano": "unlocked",
    "da": "yes",
    "ne": "no",
    "Otvaranje: {v}": "Opening: {v}",
    "lozinka": "password",
    "slobodno": "free",
    "Štampa: {v}": "Printing: {v}",
    "Kopiranje: {v}": "Copying: {v}",
    "Izmene: {v}": "Changes: {v}",
    "Zaštićen": "Protected",
    "Nije zaštićen": "Not protected",
    "Podesi": "Set up",
    "Posle konverzije u PDF: {steps}": "After converting to PDF: {steps}",
    # praćenje fascikli (watch_ui, watch_folder)
    "Praćenje fascikli: {err}": "Folder watching: {err}",
    "Kad u praćenu fasciklu stigne nov fajl, sam se konvertuje (npr. sve što stigne u Preuzimanja kao PDF ide u Word).":
        "When a new file arrives in a watched folder, it is converted automatically (e.g. every PDF that lands in Downloads goes to Word).",
    "Prati fascikle dok aplikacija radi": "Watch folders while the app is running",
    "Nema pravila. Klikni „Dodaj…“.": "No rules. Click “Add…”.",
    "Dodaj…": "Add…",
    "Izmeni…": "Edit…",
    "Isključi": "Disable",
    "Uključi": "Enable",
    "Pokreni sa Windowsom (u pozadini)": "Start with Windows (in the background)",
    "Aplikacija se pri prijavi pokreće bez prozora i prati fascikle; otvaraš je iz ikonice pored sata.":
        "The app starts without a window when you sign in and watches folders; open it from the icon next to the clock.",
    "Pravilo praćenja": "Watch rule",
    "Novo pravilo praćenja": "New watch rule",
    "Fascikla koju pratim": "Folder to watch",
    "Izaberi…": "Browse…",
    "Izaberi fasciklu": "Choose a folder",
    "Prati i podfascikle": "Include subfolders",
    "Pretvori u": "Convert to",
    "Slike (PNG)": "Images (PNG)",
    "Samo fajlovi sa ekstenzijom": "Only files with extension",
    "Sačuvaj rezultat": "Save result",
    "Pored originala": "Next to the original",
    "U fasciklu": "To a folder",
    "Posle konverzije original": "After conversion, the original",
    "Ostavi": "Keep",
    "Premesti u „Obrađeno“": "Move to “Processed”",
    "Obriši (u Korpu)": "Delete (to Recycle Bin)",
    "Original ostaje gde je; isti fajl se ne konvertuje ponovo.":
        "The original stays where it is; the same file is not converted again.",
    "Original ide u podfasciklu „Obrađeno“ pored sebe.": "The original is moved to a “Processed” subfolder next to it.",
    "Original ide u Korpu. Na disku bez Korpe (mreža, USB) premešta se u „Obrađeno“.":
        "The original goes to the Recycle Bin. On drives without one (network, USB) it is moved to “Processed”.",
    "Obradi i fajlove koji su već u fascikli": "Also convert files already in the folder",
    "Inače se obrađuju samo fajlovi koji stignu posle čuvanja pravila.":
        "Otherwise only files that arrive after the rule is saved are converted.",
    "Izaberi izlaznu fasciklu ili „Pored originala“.": "Choose an output folder or “Next to the original”.",
    "u {f}": "to {f}",
    "Obrađeno": "Processed",
    "Pauziraj praćenje": "Pause watching",
    "Izađi": "Quit",

    # ------------------------------------------------------------ installer\ (setup.exe, Deinstaliraj.exe)
    "Instalacija — {name}": "Setup — {name}",
    "Verzija {v}": "Version {v}",
    "Ova verzija je već instalirana. Instaliraću je ponovo; podešavanja i istorija ostaju.":
        "This version is already installed. I'll install it again; settings and history are kept.",
    "Na računaru je verzija {old}. Zameniću je verzijom {new}; podešavanja i istorija ostaju.":
        "Version {old} is installed. I'll replace it with version {new}; settings and history are kept.",
    "Pretvara PDF u Word, PowerPoint i Excel i nazad — sve lokalno, na tvom računaru.":
        "Converts PDF to Word, PowerPoint and Excel and back — all locally, on your computer.",
    "Fascikla:": "Folder:",
    "Napravi prečicu na radnoj površini": "Create a desktop shortcut",
    "Instalira se samo za tvoj nalog i ne traži administratorska prava.":
        "Installs for your account only and doesn't need administrator rights.",
    "Instaliraj": "Install",
    "Pokreni": "Launch",
    "Gde da instaliram?": "Where should I install it?",
    "Konverter je otvoren": "The converter is open",
    "Konverter fajlova je sada otvoren. Zatvoriću ga da bih ga zamenio novom verzijom. Nastavi?":
        "File Converter is open right now. I'll close it to replace it with the new version. Continue?",
    "Instaliram…": "Installing…",
    "Gotovo!": "Done!",
    "{name} {v} je instaliran. Naći ćeš ga u Start meniju.": "{name} {v} is installed. You'll find it in the Start menu.",
    "Prečica je i na radnoj površini.": "There is also a shortcut on the desktop.",
    "Instalacija nije uspela": "Setup failed",
    "Uklanjanje — {name}": "Uninstall — {name}",
    "Ukloni {name}": "Remove {name}",
    "Ukloniću program, prečice i stavku iz menija desnog klika. Fajlovi koje si konvertovao ostaju.":
        "I'll remove the program, its shortcuts and the right-click menu item. Files you converted are kept.",
    "Obriši i podešavanja i istoriju": "Also delete settings and history",
    "Uklonjeno": "Removed",
    "{name} je uklonjen sa računara.": "{name} has been removed from this computer.",
    "Uklanjanje nije uspelo": "Uninstall failed",
    "Konverter fajlova je sada otvoren. Zatvoriću ga. Nastavi?": "File Converter is open right now. I'll close it. Continue?",
    "Uklanjam…": "Removing…",
    "Uklanjanje": "Uninstall",
    "U fascikli „{d}“ nema instalacije Konvertera.": "There is no File Converter installation in “{d}”.",
    "Aplikacija nije završila „{arg}“ na vreme.": "The app didn't finish “{arg}” in time.",
    "Ne mogu da obrišem {n} fajl(ova), npr. „{f}“. Zatvori aplikaciju i pokušaj ponovo.":
        "Can't delete {n} file(s), e.g. “{f}”. Close the app and try again.",
    "Instalacioni paket je prazan.": "The setup package is empty.",
    "Fascikla „{d}“ nije prazna i u njoj nije Konverter. Izaberi drugu.":
        "The folder “{d}” isn't empty and doesn't contain the converter. Choose another one.",
    "Instalacija je otkazana.": "Setup was cancelled.",
    "Raspakujem fajlove…": "Unpacking files…",
    "Zamenjujem fajlove…": "Replacing files…",
    "Pravim prečice…": "Creating shortcuts…",
    "PDF ⇄ Word · PowerPoint · Excel": "PDF ⇄ Word · PowerPoint · Excel",
    "Dodajem stavku u meni desnog klika…": "Adding the right-click menu item…",
    "Gotovo.": "Done.",
    "Zatvaram Konverter…": "Closing the converter…",
    "Uklanjam stavku iz menija desnog klika…": "Removing the right-click menu item…",
    "Brišem prečice…": "Deleting shortcuts…",
    "Brišem fajlove…": "Deleting files…",
    "Brišem podešavanja…": "Deleting settings…",

    # ------------------------------------------------------------ ispravke posle provere
    "Greška pri radu sa fajlom: {err}": "File error: {err}",
    "Fajl „{name}“ je otvoren u drugom programu. Zatvori ga i pokušaj ponovo.":
        "“{name}” is open in another program. Close it and try again.",
    "Nemam pravo da pišem u fasciklu „{folder}“. Izaberi drugu fasciklu.":
        "I'm not allowed to write to the folder “{folder}”. Choose another folder.",
    "Fajl je oštećen ili nije u ispravnom formatu.": "The file is damaged or not in a valid format.",
    "Prezentacija nema nijedan slajd za izvoz.": "The presentation has no slides to export.",
    "{app} nije uspeo da obradi fajl. Fajl je možda oštećen.": "{app} couldn't process the file. It may be damaged.",
    "Fajl je prazan (0 bajtova).": "The file is empty (0 bytes).",
    "PDF je oštećen ili nije pravi PDF.": "The PDF is damaged or not a real PDF.",
    "PDF je oštećen ili nema nijednu stranu.": "The PDF is damaged or has no pages.",
    "Fajl je oštećen ili nije ispravan {fmt} fajl.": "The file is damaged or not a valid {fmt} file.",
    "„{name}“ je zaštićen (ograničene su štampa, kopiranje ili izmene), a nova kopija bi bila bez te zaštite. "
    "Prvo ukloni zaštitu u kartici Zaštita.":
        "“{name}” is protected (printing, copying or editing is restricted), and a new copy would lose that "
        "protection. Remove the protection on the Protection tab first.",
    "Izveštaj": "Report",
    "Ažuriranje nije uspelo": "Update failed",
    "Nova verzija nije instalirana; prethodna radi kao i ranije.\n\n{err}":
        "The new version was not installed; the previous one works as before.\n\n{err}",
    "Ne mogu da obrišem {n} fajl(ova), npr. „{f}“: drži ga neki program (npr. antivirus). Pokušaj ponovo za minut.":
        "Can't delete {n} file(s), e.g. “{f}”: a program (such as antivirus) is holding it. Try again in a minute.",
    "Fajl „{f}“ je zauzet (drži ga neki program, npr. antivirus), pa nova verzija nije instalirana. "
    "Prethodna je ostala netaknuta; pokušaj ponovo za minut.":
        "The file “{f}” is in use (a program such as antivirus is holding it), so the new version was not "
        "installed. The previous one is untouched; try again in a minute.",
    "Otvori izabrani fajl": "Open the selected file",
    "Izaberi strane": "Choose pages",
    "Meni za izabrani red": "Menu for the selected row",
    # ------------------------------------------------------------ PDF → PowerPoint: verni izgled, fontovi
    "Verni izgled": "Exact look",
    "(verni izgled)": "(exact look)",
    "Slajd izgleda kao original: oblici i slike su verna slika u pozadini, a sav tekst je izmenjiv, "
    "u originalnim fontovima.":
        "The slide looks like the original: shapes and images are an exact background picture, and all "
        "text is editable, in the original fonts.",
    "Originalni fontovi iz PDF-a": "Original fonts from the PDF",
    "Fontovi ugrađeni u PDF ugrađuju se i u PowerPoint i Word, pa tekst izgleda kao u originalu i na računaru "
    "koji te fontove nema. U PDF-u su samo slova koja se u dokumentu pojavljuju: novo slovo koga nema PowerPoint "
    "piše drugim fontom.":
        "Fonts embedded in the PDF are embedded in PowerPoint and Word too, so text looks like the original even on a "
        "computer without those fonts. The PDF holds only the letters used in the document: PowerPoint writes "
        "a new letter that is missing in another font.",
    # ------------------------------------------------------------ kontrola kvaliteta
    "KVALITET": "QUALITY",
    "Kontrola kvaliteta…": "Quality check…",
    "Strana nedostaje u rezultatu.": "The page is missing in the result.",
    "Nedostaje tekst ({p} %): {words}": "Missing text ({p} %): {words}",
    "Tekst pomeren: {p} % delova je dalje od 1 pt (najviše {d} pt).":
        "Text moved: {p} % of pieces are more than 1 pt off (at most {d} pt).",
    "Izgled se razlikuje ({p} % sličnosti).": "The look differs ({p} % similar).",
    "Brojevi iz PDF-a kojih nema u tabeli ({p} %): {nums}": "Numbers from the PDF missing in the table ({p} %): {nums}",
    "Ocena: {s} %": "Score: {s} %",
    "tekst preneto {p} %": "text carried over {p} %",
    "na mestu {p} %": "in place {p} %",
    "izgled {p} %": "look {p} %",
    "Kontrola kvaliteta — {name}": "Quality check — {name}",
    "Sve strane su u redu.": "All pages are fine.",
    "Strana sa napomenom: {n}. Izaberi stranu da vidiš razlike.": "Pages with a note: {n}. Select a page to see the differences.",
    "(Tok teksta: raspored se ne poredi, samo da li je sav tekst prenet.)":
        "(Flowing text: the layout is not compared, only whether all text was carried over.)",
    "OCENA": "SCORE",
    "NAPOMENA": "NOTE",
    "ceo dokument": "whole document",
    "u redu": "fine",
    "Za ovaj cilj nema poređenja izgleda.": "There is no visual comparison for this target.",
    "Pripremam stranu {n}…": "Preparing page {n}…",
    "Strana ne postoji u rezultatu.": "The page does not exist in the result.",
    "Original": "Original",
    "Razlike": "Differences",
    "Kontrola kvaliteta posle konverzije": "Quality check after converting",
    "PDF → Word, PowerPoint i Excel: rezultat se uporedi sa originalom (tekst, položaj, izgled). Ocena je u "
    "koloni KVALITET; desni klik → „Kontrola kvaliteta…“ prikazuje razlike po stranama.":
        "PDF → Word, PowerPoint and Excel: the result is compared with the original (text, placement, look). "
        "The score is in the QUALITY column; right-click → “Quality check…” shows the differences per page.",
    "Instaler za ažuriranje nije potpisan istim izdavačem kao aplikacija i neće biti pokrenut.":
        "The update installer is not signed by the same publisher as the app and will not be run.",
    "OCR jezik „{lang}“ nije podržan.": "OCR language “{lang}” is not supported.",
    "OCR: strana nije prepoznata (ostala je samo slika)": "OCR: page not recognized (only the image remains)",
    "OCR: nesigurne reči ({n}): {words}": "OCR: uncertain words ({n}): {words}",
    "Izgled:": "Layout:",
    "Tok teksta": "Flowing text",
    "Slajdovi (PowerPoint, Keynote) dobijaju verni izgled, a ostali dokumenti tok teksta sa pasusima. "
    "Fontovi iz PDF-a se ugrađuju.":
        "Slides (PowerPoint, Keynote) get the exact look, other documents get flowing text with paragraphs. "
        "Fonts from the PDF are embedded.",
    "Word prepoznaje pasuse, naslove i tabele, pa tekst teče i lako se dopisuje. "
    "Fontovi iz PDF-a se vraćaju i ugrađuju.":
        "Word recognizes paragraphs, headings and tables, so text flows and is easy to extend. "
        "Fonts from the PDF are restored and embedded.",
    "Svaka strana izgleda kao original: slike i oblici su u pozadini, a sav tekst je izmenjiv, na tačnom "
    "mestu i u originalnim fontovima.":
        "Every page looks like the original: images and shapes are in the background, and all text is "
        "editable, in exactly the right place and in the original fonts.",
    "Proveri položaj teksta kroz Office": "Check text placement through Office",
    "PDF → PowerPoint i PDF → Word (verni izgled): posle konverzije PowerPoint ili Word iscrta dokument, a "
    "svaki red teksta se pomeri tačno na mesto iz PDF-a. Sporije, ali najverniji raspored.":
        "PDF → PowerPoint and PDF → Word (exact look): after converting, PowerPoint or Word lays out the "
        "document and every line of text is moved exactly to its place in the PDF. Slower, but the most "
        "faithful layout.",
    # glavni prozor: „Konvertuj fajl(ove) u:“, redosled, nova konverzija
    "Konvertuj fajl u:": "Convert file to:",
    "Konvertuj fajlove u:": "Convert files to:",
    "↓ Dole": "↓ Down",
    "↑ Gore": "↑ Up",
    "{n} fajl": ("{n} file", "{n} files"),
    "Svaka strana postaje posebna slika (ime_str-001.png …) u izabranoj rezoluciji.":
        "Every page becomes a separate image (name_str-001.png …) in the chosen resolution.",
    "Word, PowerPoint, Excel i slike postaju PDF (kvalitet i PDF/A su u Podešavanjima → PDF).":
        "Word, PowerPoint, Excel and images become PDF (quality and PDF/A are in Settings → PDF).",
    "Word, PowerPoint, Excel i slike se pretvaraju preko PDF-a.":
        "Word, PowerPoint, Excel and images are converted through PDF.",
    "Već je {fmt} — izaberi drugi format": "Already {fmt} — choose another format",
    "Konverzija je završena: {done} uspešno, {errors} sa greškom.":
        "Conversion finished: {done} succeeded, {errors} failed.",
    "Konverzija je završena: {done} uspešno.": "Conversion finished: {done} succeeded.",
    "Da li si završio i želiš novu konverziju? Lista će biti očišćena.":
        "Are you done and do you want to start a new conversion? The list will be cleared.",
    "Nova konverzija": "New conversion",
    "Zadrži listu": "Keep list",
    # prijava e-mailom (account, account_ui)
    "Prijava trenutno nije dostupna (adresa servera nije podešena).":
        "Signing in is not available right now (the server address is not set).",
    "Server za prijavu nije dostupan. Proveri internet vezu i pokušaj ponovo.":
        "The sign-in server can't be reached. Check your internet connection and try again.",
    "Server za prijavu je vratio neočekivan odgovor. Pokušaj ponovo malo kasnije.":
        "The sign-in server returned an unexpected answer. Please try again a little later.",
    "E-mail adresa nije ispravna.": "The e-mail address is not valid.",
    "Prijava — File Converter": "Sign in — File Converter",
    "Dobro došao u File Converter": "Welcome to File Converter",
    "Za korišćenje aplikacije upiši svoju e-mail adresu. Čuva se samo da bi autor znao ko koristi aplikaciju; "
    "ne deli se i ne koristi za reklame.":
        "To use the app, enter your e-mail address. It is stored only so that the author knows who uses the "
        "app; it is never shared or used for advertising.",
    "E-mail adresa": "E-mail address",
    "Slažem se da se moj e-mail čuva kako je opisano u": "I agree that my e-mail is stored as described in the",
    "obaveštenju o privatnosti": "privacy notice",
    "Nastavi": "Continue",
    "Upiši ispravnu e-mail adresu (npr. ime@primer.com).": "Enter a valid e-mail address (e.g. name@example.com).",
    "Za nastavak potvrdi saglasnost sa obaveštenjem o privatnosti.":
        "To continue, confirm that you agree with the privacy notice.",
    "Prijavljujem…": "Signing in…",
    "Prijava nije uspela: {e}": "Signing in failed: {e}",
    "(nije prijavljen)": "(not signed in)",
    "Prijavljen e-mail": "Signed in as",
    "E-mail, nasumični broj instalacije, verzija aplikacije, vrsta procesora i jezik čuvaju se u autorovoj "
    "tabeli korisnika, uz datum prijave i poslednjeg korišćenja.":
        "Your e-mail, a random installation ID, the app version, processor type and language are stored in "
        "the author's user list, with the dates of sign-in and last use.",
    "Obaveštenje o privatnosti": "Privacy notice",
    "Obriši moje podatke": "Delete my data",
    "Tvoj e-mail i podaci ove instalacije biće obrisani iz tabele korisnika. Aplikacija se zatim zatvara; "
    "sledeći put ćeš morati ponovo da se prijaviš. Nastavi?":
        "Your e-mail and this installation's data will be deleted from the user list. The app then closes; "
        "next time you will have to sign in again. Continue?",
    "Brišem…": "Deleting…",
    "Brisanje nije uspelo: {e}": "Deleting failed: {e}",
    "Tvoji podaci su obrisani. Aplikacija se sada zatvara.": "Your data has been deleted. The app will now close.",
    "Nalog": "Account",
    # prijava: ime i e-mail; nadogradnja; izbor jezika
    "Upiši svoje ime i prezime.": "Enter your first and last name.",
    "Za korišćenje aplikacije upiši svoje ime i e-mail adresu. Čuvaju se samo da bi autor znao ko koristi "
    "aplikaciju; ne dele se i ne koriste za reklame.":
        "To use the app, enter your name and e-mail address. They are stored only so that the author knows who "
        "uses the app; they are never shared or used for advertising.",
    "Ime i prezime": "First and last name",
    "Prijavljen": "Signed in as",
    "Ime, e-mail, nasumični broj instalacije, verzija aplikacije, vrsta procesora i jezik čuvaju se u autorovoj "
    "tabeli korisnika, uz datum prijave i poslednjeg korišćenja.":
        "Your name, e-mail, a random installation ID, the app version, processor type and language are stored in "
        "the author's user list, with the dates of sign-in and last use.",
    "Tvoje ime, e-mail i podaci ove instalacije biće obrisani iz tabele korisnika. Aplikacija se zatim zatvara; "
    "sledeći put ćeš morati ponovo da se prijaviš. Nastavi?":
        "Your name, e-mail and this installation's data will be deleted from the user list. The app then closes; "
        "next time you will have to sign in again. Continue?",
    "Ažuriranje — {name}": "Updating — {name}",
    "Ažuriram {name}…": "Updating {name}…",
    "Aplikacija će se sama ponovo otvoriti za nekoliko sekundi.": "The app will reopen by itself in a few seconds.",
    "„Kao sistem“ bira jezik Windowsa (srpski, španski ili nemački), inače engleski.":
        "“Same as system” uses the Windows language (Serbian, Spanish or German), otherwise English.",
    'Redosled menjaš prevlačenjem reda mišem ili sa Alt+↑/↓': 'Drag a row with the mouse or press Alt+↑/↓ to change the order',
    'Word ne odgovara dok otvara PDF.': 'Word stopped responding while opening the PDF.',
    # ------------------------------------------------------------ layout_dialog.py (raspored na papiru)
    "Rasporedi na papiru": "Arrange on paper",
    "Prevuci slike mišem po papiru. Strelice pomeraju izabranu sliku za 1 mm (sa Shift za 10 mm), a Alt dok vučeš isključuje lepljenje.": "Drag the images on the paper with the mouse. The arrow keys move the selected image by 1 mm (10 mm with Shift); hold Alt while dragging to turn off snapping.",
    "Papir:": "Paper:",
    "Uspravno": "Portrait",
    "Položeno": "Landscape",
    "uspravno": "portrait",
    "položeno": "landscape",
    "Složi ponovo": "Arrange again",
    "Širina": "Width",
    "Visina": "Height",
    "Mera:": "Preset:",
    "Po meri": "Custom",
    "Kopije:": "Copies:",
    "Okreni 90°": "Rotate 90°",
    "Primeni na sve": "Apply to all",
    "uvećano, može biti mutno": "enlarged, may be blurry",
    "Dodaj stranu": "Add page",
    "Za tačnu veličinu štampaj na 100 % (isključi ‘Prilagodi papiru’).": "For the exact size, print at 100 % (turn off ‘Fit to paper’).",
    "Napravi PDF": "Create PDF",
    "Prazna strana": "Empty page",
    "Prazna strana na kraju ne ide u PDF.": "An empty page at the end is not added to the PDF.",
    "{paper} {orientation} · strana {n} od {total}": "{paper} {orientation} · page {n} of {total}",
    "Slike se preklapaju": "Images overlap",
    "Slike se preklapaju na strani {pages}": "Images overlap on page {pages}",
    "Nova strana": "New page",
    "Premesti na stranu": "Move to page",
    "Ukloni ovu kopiju": "Remove this copy",
    "Promena papira": "Change paper",
    "Sve slike će se ponovo složiti, a ručno pomerene slike vratiće se na početna mesta. Nastaviti?": "All images will be arranged again, and images you moved by hand will go back to their starting places. Continue?",
    "Vizitkarta": "Business card",
    "Pasoš": "Passport photo",
    "9×13": "9×13",
    "10×15": "10×15",
    "13×18": "13×18",
    "Rasporedi na papiru…": "Arrange on paper…",
    "Lista fajlova se promenila dok je prozor bio otvoren. Otvori „Rasporedi na papiru…“ ponovo.": "The file list changed while the window was open. Open “Arrange on paper…” again.",
    "PDF po rasporedu pravi se čim se završi konverzija koja je u toku.": "The PDF from the layout will be created as soon as the current conversion finishes.",
}
