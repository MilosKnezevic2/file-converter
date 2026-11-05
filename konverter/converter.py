"""Mašina za konverziju: PDF <-> Word / PowerPoint / Excel / slike.

Office -> PDF i PDF -> Word idu preko instaliranog Microsoft Office-a (COM),
pa je rezultat isti kao kad radiš "Save as" ručno. PDF -> PowerPoint,
PDF -> Excel i slike rade se u Pythonu (PyMuPDF, pypdfium2, python-pptx, openpyxl, Pillow).

Pre same konverzije PDF se po potrebi otključa (pdf_password), iseče na izabrane
strane (page_range) i provuče kroz OCR ako je skeniran (ocr). Ime i odredište
izlaza određuje output_options.
"""

from __future__ import annotations

import io
import os
import re
import sys
import threading
from contextlib import ExitStack, contextmanager
from pathlib import Path

from applog import log
from i18n import t

WORD_EXT = {".doc", ".docx", ".docm", ".rtf", ".odt"}
PPT_EXT = {".ppt", ".pptx", ".pptm", ".odp"}
EXCEL_EXT = {".xls", ".xlsx", ".xlsm", ".csv", ".ods"}
PDF_EXT = {".pdf"}
SUPPORTED_EXT = WORD_EXT | PPT_EXT | EXCEL_EXT | PDF_EXT

# Ciljni formati
WORD, PPT, EXCEL, PDF = "docx", "pptx", "xlsx", "pdf"
TARGET_LABELS = {WORD: "Word", PPT: "PowerPoint", EXCEL: "Excel", PDF: "PDF"}


class ConversionError(Exception):
    pass


# Posle ConversionError: images i output_options ga uvoze
from images import IMAGE, IMAGE_EXT, IMAGES  # noqa: E402
import output_options as oo  # noqa: E402

SUPPORTED_EXT = SUPPORTED_EXT | IMAGE_EXT
TARGET_LABELS.update({IMAGE: "Slika", IMAGES: "Slike"})
PDFIUM_LOCK = threading.RLock()   # pypdfium2 nije thread-safe (pregled i konverzija)


def kind_of(path: str | Path) -> str | None:
    ext = Path(path).suffix.lower()
    if ext in PDF_EXT:
        return PDF
    if ext in WORD_EXT:
        return WORD
    if ext in PPT_EXT:
        return PPT
    if ext in EXCEL_EXT:
        return EXCEL
    if ext in IMAGE_EXT:
        return IMAGE
    return None


def is_supported(kind: str | None, target: str) -> bool:
    """PDF ide u Word/PowerPoint/Excel/slike, a Office fajlovi i slike u PDF."""
    if kind is None:
        return False
    if kind == PDF:
        return target in (WORD, PPT, EXCEL, IMAGES)
    return target == PDF


def target_for(path: str | Path, pdf_target: str) -> str | None:
    """PDF ide u izabrani format, a sve Office datoteke idu u PDF."""
    kind = kind_of(path)
    if kind is None:
        return None
    return pdf_target if kind == PDF else PDF


def explain_dialog(app: str, title: str) -> str:
    if "licen" in title.lower():
        return t("{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} "
                 "jednom ručno, klikni „Accept“ i pokušaj ponovo.", app=app)
    if "sign in" in title.lower() or "prijav" in title.lower() or "activ" in title.lower():
        return t("{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo.", app=app)
    return t("{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u "
             "{app}-u da vidiš o čemu se radi.", app=app, title=title)


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    n = 1
    while True:
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not candidate.exists():
            return candidate
        n += 1


_EXE = {"Word": "WINWORD.EXE", "PowerPoint": "POWERPNT.EXE", "Excel": "EXCEL.EXE"}
_BUSY_HRESULTS = {-2147418111, -2147417846}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
_WORD_OPTIONS_KEY = r"Software\Microsoft\Office\16.0\Word\Options"
_PROGRESS_TITLE = re.compile(r"waiting|printing|publishing|saving|exporting|čeka|štamp|objavljiv|čuvanj", re.I)


def _automation_pids(exe: str) -> set[int]:
    """PID-ovi Office procesa pokrenutih automatizacijom (ne korisnikovih prozora)."""
    import win32com.client

    wmi = win32com.client.GetObject("winmgmts:")
    rows = wmi.ExecQuery(f"SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='{exe}'")
    return {int(r.ProcessId) for r in rows if r.CommandLine and "-embedding" in r.CommandLine.lower()}


def _kill(pid: int):
    import ctypes

    handle = ctypes.windll.kernel32.OpenProcess(0x0001, False, pid)  # PROCESS_TERMINATE
    if handle:
        ctypes.windll.kernel32.TerminateProcess(handle, 1)
        ctypes.windll.kernel32.CloseHandle(handle)


class OfficeSession:
    """Drži Word/PowerPoint/Excel otvorene tokom cele serije i zatvara ih na kraju.

    Koristi DispatchEx, tako da se otvara posebna, skrivena instanca i ne dira
    dokumente koje korisnik već ima otvorene.
    """

    def __init__(self):
        self._apps: dict[str, object] = {}
        self._pids: dict[str, set[int]] = {}
        self._com_ready = False
        self.killed = False
        self._pdf_warning_prev: object = ...  # ... = nismo dirali registry

    def __enter__(self):
        import pythoncom

        pythoncom.CoInitialize()
        self._com_ready = True
        return self

    def __exit__(self, *exc):
        for name, app in self._apps.items():
            # PowerPoint je jedna instanca na računaru: ne gasi ga ako ga nije pokrenula ova sesija
            if name == "PowerPoint" and not self._pids.get(name):
                continue
            try:
                app.Quit()
            except Exception:
                for pid in self._pids.get(name, ()):
                    _kill(pid)
        self._apps.clear()
        self._restore_pdf_warning()
        if self._com_ready:
            import pythoncom

            pythoncom.CoUninitialize()

    def kill_all(self):
        """Za dugme „Otkaži“: gasi skrivene instance koje je ova sesija pokrenula.
        Bezbedno je zvati iz drugog thread-a."""
        self.killed = True
        for pids in self._pids.values():
            for pid in pids:
                _kill(pid)

    def blocking_dialogs(self) -> list[tuple[str, str]]:
        """Vidljivi prozori skrivenih Office instanci = dijalog koji čeka odgovor
        (npr. prihvatanje licence). Vraća [(aplikacija, naslov)]. Bez COM-a, pa
        može iz bilo kog thread-a."""
        import win32gui
        import win32process

        owner = {pid: name for name, pids in list(self._pids.items()) for pid in pids}
        found: list[tuple[str, str]] = []

        def visit(hwnd, _):
            if win32gui.IsWindowVisible(hwnd):
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                title = win32gui.GetWindowText(hwnd) or win32gui.GetClassName(hwnd)
                # Prozori sa napretkom („Waiting for printer…“, „Publishing…“) nestaju sami
                if pid in owner and not _PROGRESS_TITLE.search(title):
                    found.append((owner[pid], title))
            return True

        win32gui.EnumWindows(visit, None)
        found.sort(key=lambda f: "licen" not in f[1].lower())  # licenca je najčešći krivac
        return found

    def app(self, name: str):
        if name not in self._apps:
            import win32com.client

            if name == "Word":
                self._suppress_pdf_warning()
            try:
                before = _automation_pids(_EXE[name])
            except Exception:
                before = None
            try:
                app = retry(lambda: win32com.client.DispatchEx(f"{name}.Application"))
            except Exception as e:
                raise ConversionError(t("Ne mogu da pokrenem {app}: {error}", app=name, error=_com_message(e))) from e
            if before is not None:
                try:
                    self._pids[name] = _automation_pids(_EXE[name]) - before
                except Exception:
                    pass
            settings = {"DisplayAlerts": 1 if name == "PowerPoint" else 0}  # ppAlertsNone = 1
            if name in ("Word", "Excel"):
                settings["Visible"] = False
            if name == "Excel":
                settings.update(ScreenUpdating=False, AskToUpdateLinks=False)
            for attr, val in settings.items():
                try:
                    retry(lambda: setattr(app, attr, val))
                except Exception:
                    pass
            self._apps[name] = app
            if name == "Word":
                _word_pdf_printer(app)
        return self._apps[name]

    # Word pri otvaranju PDF-a pita „Word će sada konvertovati PDF…“. Taj prozor se
    # ne vidi u skrivenoj instanci i blokira je, pa ga gasimo samo dok traje sesija.
    def _suppress_pdf_warning(self):
        import winreg

        try:
            key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, _WORD_OPTIONS_KEY)
            try:
                self._pdf_warning_prev = winreg.QueryValueEx(key, "DisableConvertPdfWarning")[0]
            except FileNotFoundError:
                self._pdf_warning_prev = None
            winreg.SetValueEx(key, "DisableConvertPdfWarning", 0, winreg.REG_DWORD, 1)
            winreg.CloseKey(key)
        except OSError:
            pass

    def _restore_pdf_warning(self):
        import winreg

        if self._pdf_warning_prev is ...:
            return
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _WORD_OPTIONS_KEY, 0, winreg.KEY_SET_VALUE)
            if self._pdf_warning_prev is None:
                winreg.DeleteValue(key, "DisableConvertPdfWarning")
            else:
                winreg.SetValueEx(key, "DisableConvertPdfWarning", 0, winreg.REG_DWORD, self._pdf_warning_prev)
            winreg.CloseKey(key)
        except OSError:
            pass
        self._pdf_warning_prev = ...


def pdf_printer() -> str | None:
    """Ime lokalnog „Microsoft Print to PDF“ štampača (ime može biti prevedeno, drajver ne)."""
    try:
        import win32print

        for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL, None, 2):
            if (p.get("pDriverName") or "").lower() == "microsoft print to pdf":
                return p["pPrinterName"]
    except Exception:
        pass
    return None


def _word_pdf_printer(word):
    """Word pri prvom izvozu u PDF čeka podrazumevani štampač; ako je to isključen mrežni
    štampač, to traje 45–95 s. Ova instanca dobija „Microsoft Print to PDF“, a sistemski
    štampač se ne menja (DoNotSetAsSysDefault=1; word.ActivePrinter bi ga promenio)."""
    printer = pdf_printer()
    if not printer:
        return
    try:
        wb = word.WordBasic
        wb._FlagAsMethod("FilePrintSetup")
        wb.FilePrintSetup(printer, 0, 0, 1)  # .Printer, .Options, .Network, .DoNotSetAsSysDefault
    except Exception:
        log.info("Word: ne mogu da izaberem PDF štampač", exc_info=True)


def retry(fn, attempts: int = 120, delay: float = 0.5):
    """Office odbija pozive dok se pokreće ili je zauzet; tada sačekaj i probaj ponovo."""
    import time

    for i in range(attempts):
        try:
            return fn()
        except Exception as e:
            code = getattr(e, "hresult", None) or (e.args[0] if e.args else None)
            if code in _BUSY_HRESULTS and i < attempts - 1:
                time.sleep(delay)
                continue
            raise


def _com_message(e: Exception) -> str:
    # pywintypes.com_error nosi opis u args[2][2]
    try:
        detail = e.args[2][2]
        if detail:
            return str(detail).strip()
    except Exception:
        pass
    return str(e)


# ---------------------------------------------------------------- Office -> PDF

# Svaki poziv ide kroz retry(): Office često odbije poziv dok još učitava fajl.

# Fajl se uvek otvara sa nekom lozinkom (pdf_password.NO_PASSWORD kad je nemamo): bez nje
# Office na šifrovanom fajlu otvori nevidljiv prozor „Password“ i visi. Opcije izlaza
# (kvalitet, PDF/A) dolaze iz output_options; bez njih je „Za štampu“, bez PDF/A.

def word_to_pdf(session: OfficeSession, src: Path, dst: Path, password: str | None = None,
                opts: "oo.OutputOptions | None" = None):
    import pdf_password

    doc = pdf_password.open_word(session.app("Word"), src, password)
    try:
        # 17 = wdExportFormatPDF, 1 = obeleživači iz naslova; OptimizeFor i PDF/A iz opts
        retry(lambda: doc.ExportAsFixedFormat(
            OutputFileName=str(dst), ExportFormat=17, OpenAfterExport=False,
            CreateBookmarks=1, DocStructureTags=True,
            **oo.apply_pdf_options("Word", opts or oo.OutputOptions()),
        ))
    finally:
        retry(lambda: doc.Close(SaveChanges=0))


def ppt_to_pdf(session: OfficeSession, src: Path, dst: Path, password: str | None = None,
               opts: "oo.OutputOptions | None" = None):
    import pdf_password

    pres = pdf_password.open_powerpoint(session.app("PowerPoint"), src, password)
    try:
        # ExportAsFixedFormat umesto SaveAs(…, 32): samo on prima kvalitet i PDF/A.
        # PrintRange=None je obavezan, inače pywin32 javlja „Type mismatch“.
        retry(lambda: pres.ExportAsFixedFormat(
            str(dst), 2, PrintRange=None, OutputType=1, PrintHiddenSlides=False,
            IncludeDocProperties=True, DocStructureTags=True, BitmapMissingFonts=True,
            **oo.apply_pdf_options("PowerPoint", opts or oo.OutputOptions()),
        ))
    finally:
        retry(lambda: pres.Close())


def excel_to_pdf(session: OfficeSession, src: Path, dst: Path, password: str | None = None,
                 opts: "oo.OutputOptions | None" = None):
    """PDF/A za Excel (make_pdfa) radi convert() posle isecanja strana."""
    import pdf_password

    excel = session.app("Excel")
    wb = pdf_password.open_excel(excel, src, password)
    quality = oo.apply_pdf_options("Excel", opts or oo.OutputOptions())["Quality"]
    # 0 = xlTypePDF, svi listovi; Quality je 3. pozicioni argument
    export = lambda: retry(lambda: wb.ExportAsFixedFormat(0, str(dst), quality))
    try:
        _with_pdf_printer(excel, export)
    finally:
        retry(lambda: wb.Close(SaveChanges=False))


def _with_pdf_printer(excel, fn):
    """Excel raspoređuje strane prema aktivnom štampaču. Ako je to mrežni štampač koji
    je isključen, Excel ga dugo čeka i na kraju ne napravi PDF. Zato skrivena instanca
    koristi „Microsoft Print to PDF“, a podrazumevani štampač u Windowsu ostaje isti."""
    import win32print
    import winreg

    name = "Microsoft Print to PDF"
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Devices")
        port = winreg.QueryValueEx(key, name)[0].split(",")[-1]
        winreg.CloseKey(key)
    except OSError:
        return fn()  # nema PDF štampača: probaj sa podrazumevanim
    default_before = win32print.GetDefaultPrinter()
    try:
        # Excel ime štampača piše na jeziku Office-a: „X on Ne00:“, „X na Ne00:“, „X auf Ne00:“
        for joiner in (" on ", " na ", " auf "):
            try:
                excel.ActivePrinter = f"{name}{joiner}{port}"
                break
            except Exception:
                continue
        fn()
    except Exception as e:
        if re.search(r"printer|štampač|drucker", _com_message(e), re.I):
            raise ConversionError(t("Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. "
                                  "Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.")) from e
        raise
    finally:
        if win32print.GetDefaultPrinter() != default_before:
            win32print.SetDefaultPrinter(default_before)


# ---------------------------------------------------------------- PDF -> Word

def pdf_to_word(session: OfficeSession, src: Path, dst: Path):
    word = session.app("Word")
    doc = retry(lambda: word.Documents.Open(
        str(src), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False,
        Format=0, Visible=False,
    ))
    try:
        retry(lambda: doc.SaveAs2(str(dst), FileFormat=16))  # 16 = wdFormatDocumentDefault (.docx)
    finally:
        retry(lambda: doc.Close(SaveChanges=0))


# ---------------------------------------------------------------- PDF -> PowerPoint

def pdf_to_ppt(src: Path, dst: Path, dpi: int = 200, progress=None):
    """Svaka strana postaje slajd (verna slika strane), a tekst strane ide u beleške."""
    import pypdfium2 as pdfium
    from pptx import Presentation
    from pptx.util import Emu, Inches

    with PDFIUM_LOCK:
        pdf = _open_pdf(pdfium, src)
    try:
        n = len(pdf)
        if n == 0:
            raise ConversionError(t("PDF nema nijednu stranu."))
        with PDFIUM_LOCK:
            first_w, first_h = pdf[0].get_size()

        prs = Presentation()
        slide_w = Inches(13.333)
        slide_h = int(slide_w * first_h / first_w)
        slide_h = max(Inches(1), min(slide_h, Inches(56)))
        prs.slide_width, prs.slide_height = slide_w, Emu(slide_h)
        blank = prs.slide_layouts[6]

        for i in range(n):
            with PDFIUM_LOCK:
                page = pdf[i]
                pw, ph = page.get_size()
                image = page.render(scale=dpi / 72).to_pil()
                text = page.get_textpage().get_text_range().strip()
                page.close()
            buf = io.BytesIO()
            image.save(buf, format="PNG", optimize=True)
            buf.seek(0)

            # Uklopi stranu u slajd uz očuvane proporcije
            ratio = min(slide_w / pw, slide_h / ph)
            w, h = int(pw * ratio), int(ph * ratio)
            left, top = (slide_w - w) // 2, (slide_h - h) // 2
            slide = prs.slides.add_slide(blank)
            slide.shapes.add_picture(buf, left, top, w, h)
            if text:
                slide.notes_slide.notes_text_frame.text = text.replace("\r\n", "\n")
            if progress:
                progress(i + 1, n)
        prs.save(str(dst))
    finally:
        with PDFIUM_LOCK:
            pdf.close()


def _open_pdf(pdfium, src: Path):
    try:
        return pdfium.PdfDocument(str(src))
    except pdfium.PdfiumError as e:
        if "password" in str(e).lower():
            raise ConversionError(t("PDF je zaštićen lozinkom.")) from e
        raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=e)) from e


# ---------------------------------------------------------------- PDF -> Excel

_NUM_PLAIN = re.compile(r"^[-+]?\d+$")
_NUM_DOT_DEC = re.compile(r"^[-+]?(\d{1,3}(,\d{3})+|\d+)\.\d+$")    # 1,234.56 / 12.5
_NUM_COMMA_DEC = re.compile(r"^[-+]?(\d{1,3}(\.\d{3})+|\d+),\d+$")  # 1.234,56 / 12,5
_NUM_DOT_THOUS = re.compile(r"^[-+]?\d{1,3}(\.\d{3})+$")            # 1.234.567
_NUM_COMMA_THOUS = re.compile(r"^[-+]?\d{1,3}(,\d{3})+$")           # 1,234,567


def _detect_decimal(cells) -> str:
    """Pogodi da li dokument koristi decimalni zarez (sr/de) ili tačku (en)."""
    comma = dot = 0
    for c in cells:
        s = c.replace(" ", "").replace(" ", "")
        if _NUM_COMMA_DEC.match(s) and not _NUM_DOT_DEC.match(s):
            comma += 1
        elif _NUM_DOT_DEC.match(s) and not _NUM_COMMA_DEC.match(s):
            dot += 1
    return "," if comma > dot else "."


def _to_number(value: str, decimal: str):
    s = value.strip().replace(" ", "").replace(" ", "")
    if not s or len(s) > 20:
        return None
    if s.startswith("0") and len(s) > 1 and s[1].isdigit():
        return None  # vodeće nule (šifre, telefoni) ostaju tekst
    if _NUM_PLAIN.match(s):
        return int(s)
    if decimal == ",":
        if _NUM_COMMA_DEC.match(s) or _NUM_DOT_THOUS.match(s):
            return float(s.replace(".", "").replace(",", "."))
    else:
        if _NUM_DOT_DEC.match(s) or _NUM_COMMA_THOUS.match(s):
            return float(s.replace(",", ""))
    return None


def pdf_to_excel(src: Path, dst: Path, progress=None, selected: list[int] | None = None, one_sheet: bool = False):
    """Tabele (sa linijama i bez njih) u listove; vidi pdf_excel.py."""
    import pdf_excel

    pdf_excel.export(src, dst, selected=selected, one_sheet=one_sheet, progress=progress)


# ---------------------------------------------------------------- javni ulaz

PPT_EDITABLE, PPT_IMAGES = "editable", "images"
SLIDE_SIZE_AUTO = "auto"


def convert(session: OfficeSession | None, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, *,
            pages: str | None = None, password: str | None = None, ask_password=None,
            ocr_enabled: bool = True, ocr_lang: str | None = None, ocr_progress=None,
            image_opts: dict | None = None, excel_selected: list[int] | None = None,
            excel_one_sheet: bool = False, slide_size: str = SLIDE_SIZE_AUTO,
            opts: "oo.OutputOptions | None" = None, n: int = 1, ask=None, reserved: set | None = None) -> Path:
    """Konvertuje jedan fajl i vraća putanju rezultata.

    pages: „1-3, 8“ (strane PDF-a; za Office strane PDF-a koji nastaje; prazno = sve).
    password / ask_password: lozinka, odnosno ask(poruka|None) -> lozinka|None za šifrovan fajl
    (ask_password.known, ako postoji, je lozinka zapamćena za celu seriju).
    ocr_*: skenirani PDF prvo dobija tekstualni sloj (ocr.py).
    image_opts: {"fmt", "dpi", "page", "orientation", "margin_mm"} za slike.
    opts, n, ask, reserved: ime i odredište izlaza (output_options); n je redni broj u seriji.
    Kad izlaz postoji i izabrano je „Preskoči“, diže oo.Skipped (nije ConversionError)."""
    src = Path(src).resolve()
    if not src.exists():
        raise ConversionError(t("Fajl ne postoji."))
    kind = kind_of(src)
    if kind is None:
        raise ConversionError(t("Format {ext} nije podržan.", ext=src.suffix))
    if not is_supported(kind, target):
        raise ConversionError(t("Konverzija {src} → {dst} nije podržana.", src=TARGET_LABELS[kind],
                                 dst=TARGET_LABELS.get(target, target)))

    folder = Path(out_dir).resolve() if out_dir else src.parent
    folder.mkdir(parents=True, exist_ok=True)
    if kind == IMAGE:
        return _convert_images(src, src, target, folder, progress, image_opts or {}, pages)
    if target == IMAGES:
        with _unlocked(src, password, ask_password) as pdf:
            return _convert_images(src, pdf, target, folder, progress, image_opts or {}, pages)

    if opts is None:
        final = unique_path(folder / f"{src.stem}.{target}")
    else:
        name = oo.render_name(src, target, opts, n)
        final = oo.resolve_destination(folder, name, opts, ask=ask, reserved=reserved)
        if final is None:
            raise oo.Skipped(name)
    dst = oo.work_path(final)   # == final, osim kad se postojeći fajl prepisuje

    import page_range

    try:
        if kind != PDF:
            _office_to_pdf(session, kind, src, dst, password, ask_password, opts)
            page_range.trim_pdf(dst, pages)
            if kind == EXCEL and opts is not None and opts.pdf_a and not oo.make_pdfa(dst):
                log.info("PDF/A nije moguć za %s (fontovi nisu ugrađeni); ostaje običan PDF", src)
        else:
            with ExitStack() as stack:
                pdf = stack.enter_context(_unlocked(src, password, ask_password))
                pdf = stack.enter_context(page_range.selected_copy(pdf, pages))
                if ocr_enabled:
                    import ocr

                    pdf = stack.enter_context(ocr.for_target(pdf, target, ppt_mode, lang=ocr_lang or None,
                                                             progress=ocr_progress))
                if target == WORD:
                    _via_temp_copy(session, pdf_to_word, pdf, dst)
                elif target == PPT and ppt_mode == PPT_IMAGES:
                    pdf_to_ppt(pdf, dst, progress=progress)
                elif target == PPT:
                    import pdf_pptx

                    pdf_pptx.convert(pdf, dst, progress=progress, slide_size=slide_size)
                elif target == EXCEL:
                    pdf_to_excel(pdf, dst, progress=progress, selected=excel_selected, one_sheet=excel_one_sheet)
    except ConversionError:
        _cleanup(dst)   # samo radni fajl, nikad stari koji se prepisuje
        raise
    except Exception as e:
        _cleanup(dst)
        if type(e).__name__ == "_Cancelled":  # „Otkaži“ iz batch_runner-a
            raise
        raise ConversionError(_com_message(e)) from e

    if not dst.exists() or dst.stat().st_size == 0:
        _cleanup(dst)
        raise ConversionError(t("Konverzija nije napravila izlazni fajl."))
    final = oo.finalize(dst, final)
    if opts is not None:
        try:
            oo.after_file(src, final, opts)
        except OSError:
            log.exception("Ne mogu da prenesem datum na %s", final)
    return final


def _office_to_pdf(session, kind: str, src: Path, dst: Path, password, ask_password, opts):
    """Office -> PDF; šifrovan fajl dobija lozinku (pitanje najviše 3 puta)."""
    import pdf_password

    fn = {WORD: word_to_pdf, PPT: ppt_to_pdf, EXCEL: excel_to_pdf}[kind]
    run = lambda pw: _via_temp_copy(session, lambda s, a, b: fn(s, a, b, pw, opts), src, dst)
    if ask_password is None or not pdf_password.is_encrypted(src):
        return run(password)
    known = password if password is not None else getattr(ask_password, "known", None)
    pdf_password.with_password(run, ask_password, known)


@contextmanager
def _unlocked(src: Path, password, ask_password):
    """PDF bez šifrovanja: original, ili privremena dešifrovana kopija sa istim imenom.
    PDF koji ima samo zabranu štampe/kopiranja se otključa bez pitanja."""
    import pdf_password

    if not pdf_password.is_encrypted(src, include_restricted=True):
        yield src
        return
    import shutil
    import tempfile

    work = Path(tempfile.mkdtemp(prefix="konv_pw_"))
    try:
        dst = work / src.name
        known = password if password is not None else getattr(ask_password, "known", None)
        if ask_password is None:
            pdf_password.unlock_pdf(src, known, dst)
        else:
            pdf_password.with_password(lambda pw: pdf_password.unlock_pdf(src, pw, dst), ask_password, known)
        yield dst
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _convert_images(src: Path, source: Path, target: str, folder: Path, progress, opts: dict, pages) -> Path:
    """Slika -> PDF ili PDF -> slike. Za PDF -> slike vraća prvu sliku (ostale su pored nje).
    source je PDF koji se čita (npr. otključana kopija), a src original."""
    import images

    if target == IMAGES:
        wanted = None
        if pages and str(pages).strip():
            import page_range

            wanted = [i + 1 for i in page_range.parse_range(pages, page_range.pdf_page_count(source))]
        made = images.pdf_to_images(source, folder, fmt=opts.get("fmt", images.FMT_PNG),
                                    dpi=int(opts.get("dpi", 150)), pages=wanted, progress=progress)
        return made[0]
    return images.images_to_pdf([src], images.merged_pdf_path([src], folder), progress=progress,
                                **_pdf_opts(opts))[0]


def merge_images(files, out_dir: str | Path | None = None, progress=None, image_opts: dict | None = None) -> Path:
    """Više slika u jedan PDF (opcija „Spoji u jedan PDF“)."""
    import images

    files = [Path(f).resolve() for f in files]
    folder = Path(out_dir).resolve() if out_dir else files[0].parent
    folder.mkdir(parents=True, exist_ok=True)
    return images.images_to_pdf(files, images.merged_pdf_path(files, folder), progress=progress,
                                **_pdf_opts(image_opts or {}))[0]


def _pdf_opts(opts: dict) -> dict:
    return {k: opts[k] for k in ("page", "orientation", "margin_mm") if k in opts}


def _long(path: Path) -> str:
    """Putanja koju Windows prihvata i preko 260 znakova."""
    s = str(path)
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


def _via_temp_copy(session: OfficeSession, fn, src: Path, dst: Path):
    """Office radi na kopiji sa kratkim, jedinstvenim imenom u %TEMP%.

    Tako ne smetaju predugačke putanje, fajl koji je korisnik već otvorio, ni
    Office-ova lista „ovaj fajl je prošli put izazvao grešku“."""
    import shutil
    import tempfile
    import uuid

    work = Path(tempfile.mkdtemp(prefix="konv_"))
    try:
        tmp_src = work / f"{uuid.uuid4().hex[:8]}{src.suffix.lower()}"
        tmp_dst = work / f"out{dst.suffix}"
        shutil.copyfile(_long(src), tmp_src)
        fn(session, tmp_src, tmp_dst)
        shutil.move(str(tmp_dst), _long(dst))
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _cleanup(path: Path):
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


if __name__ == "__main__":
    # Upotreba iz komandne linije: py converter.py <cilj: docx|pptx|xlsx|pdf> fajl1 [fajl2 ...]
    if len(sys.argv) < 3:
        print(__doc__)
        print(t("Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]"))
        sys.exit(1)
    goal = sys.argv[1].lower()
    with OfficeSession() as s:
        for f in sys.argv[2:]:
            goal_for = target_for(f, goal) if goal != PDF else PDF
            try:
                print("OK  ", convert(s, f, goal_for))
            except ConversionError as err:
                print(t("GREŠKA"), f, "-", err)
