"""Mašina za konverziju: PDF <-> Word / PowerPoint / Excel.

Office -> PDF i PDF -> Word idu preko instaliranog Microsoft Office-a (COM),
pa je rezultat isti kao kad radiš "Save as" ručno. PDF -> PowerPoint i
PDF -> Excel rade se u Pythonu (pypdfium2, python-pptx, pdfplumber, openpyxl).
"""

from __future__ import annotations

import io
import os
import re
import sys
from pathlib import Path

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
    return None


def target_for(path: str | Path, pdf_target: str) -> str | None:
    """PDF ide u izabrani format, a sve Office datoteke idu u PDF."""
    kind = kind_of(path)
    if kind is None:
        return None
    return pdf_target if kind == PDF else PDF


def explain_dialog(app: str, title: str) -> str:
    if "licen" in title.lower():
        return (f"{app} traži da prihvatiš licencni ugovor za Microsoft 365. Otvori {app} "
                f"jednom ručno, klikni „Accept“ i pokušaj ponovo.")
    if "sign in" in title.lower() or "prijav" in title.lower() or "activ" in title.lower():
        return f"{app} traži prijavu ili aktivaciju. Otvori {app} ručno, završi to i pokušaj ponovo."
    return (f"{app} je otvorio prozor „{title}“ i čeka odgovor. Otvori ovaj fajl ručno u "
            f"{app}-u da vidiš o čemu se radi.")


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
                raise ConversionError(f"Ne mogu da pokrenem {name}: {_com_message(e)}") from e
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

def word_to_pdf(session: OfficeSession, src: Path, dst: Path):
    word = session.app("Word")
    doc = retry(lambda: word.Documents.Open(
        str(src), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False,
        PasswordDocument="", Visible=False,
    ))
    try:
        # 17 = wdExportFormatPDF, 0 = optimizacija za štampu, 1 = obeleživači iz naslova
        retry(lambda: doc.ExportAsFixedFormat(
            OutputFileName=str(dst), ExportFormat=17, OpenAfterExport=False,
            OptimizeFor=0, CreateBookmarks=1, DocStructureTags=True,
        ))
    finally:
        retry(lambda: doc.Close(SaveChanges=0))


def ppt_to_pdf(session: OfficeSession, src: Path, dst: Path):
    ppt = session.app("PowerPoint")
    pres = retry(lambda: ppt.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False))
    try:
        retry(lambda: pres.SaveAs(str(dst), 32))  # 32 = ppSaveAsPDF
    finally:
        retry(lambda: pres.Close())


def excel_to_pdf(session: OfficeSession, src: Path, dst: Path):
    excel = session.app("Excel")
    wb = retry(lambda: excel.Workbooks.Open(str(src), UpdateLinks=0, ReadOnly=True, Password="", AddToMru=False))
    export = lambda: retry(lambda: wb.ExportAsFixedFormat(0, str(dst)))  # 0 = xlTypePDF, svi listovi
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
            raise ConversionError("Excel ne može da pristupi štampaču, a bez njega ne pravi PDF. "
                                  "Uključi podrazumevani štampač ili izaberi drugi pa pokušaj ponovo.") from e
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

    pdf = _open_pdf(pdfium, src)
    try:
        n = len(pdf)
        if n == 0:
            raise ConversionError("PDF nema nijednu stranu.")
        first_w, first_h = pdf[0].get_size()

        prs = Presentation()
        slide_w = Inches(13.333)
        slide_h = int(slide_w * first_h / first_w)
        slide_h = max(Inches(1), min(slide_h, Inches(56)))
        prs.slide_width, prs.slide_height = slide_w, Emu(slide_h)
        blank = prs.slide_layouts[6]

        for i in range(n):
            page = pdf[i]
            pw, ph = page.get_size()
            image = page.render(scale=dpi / 72).to_pil()
            buf = io.BytesIO()
            image.save(buf, format="PNG", optimize=True)
            buf.seek(0)

            # Uklopi stranu u slajd uz očuvane proporcije
            ratio = min(slide_w / pw, slide_h / ph)
            w, h = int(pw * ratio), int(ph * ratio)
            left, top = (slide_w - w) // 2, (slide_h - h) // 2
            slide = prs.slides.add_slide(blank)
            slide.shapes.add_picture(buf, left, top, w, h)

            text = page.get_textpage().get_text_range().strip()
            if text:
                slide.notes_slide.notes_text_frame.text = text.replace("\r\n", "\n")
            page.close()
            if progress:
                progress(i + 1, n)
        prs.save(str(dst))
    finally:
        pdf.close()


def _open_pdf(pdfium, src: Path):
    try:
        return pdfium.PdfDocument(str(src))
    except pdfium.PdfiumError as e:
        if "password" in str(e).lower():
            raise ConversionError("PDF je zaštićen lozinkom.") from e
        raise ConversionError(f"Ne mogu da otvorim PDF: {e}") from e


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


def pdf_to_excel(src: Path, dst: Path, progress=None):
    """Tabele iz PDF-a idu u posebne listove. Ako tabela nema, tekst strane se
    raspoređuje u kolone po razmacima."""
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    try:
        pdf = pdfplumber.open(str(src))
    except Exception as e:
        msg = str(e)
        if "password" in msg.lower() or "encrypt" in msg.lower():
            raise ConversionError("PDF je zaštićen lozinkom.") from e
        raise ConversionError(f"Ne mogu da otvorim PDF: {msg}") from e

    tables: list[tuple[int, list[list[str]]]] = []
    page_texts: list[tuple[int, list[str]]] = []
    with pdf:
        n = len(pdf.pages)
        for i, page in enumerate(pdf.pages, start=1):
            had_table = False
            for t in page.extract_tables():
                rows = [[(c or "").strip() for c in row] for row in t]
                rows = [r for r in rows if any(r)]
                if rows:
                    tables.append((i, rows))
                    had_table = True
            if not had_table:
                text = page.extract_text(layout=True) or ""
                page_texts.append((i, [ln.rstrip() for ln in text.splitlines() if ln.strip()]))
            if progress:
                progress(i, n)

    wb = Workbook()
    wb.remove(wb.active)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="2F5597")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if tables:
        all_cells = [c for _, rows in tables for r in rows for c in r]
        decimal = _detect_decimal(all_cells)
        per_page: dict[int, int] = {}
        for page_no, rows in tables:
            per_page[page_no] = per_page.get(page_no, 0) + 1
            ws = wb.create_sheet(f"Strana {page_no} - T{per_page[page_no]}"[:31])
            for r_idx, row in enumerate(rows, start=1):
                for c_idx, val in enumerate(row, start=1):
                    num = _to_number(val, decimal) if r_idx > 1 else None
                    cell = ws.cell(row=r_idx, column=c_idx, value=num if num is not None else val)
                    cell.border = border
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    if r_idx == 1:
                        cell.font, cell.fill = header_font, header_fill
            ws.freeze_panes = "A2"
            _autofit(ws, get_column_letter)

    # Strane bez nacrtanih tabela: tekst se deli u kolone tamo gde ima 2+ razmaka
    any_text = False
    for page_no, lines in page_texts:
        if not lines:
            continue
        ws = wb.create_sheet(f"Strana {page_no}" + (" - tekst" if tables else ""))
        rows = [re.split(r"\s{2,}", ln.strip()) for ln in lines]
        decimal = _detect_decimal([c for r in rows for c in r])
        for r_idx, row in enumerate(rows, start=1):
            for c_idx, val in enumerate(row, start=1):
                num = _to_number(val, decimal)
                ws.cell(row=r_idx, column=c_idx, value=num if num is not None else val)
        _autofit(ws, get_column_letter)
        any_text = True

    if not tables and not any_text:
        raise ConversionError(
            "PDF ne sadrži tekst (verovatno je skeniran kao slika), pa nema šta da se prebaci u Excel."
        )
    wb.save(str(dst))


def _autofit(ws, get_column_letter):
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                longest = max(len(part) for part in str(cell.value).split("\n"))
                widths[cell.column] = max(widths.get(cell.column, 0), longest)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(max(8, w + 2), 60)


# ---------------------------------------------------------------- javni ulaz

PPT_EDITABLE, PPT_IMAGES = "editable", "images"


def convert(session: OfficeSession, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE) -> Path:
    src = Path(src).resolve()
    if not src.exists():
        raise ConversionError("Fajl ne postoji.")
    kind = kind_of(src)
    if kind is None:
        raise ConversionError(f"Format {src.suffix} nije podržan.")
    if kind == target or (kind != PDF and target != PDF):
        raise ConversionError(f"Konverzija {TARGET_LABELS[kind]} → {TARGET_LABELS[target]} nije podržana.")

    folder = Path(out_dir).resolve() if out_dir else src.parent
    folder.mkdir(parents=True, exist_ok=True)
    dst = unique_path(folder / f"{src.stem}.{target}")

    try:
        if target == PDF:
            fn = {WORD: word_to_pdf, PPT: ppt_to_pdf, EXCEL: excel_to_pdf}[kind]
            _via_temp_copy(session, fn, src, dst)
        elif target == WORD:
            _via_temp_copy(session, pdf_to_word, src, dst)
        elif target == PPT and ppt_mode == PPT_IMAGES:
            pdf_to_ppt(src, dst, progress=progress)
        elif target == PPT:
            import pdf_pptx

            pdf_pptx.convert(src, dst, progress=progress)
        elif target == EXCEL:
            pdf_to_excel(src, dst, progress=progress)
    except ConversionError:
        _cleanup(dst)
        raise
    except Exception as e:
        _cleanup(dst)
        raise ConversionError(_com_message(e)) from e

    if not dst.exists() or dst.stat().st_size == 0:
        raise ConversionError("Konverzija nije napravila izlazni fajl.")
    return dst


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
        print("Upotreba: py converter.py docx|pptx|xlsx|pdf fajl1 [fajl2 ...]")
        sys.exit(1)
    goal = sys.argv[1].lower()
    with OfficeSession() as s:
        for f in sys.argv[2:]:
            t = target_for(f, goal) if goal != PDF else PDF
            try:
                print("OK  ", convert(s, f, t))
            except ConversionError as err:
                print("GREŠKA", f, "-", err)
