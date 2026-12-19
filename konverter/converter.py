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
import tempfile
import shutil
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


class WordPdfHang(ConversionError):
    """Word je stao dok otvara PDF (bez dijaloga, bez rada procesora); viđeno u Office
    16.0.20625.20232. Konverzija tada ide bez Worda (pdf_docx)."""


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


CHOICES = (WORD, PPT, EXCEL, PDF, IMAGES)   # izbor „Konvertuj u:“


def same_kind(kind: str | None, target: str) -> bool:
    """Fajl je već u tom formatu (Word u Word, slika u slike)."""
    return target == kind or (kind == IMAGE and target == IMAGES)


def is_supported(kind: str | None, target: str) -> bool:
    """Svaki podržan fajl ide u svaki drugi format: PDF direktno, a Word/PowerPoint/Excel/slike u
    nešto drugo osim PDF-a preko PDF-a (npr. Word -> PDF -> PowerPoint). Isti format se preskače."""
    if kind is None or target not in (WORD, PPT, EXCEL, PDF, IMAGES):
        return False
    if kind == PDF:
        return target != PDF
    return not same_kind(kind, target)


def target_for_choice(path: str | Path, choice: str) -> str | None:
    """Cilj za fajl iz izbora „Konvertuj u:“; None kad je fajl već u tom formatu ili nije podržan."""
    kind = kind_of(path)
    return choice if is_supported(kind, choice) else None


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


def _cpu_seconds(pids) -> float | None:
    """Ukupno procesorsko vreme (kernel + user) procesa u sekundama; None ako nijedan ne postoji."""
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.windll.kernel32
    total, seen = 0.0, False
    for pid in pids:
        h = k32.OpenProcess(0x1000, False, pid)          # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            continue
        try:
            t = [wintypes.FILETIME() for _ in range(4)]
            if k32.GetProcessTimes(h, *[ctypes.byref(x) for x in t]):
                for ft in t[2:]:
                    total += ((ft.dwHighDateTime << 32) | ft.dwLowDateTime) / 1e7
                seen = True
        finally:
            k32.CloseHandle(h)
    return total if seen else None


WORD_IDLE_S = 30.0       # Word koji otvara PDF a ovoliko dugo skoro ne radi = zaglavljen
WORD_IDLE_CPU = 1.0      # „skoro ne radi“: manje od ovoliko sekundi procesora u tom periodu


def _kill(pid: int):
    import ctypes

    handle = ctypes.windll.kernel32.OpenProcess(0x0001, False, pid)  # PROCESS_TERMINATE
    if handle:
        ctypes.windll.kernel32.TerminateProcess(handle, 1)
        ctypes.windll.kernel32.CloseHandle(handle)


def _proc_created(pid: int) -> int | None:
    """Vreme nastanka procesa (FILETIME) ili None ako proces ne postoji. Isti PID sa
    drugim vremenom je drugi proces (Windows ponovo koristi brojeve)."""
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.windll.kernel32
    handle = k32.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return None
    try:
        code = wintypes.DWORD()
        if k32.GetExitCodeProcess(handle, ctypes.byref(code)) and code.value != 259:  # 259 = STILL_ACTIVE
            return None
        times = [wintypes.FILETIME() for _ in range(4)]
        if not k32.GetProcessTimes(handle, *(ctypes.byref(x) for x in times)):
            return None
        return (times[0].dwHighDateTime << 32) | times[0].dwLowDateTime
    finally:
        k32.CloseHandle(handle)


# ---------------------------------------------------------------- stanje za oporavak posle pada
# Šta je ovaj proces promenio van sebe (vrednost u registru, skrivene Office instance,
# privremene kopije). Upisuje se u fajl, pa sledeće pokretanje može da počisti posle
# pada ili nasilnog gašenja (recover_after_crash).

_STATE_LOCK = threading.RLock()


def _state_file() -> Path:
    return Path(os.environ.get("APPDATA") or Path.home()) / "Konverter" / "office_sesija.json"


def _state_edit(fn):
    """fn(zapis ovog procesa: dict) menja zapis; prazan zapis se briše."""
    import json

    with _STATE_LOCK:
        path = _state_file()
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                data = {}
        except (OSError, ValueError):
            data = {}
        me = str(os.getpid())
        entry = data.get(me) if isinstance(data.get(me), dict) else {}
        entry.setdefault("created", _proc_created(os.getpid()))
        fn(entry)
        if any(entry.get(k) for k in ("office", "temp")) or "pdf_warning" in entry:
            data[me] = entry
        else:
            data.pop(me, None)
        try:
            if data:
                path.parent.mkdir(parents=True, exist_ok=True)
                tmp = path.with_suffix(".tmp")
                tmp.write_text(json.dumps(data), encoding="utf-8")
                os.replace(tmp, path)
            elif path.exists():
                path.unlink()
        except OSError:
            log.info("Ne mogu da upišem %s", path, exc_info=True)


def recover_after_crash() -> int:
    """Pri pokretanju aplikacije: posle procesa koji više ne radi vrati vrednost
    DisableConvertPdfWarning, ugasi skrivene Office instance koje je on pokrenuo i obriši
    njegove privremene kopije. Vraća broj počišćenih zapisa."""
    import json
    import shutil

    with _STATE_LOCK:
        path = _state_file()
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            data = None
        if not isinstance(data, dict):
            _cleanup_old_temp()
            return 0
        dead = {}
        for pid, entry in list(data.items()):
            if not isinstance(entry, dict):
                data.pop(pid)
                continue
            created = _proc_created(int(pid)) if pid.isdigit() else None
            if created is None or (entry.get("created") and created != entry.get("created")):
                dead[pid] = data.pop(pid)
        alive_warning = any("pdf_warning" in e for e in data.values())
        for pid, entry in dead.items():
            for opid, ocreated in entry.get("office") or []:
                if ocreated and _proc_created(opid) == ocreated:
                    log.info("Gasim zaostalu skrivenu Office instancu %s (proces %s se ugasio)", opid, pid)
                    _kill(opid)
            for folder in entry.get("temp") or []:
                shutil.rmtree(_long(Path(folder)), ignore_errors=True)
            if "pdf_warning" in entry and not alive_warning:
                _write_pdf_warning(entry["pdf_warning"])
        try:
            if data:
                path.write_text(json.dumps(data), encoding="utf-8")
            elif path.exists():
                path.unlink()
        except OSError:
            pass
    _cleanup_old_temp()
    return len(dead)


def _cleanup_old_temp(max_age: float = 24 * 3600):
    """Privremene fascikle konvertera starije od dana (ostale posle pada)."""
    import glob
    import shutil
    import tempfile
    import time

    now = time.time()
    for prefix in ("konv_", "kf_str_", "konv_pw_"):
        for folder in glob.glob(os.path.join(tempfile.gettempdir(), prefix + "*")):
            try:
                if now - os.path.getmtime(folder) > max_age:
                    shutil.rmtree(folder, ignore_errors=True)
            except OSError:
                pass


def _rmtree(folder: Path, wait: float = 5.0):
    """Briše privremenu fasciklu; posle Otkaži Office još kratko drži fajl (TerminateProcess
    je asinhron), pa se pokušava ponovo. Ako ne uspe, fascikla ostaje zapisana za
    sledeće pokretanje."""
    import shutil
    import time

    deadline = time.monotonic() + wait
    while True:
        shutil.rmtree(folder, ignore_errors=True)
        if not os.path.exists(folder):
            return
        if time.monotonic() >= deadline:
            break
        time.sleep(0.25)
    _state_edit(lambda e: e.setdefault("temp", []).append(str(folder)))


# Word pri otvaranju PDF-a pita „Word će sada konvertovati PDF…“. Taj prozor se ne vidi
# u skrivenoj instanci i blokira je, pa ga gasimo dok traje bar jedna sesija u procesu.
# Brojač: prva sesija pamti zatečenu vrednost, poslednja je vraća (pregled i serija
# mogu da rade istovremeno).
_pdf_warning_users = 0
_pdf_warning_prev: object = None


def _read_pdf_warning():
    import winreg

    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _WORD_OPTIONS_KEY)
    except OSError:
        return None
    try:
        return winreg.QueryValueEx(key, "DisableConvertPdfWarning")[0]
    except OSError:
        return None
    finally:
        winreg.CloseKey(key)


def _write_pdf_warning(value):
    """value None = vrednost ne postoji."""
    import winreg

    try:
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, _WORD_OPTIONS_KEY)
        try:
            if value is None:
                try:
                    winreg.DeleteValue(key, "DisableConvertPdfWarning")
                except FileNotFoundError:
                    pass
            else:
                winreg.SetValueEx(key, "DisableConvertPdfWarning", 0, winreg.REG_DWORD, int(value))
        finally:
            winreg.CloseKey(key)
    except OSError:
        pass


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
        self._pdf_warning_held = False
        self.word_pdf_hung = False         # Word se jednom zaglavio na PDF-u: ostali fajlovi idu bez njega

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
        self._forget_pids()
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

    @contextmanager
    def word_pdf_watch(self, idle_s: float = WORD_IDLE_S, step: float = 2.0):
        """Nadzor dok Word otvara PDF: ako skoro ne koristi procesor idle_s sekundi, gasi tu
        skrivenu instancu (blokirani COM poziv tada pukne) i postavlja word_pdf_hung."""
        import collections
        import time

        pids = set(self._pids.get("Word") or ())
        done = threading.Event()

        def watch():
            samples = collections.deque()
            while not done.wait(step):
                cpu = _cpu_seconds(pids)
                if cpu is None:
                    return
                now = time.monotonic()
                samples.append((now, cpu))
                while samples and now - samples[0][0] > idle_s:
                    samples.popleft()
                first = samples[0]
                if now - first[0] >= idle_s - step and cpu - first[1] < WORD_IDLE_CPU:
                    log.warning("Word ne odgovara %.0f s dok otvara PDF (procesor %.2f s); gasim ga",
                                now - first[0], cpu - first[1])
                    self.word_pdf_hung = True
                    for pid in pids:
                        _kill(pid)
                    return

        thread = None
        if pids:                                            # bez poznatog procesa nema nadzora
            thread = threading.Thread(target=watch, daemon=True, name="word-pdf-nadzor")
            thread.start()
        try:
            yield
        except Exception as e:
            if self.word_pdf_hung:
                raise WordPdfHang(t("Word ne odgovara dok otvara PDF.")) from e
            raise
        finally:
            done.set()
            if thread:
                thread.join(5)
            if self.word_pdf_hung:
                self.forget("Word")

    def forget(self, name: str):
        """Zaboravi ugašenu instancu; sledeći app(name) pokreće novu."""
        self._apps.pop(name, None)
        pids = self._pids.pop(name, set())
        if pids:
            _state_edit(lambda e: e.__setitem__("office", [r for r in e.get("office", []) if r[0] not in pids]))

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
                    self._remember_pids(self._pids[name])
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

    def _remember_pids(self, pids):
        rows = [[pid, _proc_created(pid)] for pid in pids]
        _state_edit(lambda e: e.setdefault("office", []).extend(r for r in rows if r[1]))

    def _forget_pids(self):
        mine = {pid for pids in self._pids.values() for pid in pids}
        if mine:
            _state_edit(lambda e: e.__setitem__("office", [r for r in e.get("office", []) if r[0] not in mine]))

    def _suppress_pdf_warning(self):
        global _pdf_warning_users, _pdf_warning_prev
        if self._pdf_warning_held:
            return
        with _STATE_LOCK:
            if _pdf_warning_users == 0:
                _pdf_warning_prev = _read_pdf_warning()
                _state_edit(lambda e: e.__setitem__("pdf_warning", _pdf_warning_prev))
                _write_pdf_warning(1)
            _pdf_warning_users += 1
            self._pdf_warning_held = True

    def _restore_pdf_warning(self):
        global _pdf_warning_users
        if not self._pdf_warning_held:
            return
        with _STATE_LOCK:
            self._pdf_warning_held = False
            _pdf_warning_users -= 1
            if _pdf_warning_users == 0:
                _write_pdf_warning(_pdf_warning_prev)
                _state_edit(lambda e: e.pop("pdf_warning", None))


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
    if Path(src).suffix.lower() == ".csv":
        wb = _open_csv(excel, Path(src))
    else:
        wb = pdf_password.open_excel(excel, src, password)
    quality = oo.apply_pdf_options("Excel", opts or oo.OutputOptions())["Quality"]
    # 0 = xlTypePDF, svi listovi; Quality je 3. pozicioni argument
    export = lambda: retry(lambda: wb.ExportAsFixedFormat(0, str(dst), quality))
    try:
        _with_pdf_printer(excel, export)
    finally:
        retry(lambda: wb.Close(SaveChanges=False))


def csv_format(data: bytes) -> dict:
    """Kodna strana, razdvajač i decimalni znak CSV-a: {"origin", "sep", "decimal"}.
    Excel bez ovoga čita CSV kao ANSI sa zarezom (Workbooks.Open ne zna za UTF-8 bez
    BOM-a, a „;“ koji pravi Excel sa srpskim podešavanjima ostaje u jednoj koloni)."""
    import csv
    import ctypes

    if data.startswith(b"\xef\xbb\xbf"):
        origin, text = 65001, data[3:].decode("utf-8", "replace")
    else:
        try:
            origin, text = 65001, data.decode("utf-8")
        except UnicodeDecodeError:
            try:
                origin = int(ctypes.windll.kernel32.GetACP())
            except Exception:
                origin = 1250
            text = data.decode(f"cp{origin}", "replace")
    sample = "\n".join(text.splitlines()[:50])
    try:
        sep = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        counts = {c: sample.count(c) for c in ",;\t|"}
        sep = max(counts, key=counts.get) if any(counts.values()) else ","
    # Decimalni zarez samo kad zarez nije razdvajač i brojevi ga koriste („1,5“)
    decimal = "," if sep != "," and re.search(r"(^|[^\d,.])\d+,\d+($|[^\d,])", sample, re.M) else "."
    return {"origin": origin, "sep": sep, "decimal": decimal}


def _open_csv(excel, src: Path):
    """CSV preko OpenText sa prepoznatom kodnom stranom i razdvajačem. Excel za fajl sa
    nastavkom .csv zanemaruje te argumente, pa se otvara kopija sa nastavkom .txt."""
    import shutil

    import pythoncom

    fmt = csv_format(Path(_long(src)).read_bytes())
    txt = src.with_name(src.stem + "_csv.txt")
    shutil.copyfile(_long(src), _long(txt))
    sep = fmt["sep"]
    other = sep not in ",;\t"
    E = pythoncom.Empty
    # Filename, Origin, StartRow, DataType(1 = razdvojeno), TextQualifier(1 = "), ConsecutiveDelimiter,
    # Tab, Semicolon, Comma, Space, Other, OtherChar, FieldInfo, TextVisualLayout,
    # DecimalSeparator, ThousandsSeparator
    retry(lambda: excel.Workbooks.OpenText(
        str(txt), fmt["origin"], 1, 1, 1, False, sep == "\t", sep == ";", sep == ",", False,
        other, sep if other else E, E, E, fmt["decimal"], "." if fmt["decimal"] == "," else ","))
    return excel.ActiveWorkbook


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

WORD_MAX_PAGE_PT = 22 * 72 - 4     # Word ne otvara PDF sa stranom većom od 22 inča


def _fit_for_word(src: Path) -> Path:
    """Strane veće od onih koje Word prima (npr. Keynote 1920×1080 pt) srazmerno se
    smanjuju u kopiji pored izvora; manje strane ostaju iste. Vraća putanju za Word."""
    import pymupdf

    with pymupdf.open(str(src)) as doc:
        big = max((max(p.rect.width, p.rect.height) for p in doc), default=0)
        if big <= WORD_MAX_PAGE_PT:
            return src
        out = pymupdf.open()
        for p in doc:
            f = min(1.0, WORD_MAX_PAGE_PT / max(p.rect.width, p.rect.height))
            page = out.new_page(width=p.rect.width * f, height=p.rect.height * f)
            page.show_pdf_page(page.rect, doc, p.number)
        fitted = src.with_name(src.stem + "_w.pdf")
        out.save(str(fitted), garbage=3, deflate=True)
        out.close()
    log.info("PDF -> Word: strane do %.0f pt smanjene na najviše %.0f pt (granica Worda)", big, WORD_MAX_PAGE_PT)
    return fitted


def pdf_to_word(session: OfficeSession, src: Path, dst: Path):
    src = _fit_for_word(src)
    word = session.app("Word")

    def open_pdf():
        if session.word_pdf_hung:                       # ugašen: ne ponavljaj poziv mrtvoj instanci
            raise WordPdfHang(t("Word ne odgovara dok otvara PDF."))
        return word.Documents.Open(str(src), ConfirmConversions=False, ReadOnly=True,
                                   AddToRecentFiles=False, Format=0, Visible=False)

    with session.word_pdf_watch():
        doc = retry(open_pdf)
    try:
        retry(lambda: doc.SaveAs2(str(dst), FileFormat=16))  # 16 = wdFormatDocumentDefault (.docx)
    finally:
        retry(lambda: doc.Close(SaveChanges=0))


def _pdf_to_word_mode(session, pdf: Path, out: Path, mode: str, fonts: bool, refine: bool, progress=None):
    """PDF -> Word po izabranom režimu (vidi WORD_MODES)."""
    if mode == WORD_AUTO:
        try:
            import pdf_docx

            mode = WORD_EXACT if pdf_docx.looks_like_slides(pdf) else WORD_FLOW
        except Exception:
            mode = WORD_FLOW
    if mode == WORD_FLOW and _scan_word(pdf, out, progress):
        return
    if mode == WORD_FLOW and session is not None and session.word_pdf_hung:
        mode = WORD_EXACT                     # Word se već zaglavio u ovoj seriji: ne čekaj ponovo
    if mode == WORD_EXACT:
        _pdf_docx_word(session, pdf, out, fonts, refine, progress)
        return
    try:
        _via_temp_copy(session, pdf_to_word, pdf, out)
    except WordPdfHang:
        log.warning("PDF -> Word bez Worda (pdf_docx), jer se Word zaglavio: %s", pdf.name)
        _pdf_docx_word(session, pdf, out, fonts, refine, progress)
        return
    if fonts:
        try:
            import word_fonts

            word_fonts.apply(_long(out), pdf)
        except Exception:
            log.exception("Vraćanje originalnih fontova u Word dokument nije uspelo")


def _pdf_docx_word(session, pdf: Path, out: Path, fonts: bool, refine: bool, progress=None):
    """PDF -> Word sopstvenim konverterom (Word samo proverava izgled, ako je dostupan)."""
    import pdf_docx

    export = None
    if refine and session is not None:
        export = lambda a, b: word_to_pdf(session, Path(a), Path(b))  # noqa: E731
    work = Path(tempfile.mkdtemp(prefix="konv_"))
    try:
        tmp = work / "out.docx"           # kratka putanja; Word izvozi iz nje
        pdf_docx.convert(pdf, tmp, progress=progress, embed_fonts=fonts, export_pdf=export)
        shutil.move(str(tmp), _long(out))
    finally:
        _rmtree(work)


def _scan_word(pdf: Path, out: Path, progress=None) -> bool:
    """Skeniran PDF (sve strane prošle OCR sa strukturom): Word se gradi iz strukture —
    pasusi, prave tabele i jednačine — umesto Word-ovog uvoza PDF-a (koji od skena pravi
    okvire i sličice). Mešovit PDF ili greška: False, pa ide uobičajen put."""
    try:
        import ocr

        pages = ocr.structure_for(pdf)
        if not pages:
            return False
        import pymupdf

        with pymupdf.open(_long(pdf)) as d:
            if len(pages) != d.page_count:
                return False
        import scan_docx

        scan_docx.build(_long(pdf), pages, _long(out), progress=progress)
        log.info("Word iz strukture skena: %d strana", len(pages))
        return True
    except Exception:
        log.exception("Word iz strukture skena nije uspeo; koristi se Word")
        return False


# ---------------------------------------------------------------- PDF -> PowerPoint

def pdf_to_ppt(src: Path, dst: Path, dpi: int = 200, progress=None):
    """Svaka strana postaje slajd (verna slika strane), a tekst strane ide u beleške.
    Strane crta pdfium; oštećen PDF koji pdfium ne ume da učita (npr. prekinut prenos)
    crta PyMuPDF, koji ga popravi kao i za ostale ciljeve."""
    try:
        _slides(src, dst, dpi, progress, _pdfium_pages)
    except _Broken:
        log.info("pdfium ne može da učita %s; strane crta PyMuPDF", src)
        _slides(src, dst, dpi, progress, _mupdf_pages)


class _Broken(Exception):
    pass


def _slides(src: Path, dst: Path, dpi: int, progress, pages):
    from pptx import Presentation
    from pptx.util import Emu, Inches

    with pages(src, dpi) as (n, it):
        if n == 0:
            raise ConversionError(t("PDF nema nijednu stranu."))
        prs = Presentation()
        slide_w = Inches(13.333)
        blank = prs.slide_layouts[6]
        for i, (pw, ph, image, text) in enumerate(it):
            if i == 0:
                slide_h = max(Inches(1), min(int(slide_w * ph / pw), Inches(56)))
                prs.slide_width, prs.slide_height = slide_w, Emu(slide_h)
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


@contextmanager
def _pdfium_pages(src: Path, dpi: int):
    import pypdfium2 as pdfium

    with PDFIUM_LOCK:
        pdf = _open_pdf(pdfium, src)

    def gen():
        for i in range(len(pdf)):
            with PDFIUM_LOCK:
                try:
                    page = pdf[i]
                except pdfium.PdfiumError as e:
                    raise _Broken from e
                pw, ph = page.get_size()
                image = page.render(scale=dpi / 72).to_pil()
                text = page.get_textpage().get_text_range().strip()
                page.close()
            yield pw, ph, image, text

    try:
        yield len(pdf), gen()
    finally:
        with PDFIUM_LOCK:
            pdf.close()


@contextmanager
def _mupdf_pages(src: Path, dpi: int):
    import pymupdf
    from PIL import Image

    try:
        doc = pymupdf.open(stream=Path(_long(src)).read_bytes(), filetype="pdf")
    except Exception as e:
        raise ConversionError(t("PDF je oštećen ili nije pravi PDF.")) from e

    def gen():
        for page in doc:
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            yield (page.rect.width, page.rect.height, Image.frombytes("RGB", (pix.width, pix.height), pix.samples),
                   page.get_text().strip())

    try:
        yield doc.page_count, gen()
    finally:
        doc.close()


def _open_pdf(pdfium, src: Path):
    try:
        return pdfium.PdfDocument(str(src))
    except pdfium.PdfiumError as e:
        if "password" in str(e).lower():
            raise ConversionError(t("PDF je zaštićen lozinkom.")) from e
        raise _Broken from e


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


_SPACED = re.compile(r"\d[ \u00a0]+\d")
_SPACED_THOUS = re.compile(r"^[-+]?\d{1,3}([ \u00a0]\d{3})+([.,]\d+)?$")
MAX_PLAIN_DIGITS = 11   # duži niz cifara je šifra (JMBG, račun, telefon), ne iznos


def _to_number(value: str, decimal: str):
    raw = value.strip()
    if _SPACED.search(raw) and not _SPACED_THOUS.match(raw):
        return None  # „+381 64 111“, „12 34 56“: razmak je razdvajač hiljada samo uz grupe od 3 cifre
    s = raw.replace("\u00a0", "").replace(" ", "")
    if not s or len(s) > 20:
        return None
    bare = s.lstrip("+-")
    if bare.startswith("0") and len(bare) > 1 and bare[1].isdigit():
        return None  # vodeće nule (šifre, telefoni) ostaju tekst
    if sum(c.isdigit() for c in s) > 15:
        return None  # Excel čuva samo 15 značajnih cifara
    if _NUM_PLAIN.match(s):
        return int(s) if len(bare) <= MAX_PLAIN_DIGITS else None
    if decimal == ",":
        if _NUM_COMMA_DEC.match(s) or _NUM_DOT_THOUS.match(s):
            return float(s.replace(".", "").replace(",", "."))
    else:
        if _NUM_DOT_DEC.match(s) or _NUM_COMMA_THOUS.match(s):
            return float(s.replace(",", ""))
    return None


def pdf_to_excel(src: Path, dst: Path, progress=None, selected: list[int] | None = None, one_sheet: bool = False,
                 page_numbers: list[int] | None = None):
    """Tabele (sa linijama i bez njih) u listove; vidi pdf_excel.py. page_numbers: pravi
    brojevi strana originala kad je src kopija samo sa izabranim stranama."""
    import pdf_excel

    pdf_excel.export(src, dst, selected=selected, one_sheet=one_sheet, progress=progress, page_numbers=page_numbers)


# ---------------------------------------------------------------- javni ulaz

PPT_EDITABLE, PPT_IMAGES = "editable", "images"
PPT_EXACT = "exact"     # „Verni izgled“: strana bez teksta kao slika, tekst izmenjiv iznad nje
PPT_MODES = (PPT_EDITABLE, PPT_EXACT, PPT_IMAGES)
# PDF -> Word: „Tok teksta“ (Word Reflow + originalni fontovi) ili „Verni izgled“ (pdf_docx);
# „auto“ bira verni izgled za PDF-ove iz PowerPoint-a/Keynote-a (vodoravne strane, krupan tekst)
WORD_AUTO, WORD_FLOW, WORD_EXACT = "auto", "flow", "exact"
WORD_MODES = (WORD_AUTO, WORD_FLOW, WORD_EXACT)
SLIDE_SIZE_AUTO = "auto"
LONG_PATH = 240          # od ove dužine putanje Python biblioteke i Office traže kratku kopiju

_OOXML = {".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".pptm", ".odt", ".ods", ".odp"}
_APP_OF = {WORD: "Word", PPT: "PowerPoint", EXCEL: "Excel"}
_BROKEN = re.compile(r"corrupt|trouble opening|cannot open|can't open|failed to open|empty file|format error|"
                     r"file format|not a valid|no objects found|broken|damaged|cannot read|unable to read", re.I)
_TEMP_BITS = re.compile(r"\s*\(?[A-Za-z]:\\[^()\n]*?\\(konv|kf_str|konv_pw)_[^\\()\n]*\\[^()\n]*\)?|"
                        r"'?\b[0-9a-f]{8}\.(pdf|docx?|xlsx?|pptx?|csv|txt)\b'?|~kf[0-9a-f]{8}\.\w+", re.I)


def _abspath(p) -> Path:
    """Apsolutna putanja bez resolve(): resolve() ne radi sa putanjama preko 260 znakova."""
    s = str(p)
    if s.startswith("\\\\?\\"):
        s = s[4:]
    return Path(os.path.abspath(s))


def _os_message(e: OSError, path: Path | None = None, folder: Path | None = None) -> str:
    """Razumljiva poruka umesto „[WinError 5] Access is denied: '…'“."""
    win = getattr(e, "winerror", None)
    if path is not None and (win in (32, 33) or (isinstance(e, PermissionError) and os.path.isfile(_long(path)))):
        return t("Fajl „{name}“ je otvoren u drugom programu. Zatvori ga i pokušaj ponovo.", name=path.name)
    if isinstance(e, PermissionError):
        where = folder or (path.parent if path is not None else None)
        return t("Nemam pravo da pišem u fasciklu „{folder}“. Izaberi drugu fasciklu.", folder=where or "")
    if win == 112 or e.errno == 28:
        return t("Na disku nema dovoljno mesta.")
    return t("Greška pri radu sa fajlom: {err}", err=e.strerror or e.__class__.__name__)


def _friendly(e: Exception, kind: str, target: str, dst: Path | None = None) -> str:
    """Poruka za korisnika iz izuzetka biblioteke ili Office-a: bez engleskih torki
    i imena privremenih kopija."""
    if isinstance(e, OSError) and type(e).__module__ == "builtins":
        return _os_message(e, dst)
    msg = _com_message(e)
    app = _APP_OF.get(kind if target == PDF else target)
    if _BROKEN.search(msg):
        return t("Fajl je oštećen ili nije u ispravnom formatu.")
    if re.search(r"no longer exist|slides you have selected", msg, re.I):
        return t("Prezentacija nema nijedan slajd za izvoz.")
    if msg.startswith("(-2") or "Exception occurred" in msg:
        return t("{app} nije uspeo da obradi fajl. Fajl je možda oštećen.", app=app or "Office")
    return _TEMP_BITS.sub("", msg).strip() or e.__class__.__name__


def _check_source(src: Path, kind: str):
    """Prazan ili očigledno oštećen fajl dobija jasnu grešku pre Office-a (Word bi,
    na primer, „PDF“ od nasumičnih bajtova otvorio kao tekst i javio uspeh)."""
    import zipfile

    try:
        size = os.path.getsize(_long(src))
        with open(_long(src), "rb") as f:
            head = f.read(8)
    except OSError as e:
        raise ConversionError(_os_message(e, src)) from e
    if size == 0:
        raise ConversionError(t("Fajl je prazan (0 bajtova)."))
    if kind == PDF:
        import pymupdf

        try:
            doc = pymupdf.open(str(src)) if len(str(src)) < LONG_PATH else \
                pymupdf.open(stream=Path(_long(src)).read_bytes(), filetype="pdf")
        except Exception as e:
            raise ConversionError(t("PDF je oštećen ili nije pravi PDF.")) from e
        with doc:
            if not doc.needs_pass and doc.page_count == 0:
                raise ConversionError(t("PDF je oštećen ili nema nijednu stranu."))
    elif src.suffix.lower() in _OOXML:
        # ZIP, ili OLE kontejner kad je fajl šifrovan lozinkom
        ole = head.startswith(b"\xd0\xcf\x11\xe0")
        if not ole and not (head.startswith(b"PK") and zipfile.is_zipfile(_long(src))):
            raise ConversionError(t("Fajl je oštećen ili nije ispravan {fmt} fajl.", fmt=TARGET_LABELS[kind]))


@contextmanager
def _short_source(src: Path):
    """Predugačka putanja: kopija sa kratkim imenom u %TEMP% (PyMuPDF, pdfium i Office je ne prihvataju)."""
    if len(str(src)) < LONG_PATH:
        yield src
        return
    import shutil
    import tempfile

    work = Path(tempfile.mkdtemp(prefix="konv_"))
    try:
        copy = work / f"{src.stem[:60]}{src.suffix}"
        shutil.copyfile(_long(src), copy)
        yield copy
    finally:
        _rmtree(work)


def _after_file(src: Path, final: Path, opts):
    if opts is not None:
        try:
            oo.after_file(src, final, opts)
        except OSError:
            log.exception("Ne mogu da prenesem datum na %s", final)


def _finalize(dst: Path, final: Path) -> Path:
    """Radni fajl (~kf…) zamenjuje postojeći; ako to ne uspe, radni fajl se briše."""
    try:
        return oo.finalize(dst, final)
    except OSError as e:
        _cleanup(dst)
        raise ConversionError(_os_message(e, final)) from e


def convert(session: OfficeSession | None, src: str | Path, target: str, out_dir: str | Path | None = None,
            progress=None, ppt_mode: str = PPT_EDITABLE, *, pptx_fonts: bool = True, pptx_refine: bool = True,
            word_mode: str = WORD_AUTO,
            pages: str | None = None, password: str | None = None, ask_password=None,
            ocr_enabled: bool = True, ocr_lang: str | None = None, ocr_progress=None,
            image_opts: dict | None = None, excel_selected: list[int] | None = None,
            excel_one_sheet: bool = False, slide_size: str = SLIDE_SIZE_AUTO,
            opts: "oo.OutputOptions | None" = None, n: int = 1, ask=None, reserved: set | None = None,
            _origin: Path | None = None) -> Path:
    """Konvertuje jedan fajl i vraća putanju rezultata.

    pages: „1-3, 8“ (strane PDF-a; za Office strane PDF-a koji nastaje; prazno = sve).
    password / ask_password: lozinka, odnosno ask(poruka|None) -> lozinka|None za šifrovan fajl
    (ask_password.known, ako postoji, je lozinka zapamćena za celu seriju).
    ocr_*: skenirani PDF prvo dobija tekstualni sloj (ocr.py).
    image_opts: {"fmt", "dpi", "page", "orientation", "margin_mm"} za slike.
    opts, n, ask, reserved: ime i odredište izlaza (output_options); n je redni broj u seriji.
    Kad izlaz postoji i izabrano je „Preskoči“, diže oo.Skipped (nije ConversionError).
    _origin: pravi izvor kada je src međukorak (PDF) u lancu Word/PowerPoint/Excel/slike -> drugi format."""
    src = _abspath(src)
    if not os.path.exists(_long(src)):
        raise ConversionError(t("Fajl ne postoji."))
    kind = kind_of(src)
    if kind is None:
        raise ConversionError(t("Format {ext} nije podržan.", ext=src.suffix))
    if not is_supported(kind, target):
        raise ConversionError(t("Konverzija {src} → {dst} nije podržana.", src=TARGET_LABELS[kind],
                                 dst=TARGET_LABELS.get(target, target)))

    if kind != PDF and target != PDF:
        # Word/PowerPoint/Excel/slike u drugi format: prvo PDF (privremeno), pa PDF u cilj
        import tempfile

        tmp = Path(tempfile.mkdtemp(prefix="konv_lanac_"))
        try:
            mid = convert(session, src, PDF, out_dir=tmp, password=password, ask_password=ask_password,
                          image_opts=image_opts)
            return convert(session, mid, target, out_dir or src.parent, progress, ppt_mode, pptx_fonts=pptx_fonts,
                           pptx_refine=pptx_refine, word_mode=word_mode, pages=pages, ocr_enabled=ocr_enabled,
                           ocr_lang=ocr_lang, ocr_progress=ocr_progress, image_opts=image_opts,
                           excel_selected=excel_selected, excel_one_sheet=excel_one_sheet, slide_size=slide_size,
                           opts=opts, n=n, ask=ask, reserved=reserved, _origin=src)
        finally:
            _rmtree(tmp)
    origin = _abspath(_origin) if _origin else src

    folder = _abspath(out_dir) if out_dir else src.parent
    try:
        os.makedirs(_long(folder), exist_ok=True)
    except OSError as e:
        raise ConversionError(_os_message(e, folder=folder)) from e
    if kind != IMAGE:
        _check_source(src, kind)
    if kind == IMAGE:
        return _convert_images(src, src, target, folder, progress, image_opts or {}, pages, opts, n, ask, reserved)
    if target == IMAGES:
        with _short_source(src) as short, _unlocked(short, password, ask_password) as pdf:
            return _convert_images(src, pdf, target, folder, progress, image_opts or {}, pages,
                                   opts, n, ask, reserved)

    if opts is None:
        final = oo.numbered(folder / f"{origin.stem}.{target}")
    else:
        name = oo.render_name(origin, target, opts, n)
        final = oo.resolve_destination(folder, name, opts, ask=ask, reserved=reserved)
        if final is None:
            raise oo.Skipped(name)
    dst = oo.work_path(final)   # == final, osim kad se postojeći fajl prepisuje

    import page_range

    try:
        with ExitStack() as stack:
            out = dst
            if len(str(dst)) >= LONG_PATH:  # biblioteke pišu u kratku putanju, pa se fajl premesti
                import tempfile

                tmp = Path(tempfile.mkdtemp(prefix="konv_"))
                stack.callback(_rmtree, tmp)
                out = tmp / f"out.{target}"
            if kind != PDF:
                _office_to_pdf(session, kind, src, out, password, ask_password, opts)
                page_range.trim_pdf(out, pages)
                if kind == EXCEL and opts is not None and opts.pdf_a and not oo.make_pdfa(out):
                    log.info("PDF/A nije moguć za %s (fontovi nisu ugrađeni); ostaje običan PDF", src)
            else:
                pdf = stack.enter_context(_short_source(src))
                pdf = stack.enter_context(_unlocked(pdf, password, ask_password))
                page_numbers = None
                if target == EXCEL and not page_range.is_all(pages):
                    page_numbers = [i + 1 for i in page_range.parse_range(pages, page_range.pdf_page_count(pdf))]
                pdf = stack.enter_context(page_range.selected_copy(pdf, pages))
                if ocr_enabled:
                    import ocr

                    pdf = stack.enter_context(ocr.for_target(pdf, target, ppt_mode, lang=ocr_lang or None,
                                                             progress=ocr_progress))
                if target == WORD:
                    _pdf_to_word_mode(session, pdf, out, word_mode, pptx_fonts, pptx_refine, progress)
                elif target == PPT and ppt_mode == PPT_IMAGES:
                    pdf_to_ppt(pdf, out, progress=progress)
                elif target == PPT:
                    import pdf_pptx

                    export = None
                    if pptx_refine and session is not None:
                        # provera položaja teksta u PowerPoint-ovom rasporedu (vidi pdf_pptx.refine_positions)
                        export = lambda a, b: ppt_to_pdf(session, Path(a), Path(b))  # noqa: E731
                    pdf_pptx.convert(pdf, out, progress=progress, slide_size=slide_size, embed_fonts=pptx_fonts,
                                     mode=pdf_pptx.MODE_EXACT if ppt_mode == PPT_EXACT else pdf_pptx.MODE_EDITABLE,
                                     export_pdf=export)
                elif target == EXCEL:
                    pdf_to_excel(pdf, out, progress=progress, selected=excel_selected, one_sheet=excel_one_sheet,
                                 page_numbers=page_numbers)
            if out != dst and os.path.exists(out):
                import shutil

                shutil.move(str(out), _long(dst))
    except ConversionError:
        _cleanup(dst)   # samo radni fajl, nikad stari koji se prepisuje
        raise
    except Exception as e:
        _cleanup(dst)
        if type(e).__name__ == "_Cancelled":  # „Otkaži“ iz batch_runner-a
            raise
        raise ConversionError(_friendly(e, kind, target, final)) from e

    try:
        size = os.path.getsize(_long(dst))
    except OSError:
        size = 0
    if size == 0:
        _cleanup(dst)
        raise ConversionError(t("Konverzija nije napravila izlazni fajl."))
    final = _finalize(dst, final)
    _after_file(origin, final, opts)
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
        _rmtree(work)


def _single_output(name_src: Path, date_src: Path, folder: Path, target: str, opts, n, ask, reserved, make) -> Path:
    """Jedan izlazni fajl po šablonu imena i izboru „kad fajl postoji“; make(dst) ga pravi."""
    name = oo.render_name(name_src, target, opts, n)
    final = oo.resolve_destination(folder, name, opts, ask=ask, reserved=reserved)
    if final is None:
        raise oo.Skipped(name)
    dst = oo.work_path(final)
    try:
        make(dst)
    except BaseException:
        _cleanup(dst)
        raise
    final = _finalize(dst, final)
    _after_file(date_src, final, opts)
    return final


def _image_set_stem(folder: Path, stem: str, names_for, opts, ask, reserved) -> tuple[str, bool]:
    """PDF -> slike: osnova imena (ime_str-001.png …) po izboru „kad fajl postoji“.
    Vraća (osnova, prepiši)."""
    def taken(names, mine_only=False):
        return any((reserved is not None and p in reserved) or (not mine_only and os.path.lexists(_long(p)))
                   for p in names)

    names = names_for(stem)
    choice = "broj"
    if not taken(names):
        choice = None
    elif not taken(names, mine_only=True):  # izlaze ove serije nikad ne prepisujemo
        choice = opts.conflict
        if choice == "pitaj":
            choice = ask(names[0]) if ask else "broj"
        if choice not in ("broj", "prepisi"):
            raise oo.Skipped(names[0].name)
    overwrite = choice == "prepisi"
    if choice == "broj":
        k = 1
        while taken(names_for(f"{stem} ({k})")):
            k += 1
        stem = f"{stem} ({k})"
    if reserved is not None:
        reserved.update(names_for(stem))
    return stem, overwrite


def _convert_images(src: Path, source: Path, target: str, folder: Path, progress, img_opts: dict, pages,
                    opts=None, n: int = 1, ask=None, reserved=None) -> Path:
    """Slika -> PDF ili PDF -> slike. Za PDF -> slike vraća prvu sliku (ostale su pored nje).
    source je PDF koji se čita (npr. otključana kopija), a src original."""
    import images

    if target == IMAGES:
        import page_range

        count = page_range.pdf_page_count(source)
        wanted = None
        if pages and str(pages).strip() and not page_range.is_all(pages):
            wanted = [i + 1 for i in page_range.parse_range(pages, count)]
        fmt = images.norm_fmt(img_opts.get("fmt", images.FMT_PNG))
        stem, overwrite = src.stem, False
        if opts is not None:
            names_for = lambda s: images.page_image_paths(folder, s, fmt, wanted or range(1, count + 1), count)
            stem, overwrite = _image_set_stem(folder, Path(oo.render_name(src, fmt, opts, n)).stem, names_for,
                                              opts, ask, reserved)
        made = images.pdf_to_images(source, folder, fmt=fmt, dpi=int(img_opts.get("dpi", 150)), pages=wanted,
                                    progress=progress, stem=stem, overwrite=overwrite)
        for m in made:
            _after_file(src, m, opts)
        return made[0]
    if opts is None:
        return images.images_to_pdf([src], images.merged_pdf_path([src], folder), progress=progress,
                                    **_pdf_opts(img_opts))[0]
    return _single_output(src, src, folder, PDF, opts, n, ask, reserved,
                          lambda dst: images.images_to_pdf([src], dst, progress=progress, title=src.stem,
                                                           **_pdf_opts(img_opts)))


def merge_images(files, out_dir: str | Path | None = None, progress=None, image_opts: dict | None = None,
                 opts: "oo.OutputOptions | None" = None, ask=None, reserved: set | None = None) -> Path:
    """Više slika u jedan PDF (opcija „Spoji u jedan PDF“). Uz opts važe šablon imena
    ({ime} je „<prva slika> (spojeno N slika)“), „kad fajl postoji“ i datumi prve slike."""
    import images

    files = [_abspath(f) for f in files]
    folder = _abspath(out_dir) if out_dir else files[0].parent
    try:
        os.makedirs(_long(folder), exist_ok=True)
    except OSError as e:
        raise ConversionError(_os_message(e, folder=folder)) from e
    layout = (image_opts or {}).get("layout")    # raspored na papiru: files određuje samo ime izlaza
    if opts is None:
        dst = images.merged_pdf_path(files, folder)
        if layout is not None:
            return images.layout_to_pdf(layout, dst, progress=progress)
        return images.images_to_pdf(files, dst, progress=progress, **_pdf_opts(image_opts or {}))[0]
    stem = images.merged_stem(files)
    if layout is not None:
        make = lambda dst: images.layout_to_pdf(layout, dst, progress=progress, title=stem)  # noqa: E731
    else:
        make = lambda dst: images.images_to_pdf(files, dst, progress=progress, title=stem,  # noqa: E731
                                                **_pdf_opts(image_opts or {}))
    return _single_output(files[0].with_name(stem + files[0].suffix), files[0], folder, PDF, opts, 1, ask, reserved,
                          make)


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
        _rmtree(work)   # kopija može biti i dešifrovan PDF: ne sme da ostane


def _cleanup(path: Path):
    try:
        if os.path.lexists(_long(path)):
            os.remove(_long(path))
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
