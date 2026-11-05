"""Praćenje fascikli: novi fajl u praćenoj fascikli sam ide u red za konverziju.

    w = Watcher(enqueue=lambda path, target, out_dir: app.events.put(("pracenje", path, target, out_dir)))
    w.apply_settings(load_settings())     # pravila + uključeno/isključeno; može ponovo posle „Sačuvaj“
    ...
    w.finished(path, result, ok)          # kad app završi posao: upiše stanje i uradi „posle“
    w.stop()

Pravilo (u podešavanjima ključ „pracenje_pravila“, lista rečnika):
    ulaz         fascikla koja se prati
    filter       ekstenzije (".pdf .docx"); prazno = sve koje cilj prima
    cilj         docx | pptx | xlsx | png | pdf
    izlaz        "" (pored originala) ili fascikla
    posle        ostavi | premesti (u podfasciklu „Obrađeno“) | obrisi (u Korpu)
    ukljuceno, podfascikle, postojece (obradi i fajlove koji su već bili tu kad je pravilo napravljeno)

Nove fajlove javlja ReadDirectoryChangesW (thread po pravilu); ako to ne radi (npr. neki
mrežni diskovi), fascikla se proverava na 2 s. Fajl je „gotov“ kad mu se veličina i vreme
izmene ne menjaju `settle` sekundi i kad može da se otvori ekskluzivno. Šta je već obrađeno
pamti se u pracenje.json, pa se fajl ne obrađuje dvaput ni posle ponovnog pokretanja.
enqueue se poziva iz pozadinskog thread-a (u Tk-u ga prebaci kroz queue).
"""

from __future__ import annotations

import json
import os
import stat as stat_mod
import sys
import threading
import time
import uuid
import winreg
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable

import converter as cv
from applog import log
from i18n import t

STATE_FILE = Path(os.environ.get("APPDATA", Path.home())) / "Konverter" / "pracenje.json"

KEY_RULES = "pracenje_pravila"
KEY_ON = "pracenje_ukljuceno"
KEY_AUTOSTART = "pracenje_autostart"

PNG = "png"
TARGETS = (cv.WORD, cv.PPT, cv.EXCEL, PNG, cv.PDF)
TARGET_LABELS = {cv.WORD: "Word", cv.PPT: "PowerPoint", cv.EXCEL: "Excel", PNG: "PNG", cv.PDF: "PDF"}
AFTER_KEEP, AFTER_MOVE, AFTER_DELETE = "ostavi", "premesti", "obrisi"
AFTERS = (AFTER_KEEP, AFTER_MOVE, AFTER_DELETE)
DONE_DIR = "Obrađeno"  # i18n: ne

TEMP_SUFFIXES = {".tmp", ".temp", ".crdownload", ".part", ".partial", ".download", ".opdownload", ".!ut",
                 ".!qb", ".filepart", ".lock"}
SETTLE = 2.0         # s bez promene veličine pre nego što se fajl smatra gotovim
POLL = 2.0           # s između provera kad ReadDirectoryChangesW ne radi
RESCAN = 60.0        # s između sigurnosnih provera i kad radi
RETRY_NATIVE = 30.0  # s pre ponovnog pokušaja ReadDirectoryChangesW
MAX_ENTRIES = 20000
KEEP_DAYS = 90

RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
RUN_VALUE = "KonverterFajlova"
BACKGROUND_ARG = "--pozadina"

_FILE_ATTRIBUTE_HIDDEN = 0x2
_FILE_ATTRIBUTE_TEMPORARY = 0x100
_ERROR_SHARING_VIOLATION = 32
_ERROR_LOCK_VIOLATION = 33
_DRIVE_FIXED = 3


# ---------------------------------------------------------------- pravila

def _image_exts() -> set[str]:
    """Slike kao izvor za PDF postoje tek kad converter zna za njih (integracija #08)."""
    if not hasattr(cv, "IMAGE"):
        return set()
    try:
        import images

        return set(images.IMAGE_EXT)
    except Exception:
        return set()


def png_supported() -> bool:
    """PDF -> slike radi tek posle integracije #08 (converter.IMAGES)."""
    return hasattr(cv, "IMAGES")


def source_exts(target: str) -> set[str]:
    """Ekstenzije koje cilj prima."""
    if target == cv.PDF:
        return cv.WORD_EXT | cv.PPT_EXT | cv.EXCEL_EXT | _image_exts()
    return set(cv.PDF_EXT) if target in TARGETS else set()


def default_filter(target: str) -> list[str]:
    if target == cv.PDF:
        return sorted(cv.WORD_EXT | cv.PPT_EXT | cv.EXCEL_EXT)
    return sorted(source_exts(target))


def parse_filter(text) -> list[str]:
    """„pdf, *.DOCX;.xlsx“ -> ['.docx', '.pdf', '.xlsx']."""
    if isinstance(text, (list, tuple)):
        text = " ".join(map(str, text))
    out = set()
    for part in str(text or "").replace(";", " ").replace(",", " ").split():
        part = part.strip().lower().lstrip("*")
        if part and part != ".":
            out.add(part if part.startswith(".") else "." + part)
    return sorted(out)


def format_filter(exts) -> str:
    return " ".join(exts)


@dataclass
class Rule:
    ulaz: str = ""
    cilj: str = cv.PDF
    filter: list[str] = field(default_factory=list)
    izlaz: str = ""
    posle: str = AFTER_KEEP
    ukljuceno: bool = True
    podfascikle: bool = False
    postojece: bool = False
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:8])

    @classmethod
    def from_dict(cls, d: dict) -> "Rule":
        r = cls(ulaz=str(d.get("ulaz") or ""), cilj=str(d.get("cilj") or cv.PDF).lower(),
                filter=parse_filter(d.get("filter") or ""), izlaz=str(d.get("izlaz") or ""),
                posle=str(d.get("posle") or AFTER_KEEP), ukljuceno=bool(d.get("ukljuceno", True)),
                podfascikle=bool(d.get("podfascikle", False)), postojece=bool(d.get("postojece", False)))
        if d.get("id"):
            r.id = str(d["id"])
        if r.izlaz.strip().lower() in ("pored", "pored originala"):
            r.izlaz = ""
        if r.posle not in AFTERS:
            r.posle = AFTER_KEEP
        return r

    def to_dict(self) -> dict:
        return asdict(self)

    @property
    def exts(self) -> set[str]:
        return set(self.filter) if self.filter else set(default_filter(self.cilj))

    @property
    def out_dir(self) -> Path | None:
        return Path(self.izlaz) if self.izlaz.strip() else None

    def signature(self) -> list:
        """Promena ovoga znači „novo pravilo“: fajlovi koji su tu već bili se ne obrađuju."""
        return [os.path.normcase(os.path.abspath(self.ulaz)), self.podfascikle, sorted(self.exts), self.cilj]

    def accepts(self, path: str | Path) -> bool:
        p = Path(path)
        ext = p.suffix.lower()
        return ext in self.exts and ext in source_exts(self.cilj) and not is_temporary(p)


def rules_from_settings(settings: dict) -> list[Rule]:
    out = []
    for d in settings.get(KEY_RULES) or []:
        if isinstance(d, dict):
            try:
                out.append(Rule.from_dict(d))
            except Exception:
                log.exception("Neispravno pravilo praćenja: %r", d)
    return out


def rules_to_settings(rules, settings: dict | None = None) -> dict:
    settings = {} if settings is None else settings
    settings[KEY_RULES] = [r.to_dict() for r in rules]
    return settings


def validate_rule(rule: Rule) -> str | None:
    if not rule.ulaz.strip():
        return t("Izaberi fasciklu koju treba pratiti.")
    src = Path(rule.ulaz)
    if not src.is_dir():
        return t("Fascikla „{f}“ ne postoji.", f=rule.ulaz)
    if rule.cilj not in TARGETS:
        return t("Nepoznat cilj „{c}“.", c=rule.cilj)
    bad = sorted(set(rule.filter) - source_exts(rule.cilj))
    if bad:
        return t("{c} ne može da se napravi od: {ext}", c=TARGET_LABELS[rule.cilj], ext=", ".join(bad))
    if rule.out_dir is not None and not rule.out_dir.is_absolute():
        return t("Izlazna fascikla mora da bude puna putanja (npr. C:\\Rezultati).")
    if rule.posle not in AFTERS:
        return t("Nepoznata radnja posle konverzije.")
    return None


def validate_rules(rules) -> str | None:
    """Dva uključena pravila nad istim fajlovima ne smeju da pomeraju/brišu original."""
    on = [r for r in rules if r.ukljuceno]
    for i, a in enumerate(on):
        for b in on[i + 1:]:
            same = (os.path.normcase(os.path.abspath(a.ulaz)) == os.path.normcase(os.path.abspath(b.ulaz))
                    or (a.podfascikle and _inside(b.ulaz, a.ulaz)) or (b.podfascikle and _inside(a.ulaz, b.ulaz)))
            if same and a.exts & b.exts and (a.posle != AFTER_KEEP or b.posle != AFTER_KEEP):
                return t("Dva pravila obrađuju iste fajlove u „{f}“; tada oba moraju da ostave original.",
                         f=a.ulaz)
    return None


def _inside(path, folder) -> bool:
    try:
        Path(os.path.abspath(path)).relative_to(os.path.abspath(folder))
        return True
    except ValueError:
        return False


def _done_dirs() -> set[str]:
    return {DONE_DIR.lower(), t(DONE_DIR).lower()}


def is_temporary(path: str | Path) -> bool:
    name = Path(path).name
    low = name.lower()
    if low.startswith(("~$", "~", ".~")) or low.endswith("~"):
        return True
    return any(low.endswith(s) for s in TEMP_SUFFIXES)


# ---------------------------------------------------------------- fajlovi

def _long(path: str | Path) -> str:
    p = os.path.abspath(str(path))
    if len(p) >= 240 and not p.startswith("\\\\?\\"):
        return "\\\\?\\UNC\\" + p[2:] if p.startswith("\\\\") else "\\\\?\\" + p
    return p


def _key(path: str | Path) -> str:
    return os.path.normcase(os.path.abspath(str(path)))


def can_open_exclusive(path: str | Path) -> bool:
    """Niko drugi ne drži fajl otvoren (kopiranje, preuzimanje, Office koji čuva…)."""
    import pywintypes
    import win32file

    try:
        h = win32file.CreateFile(_long(path), win32file.GENERIC_READ, 0, None, win32file.OPEN_EXISTING,
                                 win32file.FILE_ATTRIBUTE_NORMAL, None)
    except pywintypes.error:
        return False
    h.Close()
    return True


def _stat(path: str | Path):
    try:
        return os.stat(_long(path))
    except OSError:
        return None


def _hidden(st) -> bool:
    attrs = getattr(st, "st_file_attributes", 0)
    return bool(attrs & (_FILE_ATTRIBUTE_HIDDEN | _FILE_ATTRIBUTE_TEMPORARY))


def move_to_done(path: Path) -> Path:
    folder = path.parent / t(DONE_DIR)  # „Processed“ na engleskom; praćenje preskače oba imena
    folder.mkdir(exist_ok=True)
    dst = cv.unique_path(folder / path.name)
    os.replace(_long(path), _long(dst))
    return dst


def send_to_recycle_bin(path: Path) -> bool:
    """U Korpu; nikad trajno. Disk bez Korpe (mreža, USB) -> False i fajl ostaje."""
    import ctypes

    drive = os.path.splitdrive(os.path.abspath(path))[0]
    if not drive or drive.startswith("\\\\") or ctypes.windll.kernel32.GetDriveTypeW(drive + "\\") != _DRIVE_FIXED:
        return False
    from win32com.shell import shell, shellcon

    flags = (shellcon.FOF_ALLOWUNDO | shellcon.FOF_NOCONFIRMATION | shellcon.FOF_SILENT
             | shellcon.FOF_NOERRORUI | shellcon.FOF_WANTNUKEWARNING)
    try:
        rc, aborted = shell.SHFileOperation((0, shellcon.FO_DELETE, str(path), None, flags, None, None))
    except Exception:
        log.exception("Brisanje u Korpu nije uspelo: %s", path)
        return False
    return rc == 0 and not aborted and not path.exists()


# ---------------------------------------------------------------- stanje

class State:
    """pracenje.json: {"pravila": {id: potpis}, "fajlovi": {ključ: zapis}}.
    Ključ zapisa je "<id pravila>|<putanja>" (ili "*|<putanja>" za naše rezultate)."""

    def __init__(self, path: str | Path = STATE_FILE):
        self.path = Path(path)
        self.lock = threading.RLock()
        self.rules: dict[str, list] = {}
        self.files: dict[str, dict] = {}
        self._load()

    def _load(self):
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            self.rules = dict(data.get("pravila") or {})
            self.files = dict(data.get("fajlovi") or {})
        except FileNotFoundError:
            return
        except Exception:
            log.exception("Stanje praćenja nije čitljivo: %s", self.path)
        self._prune()

    def _prune(self):
        old = time.time() - KEEP_DAYS * 86400
        for k in [k for k, e in self.files.items() if e.get("vreme", 0) < old and not os.path.exists(k.split("|", 1)[1])]:
            del self.files[k]
        if len(self.files) > MAX_ENTRIES:
            # Oznake „pocetno“ (fajlovi koji su bili tu pre pravila) se ne izbacuju dok fajl postoji:
            # bez njih bi se stari fajlovi obradili kao novi (i premestili ili obrisali)
            extra = [k for k in self.files if self.files[k].get("vrsta") != "pocetno"]
            extra.sort(key=lambda k: self.files[k].get("vreme", 0))
            for k in extra[:max(0, len(self.files) - MAX_ENTRIES)]:
                del self.files[k]

    def save(self):
        with self.lock:
            data = json.dumps({"verzija": 1, "pravila": self.rules, "fajlovi": self.files}, ensure_ascii=False)
            try:
                self.path.parent.mkdir(parents=True, exist_ok=True)
                tmp = self.path.with_name(self.path.name + ".tmp")
                tmp.write_text(data, encoding="utf-8")
                os.replace(tmp, self.path)
            except OSError:
                log.exception("Stanje praćenja nije sačuvano: %s", self.path)

    def mark(self, rule_id: str, path, kind: str, st=None):
        st = st if st is not None else _stat(path)
        with self.lock:
            self.files[f"{rule_id}|{_key(path)}"] = {
                "vrsta": kind, "vreme": time.time(),
                "velicina": st.st_size if st else None, "izmena": st.st_mtime if st else None}
            if len(self.files) > MAX_ENTRIES:
                self._prune()

    def forget(self, rule_id: str, path):
        with self.lock:
            self.files.pop(f"{rule_id}|{_key(path)}", None)

    def entry(self, rule_id: str, path) -> dict | None:
        return self.files.get(f"{rule_id}|{_key(path)}")

    def is_done(self, rule: Rule, path, st) -> bool:
        """Već obrađen (ili bio tu na početku, ili je naš rezultat)."""
        with self.lock:
            if f"*|{_key(path)}" in self.files:
                return True
            e = self.entry(rule.id, path)
        if e is None or e["vrsta"] == "u_redu":
            return False
        if e.get("velicina") is None:
            return True
        # Nova verzija fajla pod istim imenom (skener koji uvek piše scan.pdf, ponovo sačuvan
        # dokument) obrađuje se ponovo
        return st is not None and e.get("velicina") == st.st_size and e.get("izmena") == st.st_mtime


# ---------------------------------------------------------------- praćenje

@dataclass
class _Pending:
    path: Path
    rule_id: str
    size: int
    mtime: float
    since: float


class Watcher:
    def __init__(self, enqueue: Callable[[Path, str, Path | None], None], rules=(), *,
                 state_file: str | Path = STATE_FILE, settle: float = SETTLE, poll: float = POLL,
                 rescan: float = RESCAN, native: bool = True, tick: float = 0.5):
        self.enqueue = enqueue
        self.state = State(state_file)
        self.settle, self.poll, self.rescan, self.native, self.tick = settle, poll, rescan, native, tick
        self.lock = threading.RLock()
        self.rules: dict[str, Rule] = {}
        self.pending: dict[str, _Pending] = {}
        self.jobs: dict[str, tuple[Rule, Path]] = {}   # ključ -> (pravilo, original)
        self._deferred: dict[str, Rule] = {}           # putanja -> pravilo čije „posle“ čeka ostala pravila
        self.mode: dict[str, str] = {}                 # id -> native | poll | nema
        self.errors: dict[str, str] = {}
        self.counts: dict[str, int] = {}
        self._hints: dict[str, set[str]] = {}
        self._next_scan: dict[str, float] = {}
        self._native_threads: dict[str, tuple[threading.Thread, threading.Event]] = {}
        self._native_failed: dict[str, float] = {}
        self._stop = threading.Event()
        self._wake = threading.Event()
        self._thread: threading.Thread | None = None
        if rules:
            self.set_rules(rules)

    # --- upravljanje

    @property
    def running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def apply_settings(self, settings: dict):
        """Pravila iz podešavanja; praćenje radi samo kad je „pracenje_ukljuceno“."""
        self.set_rules(rules_from_settings(settings))
        if settings.get(KEY_ON, True) and any(r.ukljuceno for r in self.rules.values()):
            self.start()
        else:
            self.stop()

    def set_rules(self, rules):
        rules = [r for r in rules if r.ukljuceno and r.ulaz.strip() and r.cilj in TARGETS]
        with self.lock:
            old = self.rules
            self.rules = {r.id: r for r in rules}
            changed = [rid for rid in old if rid not in self.rules or old[rid].signature() != self.rules[rid].signature()]
            for rid in self.rules:
                self._next_scan[rid] = 0.0
            self.pending = {k: p for k, p in self.pending.items() if p.rule_id in self.rules}
        for rid in changed:
            self._stop_native(rid)
            self._native_failed.pop(rid, None)
        for r in rules:
            self._baseline(r)
        self.state.save()
        self._wake.set()

    def start(self):
        if self.running:
            return
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, name="pracenje", daemon=True)
        self._thread.start()

    def stop(self, timeout: float = 3.0):
        self._stop.set()
        self._wake.set()
        for rid in list(self._native_threads):
            self._stop_native(rid)
        if self._thread is not None:
            self._thread.join(timeout)
        self._thread = None
        self.state.save()

    def status(self) -> dict[str, dict]:
        """{id: {"nacin": native|poll|nema|ceka, "greska": str, "obradjeno": n}} za prikaz."""
        with self.lock:
            return {rid: {"nacin": self.mode.get(rid, "ceka"), "greska": self.errors.get(rid, ""),
                          "obradjeno": self.counts.get(rid, 0)} for rid in self.rules}

    def scan_now(self):
        with self.lock:
            for rid in self.rules:
                self._next_scan[rid] = 0.0
        self._wake.set()

    # --- kraj posla (zove app)

    def finished(self, path, result=None, ok: bool = True, target: str | None = None,
                 kind: str | None = None) -> str | None:
        """Posao iz praćenja je gotov. Vraća šta je urađeno sa originalom: premesten|obrisan|None.
        target razlikuje dva pravila nad istim fajlom. kind: zapis umesto obradjen/greska
        (npr. „otkazan“, „preskocen“; original se tada ne dira, a ista verzija fajla se ne
        vraća u red). Za fajlove koji nisu iz praćenja ne radi ništa."""
        k = _key(path)
        with self.lock:
            found = [jk for jk, (r, _) in self.jobs.items()
                     if jk.endswith("|" + k) and (target is None or r.cilj == target)]
            if not found:
                return None
            rule, orig = self.jobs.pop(found[0])
        self.state.mark(rule.id, orig, kind or ("obradjen" if ok else "greska"))
        if result:
            results = result if isinstance(result, (list, tuple)) else [result]
            for r in results:
                self.state.mark("*", r, "rezultat")
        done = None
        with self.lock:
            if ok:
                self.counts[rule.id] = self.counts.get(rule.id, 0) + 1
                if rule.posle != AFTER_KEEP:
                    self._deferred[k] = rule
            still = any(jk.endswith("|" + k) for jk in self.jobs)
            after = None if still else self._deferred.pop(k, None)
        if after is not None:  # original se dira tek kad su gotova sva pravila za taj fajl
            done = self._after(after, Path(orig))
        self.state.save()
        return done

    def _after(self, rule: Rule, path: Path) -> str | None:
        if rule.posle == AFTER_KEEP or not path.exists():
            return None
        try:
            if rule.posle == AFTER_DELETE:
                if send_to_recycle_bin(path):
                    log.info("Praćenje: %s je u Korpi", path)
                    return "obrisan"
                log.info("Praćenje: %s nije mogao u Korpu, premeštam u „%s“", path, DONE_DIR)
            dst = move_to_done(path)
            self.state.mark("*", dst, "rezultat")
            log.info("Praćenje: %s -> %s", path, dst)
            return "premesten"
        except OSError:
            log.exception("Praćenje: radnja posle konverzije nije uspela za %s", path)
            return None

    # --- glavna petlja

    def _loop(self):
        while not self._stop.is_set():
            try:
                self._step()
            except Exception:
                log.exception("Praćenje: greška u petlji")
            self._wake.wait(self.tick)
            self._wake.clear()

    def _step(self):
        now = time.time()
        with self.lock:
            rules = list(self.rules.values())
        for r in rules:
            if self._stop.is_set():
                return
            if not Path(r.ulaz).is_dir():
                self._set_mode(r.id, "nema", t("Fascikla ne postoji ili nije dostupna."))
                self._stop_native(r.id)
                continue
            if self.native and r.id not in self._native_threads and \
                    now - self._native_failed.get(r.id, -1e9) > RETRY_NATIVE:
                self._start_native(r)
            native_ok = r.id in self._native_threads and self._native_threads[r.id][0].is_alive()
            self._set_mode(r.id, "native" if native_ok else "poll", self.errors.get(r.id, "") if not native_ok else "")
            with self.lock:
                hints = self._hints.pop(r.id, set())
            for h in hints:
                self._consider(r, Path(h))
            if now >= self._next_scan.get(r.id, 0.0):
                self._next_scan[r.id] = now + (self.rescan if native_ok else self.poll)
                for p in self._scan(r):
                    self._consider(r, p)
        self._check_pending()

    def _set_mode(self, rid: str, mode: str, err: str = ""):
        with self.lock:
            self.mode[rid] = mode
            if err:
                self.errors[rid] = err
            else:
                self.errors.pop(rid, None)

    def _scan(self, r: Rule):
        root = Path(r.ulaz)
        skip = _done_dirs()
        out = r.out_dir
        stack = [root]
        while stack:
            d = stack.pop()
            try:
                with os.scandir(_long(d)) as it:
                    entries = list(it)
            except OSError:
                continue
            for e in entries:
                try:
                    if e.is_dir(follow_symlinks=False):
                        sub = d / e.name
                        if r.podfascikle and e.name.lower() not in skip and not (out and _key(sub) == _key(out)):
                            stack.append(sub)
                    elif r.accepts(e.name):
                        yield d / e.name
                except OSError:
                    continue

    def _in_scope(self, r: Rule, path: Path) -> bool:
        try:
            rel = Path(os.path.abspath(path)).relative_to(os.path.abspath(r.ulaz))
        except ValueError:
            return False
        parts = rel.parts[:-1]
        if parts and not r.podfascikle:
            return False
        skip = _done_dirs()
        if any(p.lower() in skip for p in parts):
            return False
        out = r.out_dir
        return not (out and r.podfascikle and _key(path.parent) == _key(out) and _key(out) != _key(r.ulaz))

    def _consider(self, r: Rule, path: Path):
        if not r.accepts(path) or not self._in_scope(r, path):
            return
        k = f"{r.id}|{_key(path)}"
        with self.lock:
            if k in self.pending or k in self.jobs:
                return
        st = _stat(path)
        if st is None or not stat_mod.S_ISREG(st.st_mode) or _hidden(st):
            return
        if self.state.is_done(r, path, st):
            return
        with self.lock:
            self.pending[k] = _Pending(path, r.id, st.st_size, st.st_mtime, time.time())

    def _check_pending(self):
        now = time.time()
        ready: list[tuple[str, _Pending]] = []
        with self.lock:
            items = list(self.pending.items())
        for k, p in items:
            st = _stat(p.path)
            if st is None:
                with self.lock:
                    self.pending.pop(k, None)
                continue
            if st.st_size != p.size or st.st_mtime != p.mtime or st.st_size == 0:
                p.size, p.mtime, p.since = st.st_size, st.st_mtime, now
                continue
            if now - p.since < self.settle or not can_open_exclusive(p.path):
                continue
            ready.append((k, p))
        for k, p in ready:
            with self.lock:
                self.pending.pop(k, None)
                r = self.rules.get(p.rule_id)
            if r is None or self.state.is_done(r, p.path, _stat(p.path)):
                continue
            self._submit(k, r, p.path)

    def _submit(self, k: str, r: Rule, path: Path):
        out = r.out_dir
        try:
            if out is not None:
                out.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            self._set_mode(r.id, self.mode.get(r.id, "poll"), t("Izlazna fascikla nije dostupna: {e}", e=e))
            log.exception("Praćenje: izlazna fascikla %s", out)
            return
        with self.lock:
            self.jobs[k] = (r, path)
        self.state.mark(r.id, path, "u_redu")
        self.state.save()
        log.info("Praćenje: %s -> %s", path, r.cilj)
        try:
            self.enqueue(path, r.cilj, out)
        except Exception:
            log.exception("Praćenje: enqueue nije uspeo za %s", path)
            with self.lock:
                self.jobs.pop(k, None)
            self.state.mark(r.id, path, "greska")
            self.state.save()

    def _baseline(self, r: Rule):
        """Novo (ili izmenjeno) pravilo: fajlovi koji su već tu se ne obrađuju, osim ako je „postojece“."""
        sig = r.signature()
        with self.state.lock:
            if self.state.rules.get(r.id) == sig:
                return
            self.state.rules[r.id] = sig
        if r.postojece or not Path(r.ulaz).is_dir():
            return
        for p in self._scan(r):
            st = _stat(p)
            if st is not None and not self.state.is_done(r, p, st):
                self.state.mark(r.id, p, "pocetno", st)

    # --- ReadDirectoryChangesW

    def _start_native(self, r: Rule):
        ev = threading.Event()
        th = threading.Thread(target=self._native_loop, args=(r.id, r.ulaz, r.podfascikle, ev),
                              name=f"pracenje-{r.id}", daemon=True)
        self._native_threads[r.id] = (th, ev)
        th.start()

    def _stop_native(self, rid: str):
        entry = self._native_threads.pop(rid, None)
        if entry:
            entry[1].set()
            if entry[0] is not threading.current_thread():
                entry[0].join(2.0)

    def _hint(self, rid: str, path: str):
        with self.lock:
            self._hints.setdefault(rid, set()).add(path)
        self._wake.set()

    def _native_loop(self, rid: str, folder: str, recursive: bool, stop: threading.Event):
        import pywintypes
        import win32con
        import win32event
        import win32file

        flags = (win32con.FILE_NOTIFY_CHANGE_FILE_NAME | win32con.FILE_NOTIFY_CHANGE_SIZE
                 | win32con.FILE_NOTIFY_CHANGE_LAST_WRITE)
        try:
            h = win32file.CreateFile(_long(folder), 0x0001,  # FILE_LIST_DIRECTORY
                                     win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE | win32con.FILE_SHARE_DELETE,
                                     None, win32con.OPEN_EXISTING,
                                     win32con.FILE_FLAG_BACKUP_SEMANTICS | win32file.FILE_FLAG_OVERLAPPED, None)
        except pywintypes.error as e:
            self._native_failed[rid] = time.time()
            with self.lock:
                self.errors[rid] = str(e.strerror or e)
            log.info("Praćenje: ReadDirectoryChangesW nije dostupan za %s (%s), proveravam na %s s", folder, e, self.poll)
            return
        ov = pywintypes.OVERLAPPED()
        ov.hEvent = win32event.CreateEvent(None, True, False, None)
        buf = win32file.AllocateReadBuffer(64 * 1024)
        try:
            while not stop.is_set() and not self._stop.is_set():
                win32event.ResetEvent(ov.hEvent)
                win32file.ReadDirectoryChangesW(h, buf, recursive, flags, ov)
                while not stop.is_set() and not self._stop.is_set():
                    if win32event.WaitForSingleObject(ov.hEvent, 300) == win32event.WAIT_OBJECT_0:
                        break
                else:
                    win32file.CancelIo(h)
                    try:
                        win32file.GetOverlappedResult(h, ov, True)
                    except pywintypes.error:
                        pass
                    break
                n = win32file.GetOverlappedResult(h, ov, True)
                if n == 0:  # bafer se prepunio: sve iznova
                    with self.lock:
                        self._next_scan[rid] = 0.0
                    self._wake.set()
                    continue
                for action, name in win32file.FILE_NOTIFY_INFORMATION(buf, n):
                    if action in (1, 3, 5):  # ADDED, MODIFIED, RENAMED_NEW_NAME
                        self._hint(rid, os.path.join(folder, name))
        except pywintypes.error as e:
            self._native_failed[rid] = time.time()
            with self.lock:
                self.errors[rid] = str(e.strerror or e)
            log.info("Praćenje: prekinut ReadDirectoryChangesW za %s (%s)", folder, e)
        finally:
            h.Close()
            with self.lock:
                cur = self._native_threads.get(rid)
                if cur and cur[0] is threading.current_thread():
                    del self._native_threads[rid]


# ---------------------------------------------------------------- pokretanje sa Windowsom

def _launcher() -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable]
    exe = Path(sys.executable)
    pythonw = exe.with_name("pythonw.exe")
    return [str(pythonw if pythonw.exists() else exe), str(Path(__file__).resolve().parent / "app.pyw")]


def autostart_command(exe: str | None = None, args: str = BACKGROUND_ARG) -> str:
    parts = [exe] if exe else _launcher()
    cmd = " ".join(f'"{p}"' for p in parts)
    return f"{cmd} {args}".strip()


def enable_autostart(exe: str | None = None, args: str = BACKGROUND_ARG, *, key: str = RUN_KEY,
                     name: str = RUN_VALUE) -> str:
    """Upiše HKCU\\…\\Run; vraća upisanu komandu. key je parametar za test."""
    cmd = autostart_command(exe, args)
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_WRITE) as k:
        winreg.SetValueEx(k, name, 0, winreg.REG_SZ, cmd)
    return cmd


def disable_autostart(*, key: str = RUN_KEY, name: str = RUN_VALUE) -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_WRITE) as k:
            winreg.DeleteValue(k, name)
        return True
    except FileNotFoundError:
        return False


def autostart_command_registered(*, key: str = RUN_KEY, name: str = RUN_VALUE) -> str | None:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            return str(winreg.QueryValueEx(k, name)[0])
    except OSError:
        return None


def is_autostart_enabled(*, key: str = RUN_KEY, name: str = RUN_VALUE) -> bool:
    return autostart_command_registered(key=key, name=name) is not None


def apply_autostart(settings: dict, exe: str | None = None, *, key: str = RUN_KEY, name: str = RUN_VALUE) -> bool:
    """Uskladi registar sa „pracenje_autostart“ (zove se posle „Sačuvaj“ u podešavanjima)."""
    try:
        if settings.get(KEY_AUTOSTART):
            enable_autostart(exe, key=key, name=name)
            return True
        disable_autostart(key=key, name=name)
    except OSError:
        log.exception("Pokretanje sa Windowsom nije podešeno")
    return False
