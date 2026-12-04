"""Automatsko ažuriranje: manifest na serveru, preuzimanje uz proveru SHA-256, tiha instalacija.

    import updater
    info = updater.check()                    # UpdateInfo | None; bez interneta samo vrati None
    path = updater.download(info, progress=lambda done, total: ..., cancel=event.is_set)
    updater.install(path, sha256=info.sha256, quit_app=app._on_close)

Manifest (JSON na adresi iz podešavanja „azuriranje_url“):
    {"version": "1.2.0", "url": "https://…/KonverterSetup-1.2.0.exe", "sha256": "…",
     "notes": "…", "min_version": null}
min_version: ako je trenutna verzija starija od nje, ažuriranje je obavezno (ne može da se preskoči).
Dozvoljen je samo https; http samo za localhost (testovi). Sve ide kroz urllib iz standardne biblioteke.
Funkcije koje rade sa mrežom su blokirajuće: iz interfejsa ih pozivati u pozadinskom thread-u.
"""

from __future__ import annotations

import hashlib
import ipaddress
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path

import ui_common
from applog import log
from i18n import t
from version import APP_ID, __version__

KEY_URL = "azuriranje_url"
# Podrazumevani manifest: GitHub izdanje (latest.json uz instalere); prazna adresa u podešavanjima isključuje
DEFAULT_URL = "https://github.com/MilosKnezevic2/file-converter/releases/latest/download/latest.json"
KEY_AUTO = "azuriranje_auto"
KEY_LAST = "azuriranje_poslednja_provera"   # unix vreme poslednje automatske provere
KEY_SKIP = "azuriranje_preskocena"          # verzija za koju je izabrano „Preskoči ovu verziju“

CHECK_INTERVAL = 24 * 3600
CHECK_TIMEOUT = 8
DOWNLOAD_TIMEOUT = 30                       # sekundi bez ijednog primljenog bajta
MAX_MANIFEST = 256 * 1024
MAX_DOWNLOAD = 1024 * 1024 * 1024
CHUNK = 64 * 1024
DETACHED_PROCESS = 0x00000008
CREATE_NEW_PROCESS_GROUP = 0x00000200

_LOOPBACK = {"localhost", "127.0.0.1", "::1"}
_SEMVER = re.compile(r"^v?(\d+)(?:\.(\d+))?(?:\.(\d+))?(?:-([0-9A-Za-z.-]+))?(?:\+[0-9A-Za-z.-]+)?$")
_SHA = re.compile(r"^[0-9a-fA-F]{64}$")


class UpdateError(Exception):
    """Greška sa porukom spremnom za korisnika."""


class UpdateCancelled(UpdateError):
    pass


@dataclass
class UpdateInfo:
    version: str
    url: str
    sha256: str
    notes: str = ""
    min_version: str | None = None
    current: str = __version__

    @property
    def mandatory(self) -> bool:
        return bool(self.min_version) and compare_versions(self.current, self.min_version) < 0


# ---------------------------------------------------------------- verzije

def parse_version(text: str) -> tuple:
    """Ključ za poređenje po semver pravilima: 1.2 = 1.2.0, 1.2.0-beta.2 < 1.2.0-rc < 1.2.0."""
    m = _SEMVER.match(str(text).strip())
    if not m:
        raise ValueError(f"neispravna verzija: {text!r}")  # i18n: ne
    nums = tuple(int(g or 0) for g in m.group(1, 2, 3))
    pre = m.group(4)
    if not pre:
        return nums + ((1,),)
    parts = tuple((0, int(p), "") if p.isdigit() else (1, 0, p) for p in pre.split("."))
    return nums + ((0,) + parts,)


def compare_versions(a: str, b: str) -> int:
    ka, kb = parse_version(a), parse_version(b)
    return (ka > kb) - (ka < kb)


def is_newer(candidate: str, current: str = __version__) -> bool:
    return compare_versions(candidate, current) > 0


# ---------------------------------------------------------------- adrese

def _is_loopback(host: str) -> bool:
    if host.lower() == "localhost":
        return True
    try:
        return ipaddress.ip_address(host).is_loopback
    except ValueError:
        return False


def check_url(url: str) -> str:
    """Vrati adresu ako je dozvoljena (https, ili http za localhost), inače UpdateError."""
    url = (url or "").strip()
    try:
        p = urllib.parse.urlsplit(url)
        host = p.hostname or ""
    except ValueError:
        p, host = None, ""
    if not p or not host:
        raise UpdateError(t("Adresa nije ispravna: {url}", url=url))
    if p.scheme == "https" or (p.scheme == "http" and _is_loopback(host)):
        return url
    raise UpdateError(t("Dozvoljene su samo https adrese: {url}", url=url))


class _SafeRedirect(urllib.request.HTTPRedirectHandler):
    """Preusmerenje sme samo na dozvoljenu adresu (npr. ne sa https na http)."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        check_url(urllib.parse.urljoin(req.full_url, newurl))
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _open(url: str, timeout: float):
    check_url(url)
    req = urllib.request.Request(url, headers={"User-Agent": f"{APP_ID}/{__version__}",
                                              "Cache-Control": "no-cache"})
    return urllib.request.build_opener(_SafeRedirect).open(req, timeout=timeout)


def _net_error(e: Exception) -> UpdateError:
    if isinstance(e, UpdateError):
        return e
    if isinstance(e, urllib.error.HTTPError):
        return UpdateError(t("Server je vratio grešku {code}.", code=e.code))
    if isinstance(e, TimeoutError) or "timed out" in str(e).lower():
        return UpdateError(t("Server ne odgovara (isteklo vreme)."))
    return UpdateError(t("Server za ažuriranje nije dostupan. Proveri internet vezu."))


# ---------------------------------------------------------------- podešavanja

def get_settings() -> dict:
    return ui_common.load_settings()


def _store(**values):
    """Upiši samo svoje ključeve; ostala podešavanja ostaju netaknuta."""
    s = ui_common.load_settings()
    s.update(values)
    ui_common.save_settings(s)


def configured_url(settings: dict | None = None) -> str:
    s = settings if settings is not None else get_settings()
    return str(s.get(KEY_URL, DEFAULT_URL) or "").strip()


def auto_enabled(settings: dict | None = None) -> bool:
    return bool((settings if settings is not None else get_settings()).get(KEY_AUTO, True))


def should_auto_check(settings: dict | None = None, now: float | None = None) -> bool:
    """Ima adresu, automatska provera je uključena i od poslednje provere je prošlo bar 24 h."""
    s = settings if settings is not None else get_settings()
    if not configured_url(s) or not auto_enabled(s):
        return False
    now = time.time() if now is None else now
    try:
        last = float(s.get(KEY_LAST) or 0)
    except (TypeError, ValueError):
        last = 0
    return not (0 <= now - last < CHECK_INTERVAL)   # i sat vraćen unazad znači „proveri“


def mark_checked(now: float | None = None):
    _store(**{KEY_LAST: time.time() if now is None else now})


def skip_version(version: str):
    _store(**{KEY_SKIP: version})


def is_skipped(info: UpdateInfo, settings: dict | None = None) -> bool:
    s = settings if settings is not None else get_settings()
    return not info.mandatory and s.get(KEY_SKIP) == info.version


# ---------------------------------------------------------------- provera

def parse_manifest(data: dict, current: str = __version__) -> UpdateInfo:
    if not isinstance(data, dict):
        raise UpdateError(t("Manifest ažuriranja nije ispravan."))
    try:
        version = str(data["version"]).strip()
        parse_version(version)
        # posebni instaleri po arhitekturi: "url_x64"/"sha256_x64", "url_arm64"/"sha256_arm64"
        arch = current_arch()
        url = check_url(str(data.get(f"url_{arch}") or data["url"]))
        sha = str(data.get(f"sha256_{arch}") if data.get(f"url_{arch}") else data["sha256"]).strip().lower()
        if not _SHA.match(sha):
            raise ValueError("sha256")  # i18n: ne
        min_version = data.get("min_version") or None
        if min_version is not None:
            min_version = str(min_version).strip()
            parse_version(min_version)
        notes = data.get("notes") or ""
        if isinstance(notes, list):
            notes = "\n".join(f"• {n}" for n in notes)
    except UpdateError:
        raise
    except (KeyError, TypeError, ValueError):
        raise UpdateError(t("Manifest ažuriranja nije ispravan.")) from None
    return UpdateInfo(version, url, sha, str(notes).strip(), min_version, current)


def fetch_manifest(url: str, timeout: float = CHECK_TIMEOUT) -> dict:
    try:
        with _open(url, timeout) as r:
            raw = r.read(MAX_MANIFEST + 1)
    except Exception as e:
        raise _net_error(e) from None
    if len(raw) > MAX_MANIFEST:
        raise UpdateError(t("Manifest ažuriranja nije ispravan."))
    try:
        return json.loads(raw.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError):
        raise UpdateError(t("Manifest ažuriranja nije ispravan.")) from None


def check(current: str = __version__, url: str | None = None, timeout: float = CHECK_TIMEOUT,
          raise_errors: bool = False) -> UpdateInfo | None:
    """Novija verzija sa servera ili None (nema novije, nema adrese, ili greška kad raise_errors=False)."""
    url = configured_url() if url is None else url.strip()
    try:
        if not url:
            raise UpdateError(t("Adresa za ažuriranje nije podešena."))
        info = parse_manifest(fetch_manifest(url, timeout), current)
    except UpdateError as e:
        log.info("Provera ažuriranja nije uspela (%s): %s", url, e)
        if raise_errors:
            raise
        return None
    except Exception as e:  # ništa iz provere ne sme da obori aplikaciju
        log.exception("Provera ažuriranja")
        if raise_errors:
            raise UpdateError(t("Provera ažuriranja nije uspela: {err}", err=e)) from None
        return None
    if not is_newer(info.version, current):
        log.info("Ažuriranje: nema novije verzije (server %s, trenutna %s)", info.version, current)
        return None
    log.info("Ažuriranje: dostupna verzija %s", info.version)
    return info


def auto_check(now: float | None = None) -> UpdateInfo | None:
    """Provera pri pokretanju: najviše jednom dnevno, poštuje „Preskoči ovu verziju“."""
    s = get_settings()
    if not should_auto_check(s, now):
        return None
    info = check(url=configured_url(s))
    mark_checked(now)
    if info and is_skipped(info, s):
        log.info("Ažuriranje: verzija %s je preskočena", info.version)
        return None
    return info


# ---------------------------------------------------------------- preuzimanje

def download_dir() -> Path:
    return Path(tempfile.gettempdir()) / f"{APP_ID}-azuriranje"


def _file_name(info: UpdateInfo) -> str:
    name = Path(urllib.parse.unquote(urllib.parse.urlsplit(info.url).path)).name
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    if not name.lower().endswith(".exe"):
        name = f"{APP_ID}-setup-{info.version}.exe"
    return name


def sha256_of(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def _cancelled(cancel) -> bool:
    if cancel is None:
        return False
    return bool(cancel.is_set() if hasattr(cancel, "is_set") else cancel())


def _remove(path: Path):
    try:
        path.unlink(missing_ok=True)
    except OSError:
        log.info("Ne mogu da obrišem %s", path)


def download(info: UpdateInfo, progress=None, cancel=None, dest_dir: Path | None = None) -> Path:
    """Preuzmi setup u %TEMP% i proveri SHA-256. progress(primljeno, ukupno|None); cancel je
    threading.Event ili funkcija koja vraća True. Pogrešan heš ili prekid: fajl se briše, UpdateError."""
    folder = Path(dest_dir) if dest_dir else download_dir()
    folder.mkdir(parents=True, exist_ok=True)
    final = folder / _file_name(info)
    if final.exists():
        if sha256_of(final) == info.sha256:   # već preuzeto ranije
            if progress:
                size = final.stat().st_size
                progress(size, size)
            return final
        _remove(final)
    part = final.with_name(final.name + ".part")
    h = hashlib.sha256()
    done = 0
    try:
        with _open(info.url, DOWNLOAD_TIMEOUT) as r, open(part, "wb") as out:
            try:
                total = int(r.headers.get("Content-Length") or 0) or None
            except ValueError:
                total = None
            if total and total > MAX_DOWNLOAD:
                raise UpdateError(t("Fajl za ažuriranje je prevelik."))
            if progress:
                progress(0, total)
            while True:
                if _cancelled(cancel):
                    raise UpdateCancelled(t("Preuzimanje je otkazano."))
                block = r.read(CHUNK)
                if not block:
                    break
                done += len(block)
                if done > MAX_DOWNLOAD:
                    raise UpdateError(t("Fajl za ažuriranje je prevelik."))
                h.update(block)
                out.write(block)
                if progress:
                    progress(done, total)
        if total and done != total:
            raise UpdateError(t("Preuzimanje je prekinuto pre kraja. Pokušaj ponovo."))
        if h.hexdigest() != info.sha256:
            raise UpdateError(t("Preuzeti fajl nije ispravan (SHA-256 se ne poklapa) i obrisan je."))
        os.replace(part, final)
    except UpdateError:
        _remove(part)
        raise
    except Exception as e:
        _remove(part)
        log.info("Preuzimanje ažuriranja nije uspelo: %s", e)
        raise _net_error(e) from None
    log.info("Ažuriranje preuzeto: %s (%d B)", final, done)
    return final


def cleanup_downloads(keep: Path | None = None):
    """Obriši stare preuzete instalere (onaj koji još radi Windows ne da da se obriše, to je u redu)."""
    folder = download_dir()
    if not folder.is_dir():
        return
    for p in folder.iterdir():
        if p.is_file() and p != keep and p.suffix.lower() in (".exe", ".part"):
            _remove(p)


# ---------------------------------------------------------------- instalacija

def current_arch() -> str:
    """arm64 ili x64: za koju arhitekturu je napravljena ova aplikacija."""
    import sysconfig

    return "arm64" if sysconfig.get_platform().endswith("arm64") else "x64"


def authenticode(path: Path) -> tuple[str, str]:
    """(stanje, izdavač) Authenticode potpisa: ("Valid", "CN=…") ili ("NotSigned", "")."""
    lit = str(path).replace("'", "''")
    script = (f"$s = Get-AuthenticodeSignature -LiteralPath '{lit}'; "
              "Write-Output ($s.Status.ToString() + '|' + $(if ($s.SignerCertificate) {$s.SignerCertificate.Subject} else {''}))")
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                             capture_output=True, text=True, timeout=30, creationflags=0x08000000).stdout.strip()
    except (OSError, subprocess.TimeoutExpired):
        return "Unknown", ""
    status, _, subject = out.partition("|")
    return status or "Unknown", subject


def check_signature(installer: Path, app_exe: Path | None = None):
    """Potpisana aplikacija prima samo instaler potpisan istim izdavačem (pored SHA-256).
    Nepotpisana (razvojna) verzija proverava samo SHA-256."""
    app_exe = app_exe or (Path(sys.executable) if getattr(sys, "frozen", False) else None)
    if app_exe is None:
        return
    status, subject = authenticode(app_exe)
    if status != "Valid":
        return
    st2, subj2 = authenticode(installer)
    if st2 != "Valid" or subj2 != subject:
        raise UpdateError(t("Instaler za ažuriranje nije potpisan istim izdavačem kao aplikacija i neće biti pokrenut."))


def install_log() -> Path:
    return download_dir() / "setup-dnevnik.txt"


def install_command(path: Path) -> list[str]:
    """Ugovor sa instalerom (#06): tiho, pa ponovo pokreni aplikaciju."""
    return [str(path), "--tiho", "--pokreni", "--dnevnik", str(install_log())]


def install(path: Path, sha256: str | None = None, quit_app=None, runner=None):
    """Pokreni setup odvojeno od aplikacije pa zatvori aplikaciju (quit_app, npr. App._on_close).
    Setup čeka da se aplikacija zatvori (WM_CLOSE, posle 10 s na silu), instalira i ponovo je pokrene.
    runner je zamena za subprocess.Popen (testovi)."""
    path = Path(path)
    if not path.is_file():
        raise UpdateError(t("Instaler nije pronađen: {path}", path=path))
    if sha256 and sha256_of(path) != sha256.lower():
        _remove(path)
        raise UpdateError(t("Preuzeti fajl nije ispravan (SHA-256 se ne poklapa) i obrisan je."))
    check_signature(path)
    cmd = install_command(path)
    install_log().parent.mkdir(parents=True, exist_ok=True)
    try:
        proc = (runner or subprocess.Popen)(cmd, creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP,
                                            close_fds=True, cwd=str(path.parent))
    except OSError as e:
        raise UpdateError(t("Instaler ne može da se pokrene: {err}", err=e)) from None
    log.info("Pokrenut instaler: %s", cmd)
    if quit_app:
        quit_app()
    return proc


def mark_install_result_seen():
    """Posle prikaza ishoda: red bez OK/GREŠKA, pa last_install_result vraća None."""
    try:
        with open(install_log(), "a", encoding="utf-8") as f:
            f.write(time.strftime("%Y-%m-%d %H:%M:%S") + " aplikacija PRIKAZANO\n")
    except OSError:
        pass


def last_install_result() -> tuple[str, str] | None:
    """Poslednji red dnevnika setup-a: ('OK'|'GREŠKA', ostatak) ili None."""
    try:
        lines = [ln for ln in install_log().read_text(encoding="utf-8", errors="replace").splitlines() if ln.strip()]
    except OSError:
        return None
    if not lines:
        return None
    m = re.search(r"\b(OK|GREŠKA)\b\s*(.*)$", lines[-1])
    return (m.group(1), m.group(2).strip()) if m else None
