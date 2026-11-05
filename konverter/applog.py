"""Dnevnik aplikacije. Svi moduli pišu ovako:

    from applog import log
    log.info("Konvertujem %s", path)
    log.exception("Neuspela konverzija")   # unutar except bloka

Glavni program jednom, na početku:

    applog.setup_logging()                 # %APPDATA%\\Konverter\\logs\\konverter.log, 1 MB × 5
    applog.install_excepthooks()           # pre Tk-a: neuhvaćene greške u glavnom i ostalim thread-ovima
    applog.install_excepthooks(root)       # kad Tk postoji: i greške u Tk callback-ovima -> error_dialog

Bez setup_logging() poruke nigde ne idu (NullHandler), pa je uvoz uvek bezbedan.
"""

from __future__ import annotations

import ctypes
import logging
import os
import platform
import queue
import sys
import sysconfig
import threading
import time
import traceback
from logging.handlers import RotatingFileHandler
from pathlib import Path

log = logging.getLogger("konverter")
log.addHandler(logging.NullHandler())

LOG_DIR = Path(os.environ.get("APPDATA", Path.home())) / "Konverter" / "logs"
LOG_NAME = "konverter.log"
MAX_BYTES = 1024 * 1024
BACKUPS = 5
LEVEL_KEY = "dnevnik_nivo"                 # podešavanje: DEBUG | INFO | WARNING | ERROR
LEVEL_ENV = "KONVERTER_DNEVNIK_NIVO"       # ima prednost nad podešavanjem
LEVELS = ("DEBUG", "INFO", "WARNING", "ERROR")
FORMAT = "%(asctime)s.%(msecs)03d %(levelname)-7s [%(process)d %(threadName)s] %(module)s: %(message)s"
DATEFMT = "%Y-%m-%d %H:%M:%S"
RETRY_ROLLOVER = 30                        # sekundi do novog pokušaja rotacije kad je fajl zauzet

_state: dict = {"handler": None, "file": None}


class _Handler(RotatingFileHandler):
    """Rotacija koja ne pada kad drugi proces (pomoćni proces konverzije) drži fajl
    otvoren: Windows tada ne da preimenovanje, pa se piše dalje u isti fajl."""

    _retry_at = 0.0

    def shouldRollover(self, record):
        if time.monotonic() < self._retry_at:
            return False
        return super().shouldRollover(record)

    def doRollover(self):
        try:
            super().doRollover()
        except OSError:
            self._retry_at = time.monotonic() + RETRY_ROLLOVER
            if self.stream is None:
                self.stream = self._open()


def level_from_settings(settings: dict | None = None) -> int:
    name = os.environ.get(LEVEL_ENV, "").strip().upper()
    if name not in LEVELS:
        if settings is None:
            try:
                from ui_common import load_settings

                settings = load_settings()
            except Exception:
                settings = {}
        name = str(settings.get(LEVEL_KEY, "INFO")).upper()
    return logging.getLevelName(name) if name in LEVELS else logging.INFO


def setup_logging(dir: str | Path | None = None, level: int | str | None = None,
                  max_bytes: int = MAX_BYTES, backups: int = BACKUPS) -> Path | None:
    """Uključi dnevnik u fajl (može više puta: stari handler se zameni). Vraća putanju fajla."""
    shutdown_logging()
    directory = Path(dir) if dir else LOG_DIR
    try:
        directory.mkdir(parents=True, exist_ok=True)
    except OSError:  # nema prava u %APPDATA% (retko): piši u %TEMP%
        directory = Path(os.environ.get("TEMP", Path.home())) / "Konverter" / "logs"
        try:
            directory.mkdir(parents=True, exist_ok=True)
        except OSError:
            return None
    path = directory / LOG_NAME
    handler = _Handler(path, maxBytes=max_bytes, backupCount=backups, encoding="utf-8", delay=True)
    handler.setFormatter(logging.Formatter(FORMAT, DATEFMT))
    if isinstance(level, str):
        level = logging.getLevelName(level.upper()) if level.upper() in LEVELS else None
    log.setLevel(level if isinstance(level, int) else level_from_settings())
    log.addHandler(handler)
    warn = logging.getLogger("py.warnings")
    warn.addHandler(handler)
    warn.propagate = False
    logging.captureWarnings(True)
    _state.update(handler=handler, file=path)
    return path


def shutdown_logging():
    handler = _state["handler"]
    if handler is not None:
        log.removeHandler(handler)
        logging.getLogger("py.warnings").removeHandler(handler)
        handler.close()
    _state.update(handler=None, file=None)


def log_file() -> Path | None:
    return _state["file"]


def log_dir() -> Path:
    f = _state["file"]
    return f.parent if f else LOG_DIR


def open_log_folder():
    d = log_dir()
    d.mkdir(parents=True, exist_ok=True)
    os.startfile(d)


def _tail(path: Path, n: int) -> list[str]:
    try:
        with open(path, "rb") as f:
            f.seek(0, os.SEEK_END)
            size = f.tell()
            chunk = min(size, max(64 * 1024, n * 400))
            f.seek(size - chunk)
            data = f.read()
    except OSError:
        return []
    lines = data.decode("utf-8", errors="replace").splitlines()
    if chunk < size and lines:  # prvi red je verovatno odsečen
        lines = lines[1:]
    return lines[-n:] if n > 0 else []


def recent_lines(n: int = 50, path: str | Path | None = None) -> list[str]:
    """Poslednjih n linija dnevnika; ako je fajl upravo rotiran, dopuni iz .1, .2…"""
    handler = _state["handler"]
    if handler is not None and path is None:
        handler.flush()
    path = Path(path) if path else _state["file"]
    if path is None:
        return []
    lines = _tail(path, n)
    k = 1
    while len(lines) < n and k <= BACKUPS + 5:
        older = path.with_name(f"{path.name}.{k}")
        if not older.exists():
            break
        lines = _tail(older, n - len(lines)) + lines
        k += 1
    return lines


# ---------------------------------------------------------------- podaci o sistemu

def _reg(root, key: str, names: tuple[str, ...], view: int = 0) -> dict:
    import winreg

    out = {}
    try:
        with winreg.OpenKey(root, key, 0, winreg.KEY_READ | view) as k:
            for name in names:
                try:
                    out[name] = winreg.QueryValueEx(k, name)[0]
                except OSError:
                    pass
    except OSError:
        pass
    return out


def _windows() -> str:
    import winreg

    v = sys.getwindowsversion()
    r = _reg(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion",
             ("ProductName", "DisplayVersion", "UBR"))
    name = r.get("ProductName") or f"Windows {v.major}"
    if v.build >= 22000:  # Windows 11 u registru i dalje piše „Windows 10“
        name = name.replace("Windows 10", "Windows 11")
    build = f"{v.major}.{v.minor}.{v.build}" + (f".{r['UBR']}" if "UBR" in r else "")
    return f"{name} {r.get('DisplayVersion', '')} ({build})".replace("  ", " ")


def _arch() -> str:
    names = {0x014C: "x86", 0x8664: "x64", 0xAA64: "ARM64", 0x01C4: "ARM"}
    native = platform.machine()
    try:
        k32 = ctypes.windll.kernel32
        pm, nm = ctypes.c_ushort(), ctypes.c_ushort()
        if k32.IsWow64Process2(ctypes.c_void_p(k32.GetCurrentProcess()), ctypes.byref(pm), ctypes.byref(nm)):
            native = names.get(nm.value, hex(nm.value))
    except Exception:
        pass
    return f"{native}, Python {sysconfig.get_platform()}"


def office_version() -> str:
    """Iz registra, bez pokretanja Office-a. Prazno ako Office nije pronađen."""
    import winreg

    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        c2r = _reg(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                   ("VersionToReport", "Platform", "ProductReleaseIds"), view)
        if c2r.get("VersionToReport"):
            extra = ", ".join(str(c2r[k]) for k in ("Platform", "ProductReleaseIds") if c2r.get(k))
            return f"Click-to-Run {c2r['VersionToReport']}" + (f" ({extra})" if extra else "")
    cur = _reg(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CurVer", ("",))
    return str(cur.get("", ""))


def _locale_name(lcid: int | None = None) -> str:
    buf = ctypes.create_unicode_buffer(85)
    k32 = ctypes.windll.kernel32
    ok = k32.LCIDToLocaleName(lcid, buf, 85, 0) if lcid is not None else k32.GetUserDefaultLocaleName(buf, 85)
    return buf.value if ok else ""


def _language() -> str:
    parts = []
    try:
        import i18n

        parts.append(i18n.language())
    except Exception:
        pass
    try:
        ui = _locale_name(ctypes.windll.kernel32.GetUserDefaultUILanguage())
        parts.append(f"Windows {ui}, format {_locale_name()}")
    except Exception:
        pass
    return "; ".join(parts)


def _dpi(root=None) -> str:
    try:
        if root is not None and root.winfo_exists():
            dpi = round(root.winfo_fpixels("1i"))
        else:
            dpi = ctypes.windll.user32.GetDpiForSystem()
        user32 = ctypes.windll.user32
        user32.GetThreadDpiAwarenessContext.restype = ctypes.c_void_p
        aware = user32.GetAwarenessFromDpiAwarenessContext(ctypes.c_void_p(user32.GetThreadDpiAwarenessContext()))
        return f"{dpi} ({round(dpi / 96 * 100)} %), awareness {aware}"
    except Exception:
        return ""


def system_info(root=None) -> dict[str, str]:
    """Stabilni ključevi: app, windows, arch, python, office, language, dpi."""
    info = {}
    steps = {
        "app": lambda: _app_version(),
        "windows": _windows,
        "arch": _arch,
        "python": lambda: platform.python_version() + (" (frozen)" if getattr(sys, "frozen", False) else ""),
        "office": office_version,
        "language": _language,
        "dpi": lambda: _dpi(root),
    }
    for key, fn in steps.items():
        try:
            info[key] = str(fn() or "")
        except Exception as e:  # podaci za dijagnostiku ne smeju da izazovu novu grešku
            info[key] = f"? ({e.__class__.__name__})"
    return info


def _app_version() -> str:
    from version import APP_NAME, __version__

    return f"{APP_NAME} {__version__}"


def format_exception(exc=None) -> str:
    """Traceback iz izuzetka ili (tip, vrednost, tb); prazno ako ga nema."""
    if exc is None:
        return ""
    if isinstance(exc, tuple):
        return "".join(traceback.format_exception(*exc)).rstrip()
    return "".join(traceback.format_exception(type(exc), exc, exc.__traceback__)).rstrip()


# ---------------------------------------------------------------- neuhvaćene greške

_hooks: dict = {"installed": False, "root": None, "show": True, "queue": queue.Queue(), "open": None,
                "last": ("", 0.0), "prev_sys": None, "prev_thread": None, "count": 0, "poll": None}
REPEAT_QUIET = 3.0   # ista greška ponovo u ovom roku se samo beleži, bez novog dijaloga


def install_excepthooks(root=None, show=True):
    """sys.excepthook + threading.excepthook (jednom) i, ako je dat root, Tk
    report_callback_exception. show: True = error_dialog, False = samo dnevnik,
    funkcija(parent, message, exc) = sopstveni prikaz."""
    if not _hooks["installed"]:
        _hooks.update(installed=True, prev_sys=sys.excepthook, prev_thread=threading.excepthook)
        sys.excepthook = _sys_hook
        threading.excepthook = _thread_hook
    _hooks["show"] = show
    if root is not None:
        _hooks["root"] = root
        root.report_callback_exception = _tk_hook
        if _hooks["poll"] is None:
            _hooks["poll"] = root.after(200, _drain)


def uninstall_excepthooks():
    if _hooks["installed"]:
        sys.excepthook, threading.excepthook = _hooks["prev_sys"], _hooks["prev_thread"]
    root, poll = _hooks["root"], _hooks["poll"]
    if root is not None:
        try:
            del root.report_callback_exception
            if poll:
                root.after_cancel(poll)
        except Exception:
            pass
    _hooks.update(installed=False, root=None, poll=None, open=None)


def _sys_hook(etype, value, tb):
    if issubclass(etype, KeyboardInterrupt):
        return _hooks["prev_sys"](etype, value, tb)
    _hooks["count"] += 1
    log.critical("Neuhvaćena greška, aplikacija se zatvara", exc_info=(etype, value, tb))
    if sys.stderr is not None:
        _hooks["prev_sys"](etype, value, tb)
    if threading.current_thread() is threading.main_thread():
        _display(value, wait=True)


def _thread_hook(args):
    if args.exc_type is SystemExit:
        return
    _hooks["count"] += 1
    name = args.thread.name if args.thread else "?"
    log.error("Neuhvaćena greška u thread-u %s", name,
              exc_info=(args.exc_type, args.exc_value, args.exc_traceback))
    if args.exc_value is not None:
        _hooks["queue"].put(args.exc_value)   # Tk sme samo glavni thread: prikazuje _drain


def _tk_hook(etype, value, tb):
    _hooks["count"] += 1
    log.error("Greška u Tk callback-u", exc_info=(etype, value, tb))
    if value is not None and value.__traceback__ is None:
        value = value.with_traceback(tb)
    _display(value)


def _drain():
    root = _hooks["root"]
    _hooks["poll"] = None
    try:
        while True:
            _display(_hooks["queue"].get_nowait())
    except queue.Empty:
        pass
    except Exception:
        log.exception("Prikaz greške nije uspeo")
    try:
        if root is not None and root is _hooks["root"] and root.winfo_exists():
            _hooks["poll"] = root.after(250, _drain)
    except Exception:
        pass


def _display(exc, wait: bool = False):
    show = _hooks["show"]
    if not show:
        return
    sig = f"{type(exc).__name__}: {exc}"[:300]
    last_sig, last_at = _hooks["last"]
    open_dlg = _hooks["open"]
    try:
        if open_dlg is not None and open_dlg.winfo_exists():
            return   # već je otvoren dijalog; ova greška je u dnevniku
    except Exception:
        pass
    if sig == last_sig and time.monotonic() - last_at < REPEAT_QUIET:
        return
    _hooks["last"] = (sig, time.monotonic())
    try:
        import error_dialog

        func = error_dialog.show_error if show is True else show
        root, own = _hooks["root"], None
        try:
            alive = root is not None and root.winfo_exists()
        except Exception:
            alive = False
        if not alive:   # greška pre Tk-a ili posle mainloop-a: privremeni skriveni root
            import tkinter as tk

            root = own = tk.Tk()
            root.withdraw()
            try:
                import ui_common

                ui_common.setup_display(root)
            except Exception:
                pass
            wait = True
        dlg = func(root, error_dialog.friendly_message(exc), exc=exc, **({"wait": wait} if show is True else {}))
        _hooks["open"] = dlg if hasattr(dlg, "winfo_exists") else None
        if own is not None:
            own.destroy()
    except Exception:
        log.exception("Prikaz greške nije uspeo")
        try:  # bar obična poruka, da greška ne prođe tiho
            from tkinter import messagebox

            from version import APP_NAME

            messagebox.showerror(APP_NAME, f"{type(exc).__name__}: {exc}")
        except Exception:
            pass
