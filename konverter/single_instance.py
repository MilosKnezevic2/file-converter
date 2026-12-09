"""Jedna instanca aplikacije.

Explorer za višestruki izbor pokreće po jedan proces za svaki fajl. Prvi proces
(vlasnik imenovanog mutex-a) sluša na 127.0.0.1, a port i tajni token upisuje u
%APPDATA%\\Konverter\\instanca.json. Ostali mu pošalju svoje argumente i izađu.
Prvi ih skuplja dok ne prođe ~400 ms bez novih pa ih preda aplikaciji odjednom.

    if not single_instance.acquire_or_forward(sys.argv[1:]):
        return                                   # predato prozoru koji već radi
    single_instance.start_listener(lambda batch: app.events.put(("forwarded", batch)))

Povratni poziv stiže iz pozadinskog thread-a (u Tk-u ga prebaci kroz queue).
"""

from __future__ import annotations

import atexit
import ctypes
import json
import os
import secrets
import socket
import threading
import time
from ctypes import wintypes
from pathlib import Path
from typing import Callable, NamedTuple

from applog import log
from version import APP_ID

STATE_DIR = Path(os.environ.get("APPDATA", Path.home())) / "Konverter"
QUIET_MS = 400
MAX_MESSAGE = 1 << 20
ERROR_ALREADY_EXISTS = 183


class Forwarded(NamedTuple):
    argv: list[str]
    cwd: str
    pid: int


_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
_kernel32.CreateMutexW.restype = wintypes.HANDLE
_kernel32.CreateMutexW.argtypes = [wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR]
_kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
_kernel32.OpenProcess.restype = wintypes.HANDLE
_kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
_kernel32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]


class SingleInstance:
    def __init__(self, name: str = APP_ID, state_dir: Path | None = None):
        self.name = name
        self.port_file = Path(state_dir or STATE_DIR) / "instanca.json"
        self.mutex = None
        self.server: socket.socket | None = None
        self.token = ""
        self.thread: threading.Thread | None = None
        self.stopping = threading.Event()

    # ------------------------------------------------------------------ prvi ili prosleđivanje

    def acquire_or_forward(self, argv: list[str], timeout: float = 10.0) -> bool:
        """True: ovo je prva instanca (nastavi sa GUI-jem). False: argumenti su predati prvoj."""
        msg = {"argv": list(argv), "cwd": os.getcwd(), "pid": os.getpid()}
        deadline = time.monotonic() + timeout
        while True:
            first = self._try_own()
            if first is not False:  # True ili None (mutex nije mogao da se napravi: radi samostalno)
                return True
            if self._send(msg, max(1.0, deadline - time.monotonic())):
                return False
            if time.monotonic() >= deadline:
                log.info("Prva instanca se ne javlja; otvaram poseban prozor.")
                return True
            time.sleep(0.05)

    def _try_own(self) -> bool | None:
        """Pokušaj da postaneš prva instanca (i kad se prethodna u međuvremenu ugasila)."""
        ctypes.set_last_error(0)
        handle = _kernel32.CreateMutexW(None, False, f"Local\\{self.name}-jedna-instanca")
        if not handle:
            return None
        if ctypes.get_last_error() == ERROR_ALREADY_EXISTS:
            _kernel32.CloseHandle(handle)
            return False
        self.mutex = handle
        try:
            self._listen()
        except OSError:
            log.exception("Jedna instanca: ne mogu da slušam; drugi procesi će otvoriti svoje prozore")
        atexit.register(self.close)
        return True

    def _listen(self):
        srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        srv.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        srv.bind(("127.0.0.1", 0))
        srv.listen(64)  # veze čekaju u redu i pre nego što start_listener počne da ih prima
        self.server = srv
        self.token = secrets.token_hex(16)
        data = {"port": srv.getsockname()[1], "token": self.token, "pid": os.getpid()}
        self.port_file.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.port_file.with_name(f"{self.port_file.name}.{os.getpid()}.tmp")
        tmp.write_text(json.dumps(data), encoding="utf-8")
        # Ostali procesi baš tada mogu čitati stari fajl; Windows onda odbija zamenu (PermissionError).
        # Bez ponavljanja port ne bi bio upisan i svaki proces bi posle 10 s otvorio svoj prozor.
        for attempt in range(100):
            try:
                os.replace(tmp, self.port_file)
                break
            except PermissionError:
                if attempt == 99:
                    raise
                time.sleep(0.02)

    def _send(self, msg: dict, wait: float) -> bool:
        try:
            info = json.loads(self.port_file.read_text(encoding="utf-8"))
            port, token, pid = int(info["port"]), str(info["token"]), int(info["pid"])
        except (OSError, ValueError, KeyError, TypeError):
            return False  # prva instanca još nije upisala port
        if not _pid_alive(pid):
            return False  # fajl je ostao od ugašenog procesa; nova prva instanca ga tek upisuje
        try:
            ctypes.windll.user32.AllowSetForegroundWindow(pid)  # da prvi prozor sme da izađe u prvi plan
        except Exception:
            pass
        payload = json.dumps({**msg, "token": token}, ensure_ascii=False).encode("utf-8") + b"\n"
        try:
            s = socket.create_connection(("127.0.0.1", port), timeout=2)
        except OSError:
            return False  # port više ne sluša ili prvi proces još kreće
        with s:
            try:
                s.sendall(payload)
                s.shutdown(socket.SHUT_WR)
                s.settimeout(wait)
                return s.recv(16).startswith(b"OK")
            except socket.timeout:
                return True  # predato u red veze; prvi prozor se tek otvara pa ga prima kasnije
            except OSError:
                return False

    # ------------------------------------------------------------------ prijem

    def start_listener(self, callback: Callable[[list[Forwarded]], None], quiet_ms: int = QUIET_MS):
        if self.server is None or self.thread is not None:
            return
        self.thread = threading.Thread(target=self._serve, args=(callback, quiet_ms / 1000), daemon=True,
                                       name="jedna-instanca")
        self.thread.start()

    def _serve(self, callback, quiet: float):
        srv = self.server
        srv.settimeout(0.05)
        batch: list[Forwarded] = []
        last = 0.0
        while not self.stopping.is_set():
            try:
                conn, _ = srv.accept()
            except socket.timeout:
                conn = None
            except OSError:
                break  # zatvoren
            if conn is not None:
                fwd = self._receive(conn)
                if fwd is not None:
                    batch.append(fwd)
                    last = time.monotonic()
            if batch and time.monotonic() - last >= quiet:
                out, batch = batch, []
                try:
                    callback(out)
                except Exception:
                    log.exception("Greška pri obradi prosleđenih fajlova")

    def _receive(self, conn: socket.socket) -> Forwarded | None:
        with conn:
            conn.settimeout(2)
            chunks, size = [], 0
            try:
                while size <= MAX_MESSAGE:
                    part = conn.recv(65536)
                    if not part:
                        break
                    chunks.append(part)
                    size += len(part)
                msg = json.loads(b"".join(chunks).decode("utf-8"))
                if not secrets.compare_digest(str(msg.get("token", "")), self.token):
                    return None
                argv = [str(a) for a in msg.get("argv", [])]
                fwd = Forwarded(argv, str(msg.get("cwd", "")), int(msg.get("pid", 0)))
                conn.sendall(b"OK\n")
                return fwd
            except (OSError, ValueError, AttributeError, TypeError):
                return None

    def close(self):
        self.stopping.set()
        if self.server is not None:
            try:
                self.server.close()
            except OSError:
                pass
            try:  # brišemo port-fajl samo ako je još naš
                if json.loads(self.port_file.read_text(encoding="utf-8")).get("pid") == os.getpid():
                    self.port_file.unlink()
            except (OSError, ValueError):
                pass
            self.server = None
        if self.thread is not None and self.thread is not threading.current_thread():
            self.thread.join(timeout=1)
        if self.mutex:
            _kernel32.CloseHandle(self.mutex)
            self.mutex = None


def _pid_alive(pid: int) -> bool:
    handle = _kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return False
    try:
        code = wintypes.DWORD()
        return bool(_kernel32.GetExitCodeProcess(handle, ctypes.byref(code))) and code.value == 259  # STILL_ACTIVE
    finally:
        _kernel32.CloseHandle(handle)


_default = SingleInstance()


def acquire_or_forward(argv: list[str]) -> bool:
    return _default.acquire_or_forward(argv)


def start_listener(callback: Callable[[list[Forwarded]], None]):
    _default.start_listener(callback)


def close():
    _default.close()
