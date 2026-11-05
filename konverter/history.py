"""Istorija konverzija: jedan JSON zapis po redu u %APPDATA%\\Konverter\\istorija.jsonl.

    import history
    history.record(src, target, "done", result=dst, mode=ppt_mode, duration=3.2)   # iz bilo kog thread-a
    history.load(limit=100, status="error", period="7d", text="ugovor")             # najnoviji prvi
    history.remove(["a1b2c3d4e5f6"]); history.clear()

Zapis se samo dopisuje na kraj fajla (jedan write), pa prekid usred pisanja
pokvari najviše jedan red; oštećeni redovi se pri čitanju preskaču. Kad zapisa
bude znatno više od max_records, fajl se prepisuje sa poslednjih max_records.
Putanja može da se promeni promenljivom okruženja KONVERTER_ISTORIJA (za testove).
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import threading
import time
import unicodedata
import uuid
from datetime import datetime, timedelta
from pathlib import Path

from applog import log

HISTORY_FILE = Path(os.environ.get("KONVERTER_ISTORIJA") or
                    Path(os.environ.get("APPDATA", Path.home())) / "Konverter" / "istorija.jsonl")
MAX_RECORDS = 5000
MAX_ERROR_LEN = 2000
_TS_MAX = 4102444800      # 1. 1. 2100: ts van [0, _TS_MAX] je oštećen zapis

DONE, ERROR, CANCELLED = "done", "error", "cancelled"
STATUS_ALL, STATUS_OK, STATUS_ERROR = "all", "ok", "error"
PERIOD_ALL, PERIOD_TODAY, PERIOD_WEEK = "all", "today", "7d"

FIELDS = ("id", "ts", "time", "source", "result", "source_kind", "target", "mode", "status",
          "duration", "error", "source_size", "result_size")


class _Shared:
    """Stanje zajedničko za sve History objekte nad istim fajlom (jedna brava po fajlu)."""

    def __init__(self):
        self.lock = threading.RLock()
        self.count: int | None = None


_shared: dict[str, _Shared] = {}
_shared_lock = threading.Lock()


def _state(path: Path) -> _Shared:
    key = os.path.normcase(os.path.abspath(path))
    with _shared_lock:
        return _shared.setdefault(key, _Shared())


def _long(path: str | Path) -> str:
    p = os.path.abspath(str(path))
    if len(p) < 248 or p.startswith("\\\\?\\"):
        return p
    return "\\\\?\\UNC\\" + p[2:] if p.startswith("\\\\") else "\\\\?\\" + p


def exists(path: str | Path | None) -> bool:
    """Postoji li fajl (radi i sa putanjama dužim od 260 znakova)."""
    if not path:
        return False
    try:
        return os.path.exists(_long(path))
    except (OSError, ValueError):
        return False


def _size(path: str | Path | None) -> int | None:
    if not path:
        return None
    try:
        return os.path.getsize(_long(path))
    except (OSError, ValueError):
        return None


def fold(text: str) -> str:
    """Mala slova bez dijakritika, da „sasa“ nađe i „Saša“."""
    text = (text or "").lower().replace("đ", "dj")
    return "".join(c for c in unicodedata.normalize("NFKD", text) if not unicodedata.combining(c))


def _line_id(line: str) -> str:
    return "h" + hashlib.sha1(line.encode("utf-8", "replace")).hexdigest()[:11]


def _text(v) -> str | None:
    if v is None or v == "":
        return None
    if isinstance(v, (list, tuple)):
        return "\n".join(str(x) for x in v)
    return str(v)


def _sanitize(rec, line: str) -> dict | None:
    """Zapis sa ispravnim tipovima ili None ako ga ne vredi prikazati."""
    if not isinstance(rec, dict):
        return None
    ts = rec.get("ts", 0.0)
    if isinstance(ts, bool) or not isinstance(ts, (int, float)) or not math.isfinite(ts) or not 0 <= ts <= _TS_MAX:
        return None
    rec["ts"] = float(ts)
    rid = rec.get("id")
    rec["id"] = rid.strip() if isinstance(rid, str) and rid.strip() else _line_id(line)
    rec["id"] = "".join(c for c in rec["id"] if c.isprintable() and c not in " {}\\")[:64] or _line_id(line)
    for key in ("source", "result", "source_kind", "target", "mode", "error", "time"):
        val = _text(rec.get(key))
        if val is None:
            rec.pop(key, None)
        else:
            rec[key] = val
    rec["status"] = _text(rec.get("status")) or DONE
    for key in ("duration", "source_size", "result_size"):
        v = rec.get(key)
        if v is not None and (isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v) or v < 0):
            rec.pop(key, None)
    return rec


class History:
    def __init__(self, path: str | Path | None = None, max_records: int = MAX_RECORDS):
        self.path = Path(path) if path else HISTORY_FILE
        self.max_records = max(1, int(max_records))
        self._st = _state(self.path)

    # ------------------------------------------------------------------ pisanje

    def add(self, record: dict | None = None, **fields) -> dict:
        """Dopiše zapis i vrati ga sa popunjenim id/ts/time/veličinama. Baca OSError."""
        rec = self._normalize({**(record or {}), **fields})
        line = json.dumps(rec, ensure_ascii=False, separators=(",", ":")) + "\n"
        with self._st.lock:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            with open(self.path, "ab+") as f:
                if f.seek(0, os.SEEK_END):
                    f.seek(-1, os.SEEK_END)
                    if f.read(1) != b"\n":
                        line = "\n" + line  # prethodni upis je prekinut usred reda
                f.write(line.encode("utf-8"))
            if self._st.count is None:
                self._st.count = sum(1 for _ in self._raw_lines())
            else:
                self._st.count += 1
            if self._st.count > self.max_records + max(20, self.max_records // 20):
                self._trim()
        return rec

    def _normalize(self, rec: dict) -> dict:
        now = time.time()
        rec = {k: v for k, v in rec.items() if v is not None}
        ts = float(rec.get("ts") or now)
        out = {
            "id": str(rec.get("id") or uuid.uuid4().hex[:12]),
            "ts": round(ts, 3),
            "time": rec.get("time") or datetime.fromtimestamp(ts).isoformat(timespec="seconds"),
        }
        for key in ("source", "result"):
            if rec.get(key):
                out[key] = str(rec[key])
        for key in ("source_kind", "target", "mode"):
            if rec.get(key):
                out[key] = str(rec[key])
        out["status"] = str(rec.get("status") or DONE)
        if rec.get("duration") is not None:
            out["duration"] = round(max(0.0, float(rec["duration"])), 2)
        if rec.get("error"):
            out["error"] = str(rec["error"])[:MAX_ERROR_LEN]
        for key, path_key in (("source_size", "source"), ("result_size", "result")):
            size = rec[key] if key in rec else _size(out.get(path_key))
            if size is not None:
                out[key] = int(size)
        for k, v in rec.items():  # dodatna polja (npr. strane, lozinka: da/ne) se čuvaju kakva jesu
            if k not in out and k not in FIELDS:
                out[k] = v
        return out

    def _trim(self):
        recs = self._read_all()
        self._rewrite(recs[-self.max_records:])

    def _rewrite(self, recs: list[dict]):
        tmp = self.path.with_name(self.path.name + ".tmp")
        data = "".join(json.dumps(r, ensure_ascii=False, separators=(",", ":")) + "\n" for r in recs)
        tmp.write_text(data, encoding="utf-8")
        for attempt in range(10):
            try:
                os.replace(tmp, self.path)
                break
            except PermissionError:  # antivirus ili drugi proces baš čita fajl
                if attempt == 9:
                    tmp.unlink(missing_ok=True)
                    raise
                time.sleep(0.05)
        self._st.count = len(recs)

    def remove(self, ids) -> int:
        """Ukloni zapise sa datim id-jevima; vraća koliko je uklonjeno."""
        ids = set(ids)
        with self._st.lock:
            recs = self._read_all()
            keep = [r for r in recs if r["id"] not in ids]
            if len(keep) != len(recs):
                self._rewrite(keep)
            return len(recs) - len(keep)

    def clear(self):
        with self._st.lock:
            try:
                self.path.unlink()
            except FileNotFoundError:
                pass
            self._st.count = 0

    # ------------------------------------------------------------------ čitanje

    def _raw_lines(self):
        try:
            with open(self.path, "rb") as f:
                for raw in f:
                    if raw.strip():
                        yield raw
        except FileNotFoundError:
            return

    def _read_all(self) -> list[dict]:
        """Svi ispravni zapisi, od najstarijeg; oštećeni redovi se preskaču, a neispravne
        vrednosti popravljaju (prozor Istorija mora da se otvori i sa ručno izmenjenim fajlom)."""
        out = []
        seen: set[str] = set()
        with self._st.lock:
            for raw in self._raw_lines():
                line = raw.decode("utf-8", "replace").lstrip("\ufeff").strip()
                try:
                    rec = json.loads(line)
                except ValueError:
                    continue
                rec = _sanitize(rec, line)
                if rec is None:
                    continue
                rid, n = rec["id"], 2
                while rec["id"] in seen:  # dupli id (ili isti red dvaput): id mora biti jedinstven
                    rec["id"] = f"{rid}-{n}"
                    n += 1
                seen.add(rec["id"])
                out.append(rec)
            self._st.count = len(out)
        return out

    def load(self, limit: int | None = None, status: str = STATUS_ALL, period: str = PERIOD_ALL,
             text: str = "", now: float | None = None) -> list[dict]:
        """Zapisi od najnovijeg. status: all|ok|error; period: all|today|7d; text: deo imena, putanje ili greške."""
        since = _period_start(period, now)
        needle = fold(text.strip()) if text else ""
        out = []
        for rec in reversed(self._read_all()):
            if status == STATUS_OK and rec["status"] != DONE or status == STATUS_ERROR and rec["status"] != ERROR:
                continue
            if since is not None and rec["ts"] < since:
                continue
            if needle and needle not in _haystack(rec):
                continue
            out.append(rec)
        out.sort(key=lambda r: r["ts"], reverse=True)  # stabilno: isto vreme ostaje po redu upisa
        return out[:limit] if limit else out

    def search(self, text: str, limit: int | None = None) -> list[dict]:
        return self.load(limit=limit, text=text)

    def count(self, cached: bool = False) -> int:
        """Broj ispravnih zapisa; cached=True koristi broj iz poslednjeg čitanja (npr. odmah posle load())."""
        with self._st.lock:
            if cached and self._st.count is not None:
                return self._st.count
            return len(self._read_all())

    def signature(self) -> tuple:
        """Menja se kad se fajl promeni (za osvežavanje otvorenog prozora)."""
        try:
            st = os.stat(self.path)
            return st.st_size, st.st_mtime_ns
        except OSError:
            return 0, 0


def _haystack(rec: dict) -> str:
    parts = [rec.get("source", ""), rec.get("result", ""), rec.get("error", ""), rec.get("target", "")]
    return fold(" ".join(str(p) for p in parts))


def _period_start(period: str, now: float | None = None) -> float | None:
    if period not in (PERIOD_TODAY, PERIOD_WEEK):
        return None
    midnight = datetime.fromtimestamp(now if now is not None else time.time()).replace(
        hour=0, minute=0, second=0, microsecond=0)
    if period == PERIOD_WEEK:
        midnight -= timedelta(days=6)  # danas + prethodnih 6 dana
    return midnight.timestamp()


# ---------------------------------------------------------------------- podrazumevana istorija

_default: History | None = None


def default() -> History:
    global _default
    if _default is None or _default.path != HISTORY_FILE:
        _default = History(HISTORY_FILE)
    return _default


def record(source, target: str, status: str, result=None, mode: str | None = None,
           duration: float | None = None, error: str | None = None, source_kind: str | None = None,
           history: History | None = None, **extra) -> dict | None:
    """Zapiši jednu konverziju. Nikad ne baca izuzetak (istorija ne sme da obori konverziju)."""
    try:
        if source_kind is None:
            try:
                import converter
                source_kind = converter.kind_of(source)
            except Exception:
                source_kind = Path(str(source)).suffix.lower().lstrip(".") or None
        return (history or default()).add(source=source, result=result if status == DONE else None,
                                          target=target, mode=mode, status=status, duration=duration,
                                          error=error, source_kind=source_kind, **extra)
    except Exception:
        log.exception("Zapis u istoriju nije uspeo")
        return None


def add(rec: dict | None = None, **fields) -> dict:
    return default().add(rec, **fields)


def load(limit: int | None = None, status: str = STATUS_ALL, period: str = PERIOD_ALL, text: str = "") -> list[dict]:
    return default().load(limit, status, period, text)


def search(text: str, limit: int | None = None) -> list[dict]:
    return default().search(text, limit)


def remove(ids) -> int:
    return default().remove(ids)


def clear():
    default().clear()
