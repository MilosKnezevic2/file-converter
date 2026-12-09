"""Prijava e-mailom: lista korisnika aplikacije u autorovoj Google tabeli (Apps Script web app).

    if account.required() and not account.signed_in():   # zvanična (zapakovana) aplikacija
        account.register("Ana Petrović", "ana@primer.rs")  # AccountError sa porukom za korisnika
    account.heartbeat_if_due()                            # jednom dnevno: „poslednji put korišćeno“
    account.delete_my_data()                              # briše red ove instalacije iz tabele

Šalje se samo: ime, e-mail, nasumični ID instalacije, verzija, arhitektura (arm64/x64) i jezik interfejsa
(vidi PRIVACY.md). Bez uspešne prijave zapakovana aplikacija ne radi; iz izvornog koda prijava nije
potrebna (KONVERTER_PRIJAVA=1 je uključuje, KONVERTER_BEZ_PRIJAVE=1 isključuje — testovi).
Skript na strani tabele: tools\\korisnici_apps_script.gs. Sve ide kroz urllib, samo https.
"""

from __future__ import annotations

import json
import os
import re
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid

from i18n import t
from version import APP_ID, __version__

# Web app adresa Apps Script-a (Deploy → Web app); javna je, kao i u svakoj aplikaciji koja šalje podatke
ENDPOINT = "https://script.google.com/macros/s/AKfycbw_nroeDEzDpsRv36o2UqlkOKI7SK1-Dt2GPO-MWdoiS21Cam9tKPygk6VEhZwcn6WK/exec"
PRIVACY_URL = "https://github.com/MilosKnezevic2/file-converter/blob/main/PRIVACY.md"
KEY_EMAIL = "korisnik_email"
KEY_NAME = "korisnik_ime"
KEY_ID = "korisnik_id"
KEY_SINCE = "korisnik_prijava"
KEY_SEEN = "korisnik_javljanje"
HEARTBEAT = 24 * 3600
TIMEOUT = 20
_EMAIL = re.compile(r"^[A-Za-z0-9._%+'-]+@[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?"
                    r"(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+$")


class AccountError(Exception):
    """Greška sa porukom za korisnika."""


def required() -> bool:
    if os.environ.get("KONVERTER_BEZ_PRIJAVE") == "1":
        return False
    if os.environ.get("KONVERTER_PRIJAVA") == "1":
        return True
    return bool(getattr(sys, "frozen", False))


def endpoint() -> str:
    return os.environ.get("KONVERTER_PRIJAVA_URL") or ENDPOINT


def _settings() -> dict:
    from ui_common import load_settings

    return load_settings()


def _store(**values) -> None:
    from ui_common import load_settings, save_settings

    s = load_settings()
    for k, v in values.items():
        if v is None:
            s.pop(k, None)
        else:
            s[k] = v
    save_settings(s)


def signed_in(settings: dict | None = None) -> bool:
    """Prijavljen = ime, e-mail i ID instalacije (prijava bez imena, iz 1.6.0, traži se ponovo)."""
    s = settings if settings is not None else _settings()
    return bool(s.get(KEY_EMAIL)) and bool(s.get(KEY_ID)) and bool(s.get(KEY_NAME))


def name(settings: dict | None = None) -> str:
    return str((settings if settings is not None else _settings()).get(KEY_NAME) or "")


def normalize_name(value: str) -> str:
    return " ".join((value or "").split())[:100]


def valid_name(value: str) -> bool:
    n = normalize_name(value)
    return len(n) >= 2 and any(ch.isalpha() for ch in n) and not any(ord(ch) < 32 for ch in n)


def email(settings: dict | None = None) -> str:
    return str((settings if settings is not None else _settings()).get(KEY_EMAIL) or "")


def normalize(address: str) -> str:
    return (address or "").strip().lower()


def valid_email(address: str) -> bool:
    a = normalize(address)
    return 3 <= len(a) <= 254 and bool(_EMAIL.match(a)) and len(a.split("@")[0]) <= 64


def _arch() -> str:
    try:
        import updater

        return updater.current_arch()
    except Exception:
        return ""


def _language() -> str:
    try:
        import i18n

        return i18n.language()
    except Exception:
        return ""


def _post(payload: dict, timeout: float = TIMEOUT) -> dict:
    """POST JSON na web app; Apps Script odgovara preusmerenjem (302) na stranu sa rezultatom,
    koju urllib otvara GET-om. Vraća JSON odgovor; greška mreže ili servera -> AccountError."""
    url = endpoint()
    if not url:
        raise AccountError(t("Prijava trenutno nije dostupna (adresa servera nije podešena)."))
    p = urllib.parse.urlsplit(url)
    if p.scheme != "https" and p.hostname not in ("127.0.0.1", "localhost"):
        raise AccountError(t("Prijava trenutno nije dostupna (adresa servera nije podešena)."))
    body = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Content-Type": "application/json",
                                          "User-Agent": f"{APP_ID}/{__version__}"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            raw = r.read(64 * 1024)
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise AccountError(t("Server za prijavu nije dostupan. Proveri internet vezu i pokušaj ponovo.")) from e
    try:
        data = json.loads(raw.decode("utf-8"))
    except ValueError as e:
        raise AccountError(t("Server za prijavu je vratio neočekivan odgovor. Pokušaj ponovo malo kasnije.")) from e
    if not data.get("ok"):
        if data.get("error") == "email":
            raise AccountError(t("E-mail adresa nije ispravna."))
        raise AccountError(t("Server za prijavu je vratio neočekivan odgovor. Pokušaj ponovo malo kasnije."))
    return data


def _payload(action: str, address: str, install_id: str, full_name: str = "") -> dict:
    return {"action": action, "name": full_name, "email": address, "install_id": install_id, "app": APP_ID,
            "version": __version__, "arch": _arch(), "lang": _language()}


def register(full_name: str, address: str, timeout: float = TIMEOUT) -> None:
    """Prijava: upiše ime i e-mail u tabelu i zapamti ih u podešavanjima (tek posle uspeha)."""
    n = normalize_name(full_name)
    if not valid_name(n):
        raise AccountError(t("Upiši svoje ime i prezime."))
    a = normalize(address)
    if not valid_email(a):
        raise AccountError(t("E-mail adresa nije ispravna."))
    install_id = str(_settings().get(KEY_ID) or uuid.uuid4())
    _post(_payload("register", a, install_id, n), timeout)
    now = time.time()
    _store(**{KEY_NAME: n, KEY_EMAIL: a, KEY_ID: install_id, KEY_SINCE: now, KEY_SEEN: now})


def heartbeat_if_due(now: float | None = None) -> bool:
    """Jednom dnevno javi „poslednji put korišćeno“ i verziju; tiho, u pozadini. True = poslato."""
    s = _settings()
    if not signed_in(s) or not endpoint():
        return False
    now = time.time() if now is None else now
    try:
        if now - float(s.get(KEY_SEEN) or 0) < HEARTBEAT:
            return False
    except (TypeError, ValueError):
        pass
    try:
        _post(_payload("heartbeat", s[KEY_EMAIL], s[KEY_ID], s.get(KEY_NAME) or ""))
    except AccountError:
        return False
    _store(**{KEY_SEEN: now})
    return True


def start_heartbeat() -> None:
    threading.Thread(target=heartbeat_if_due, name="prijava-javljanje", daemon=True).start()


def delete_my_data() -> None:
    """Obriši red ove instalacije iz tabele, pa i prijavu iz podešavanja."""
    s = _settings()
    if s.get(KEY_EMAIL) and s.get(KEY_ID):
        _post(_payload("delete", s[KEY_EMAIL], s[KEY_ID]))
    _store(**{KEY_NAME: None, KEY_EMAIL: None, KEY_ID: None, KEY_SINCE: None, KEY_SEEN: None})
