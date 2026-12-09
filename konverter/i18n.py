"""Prevodi. Ključ je sam srpski tekst (kao gettext), pa kod ostaje čitljiv:

    from i18n import t, tn
    label.configure(text=t("Konvertuj"))
    t("Konvertujem {n} od {total}", n=2, total=5)
    tn(5, "{n} fajl", "{n} fajla", "{n} fajlova")      # 1 fajl / 2 fajla / 5 fajlova

Katalozi i18n_en / i18n_es / i18n_de .MESSAGES: {srpski tekst: prevod}. Za tn() je ključ
srpski oblik za jedninu, a prevod par (jednina, množina). Tekst bez prevoda ostaje
srpski. Podrazumevano je engleski; u podešavanjima se bira (ključ „jezik“:
sistem | en | sr | es | de) i menja se ponovnim pokretanjem prozora — vidi init().
"""

from __future__ import annotations

import importlib
import os
import sys
from pathlib import Path

SETTING_KEY = "jezik"
ENV_KEY = "KONVERTER_JEZIK"
SYSTEM, SR, EN, ES, DE = "sistem", "sr", "en", "es", "de"
CHOICES = (SYSTEM, EN, SR, ES, DE)
DEFAULT_CHOICE = EN        # bez izbora u podešavanjima: engleski
LOCKED: str | None = None  # jezik za sve bez izbora (None = bira se u podešavanjima)
LANGUAGES = (SR, EN, ES, DE)

_language = SR
_catalogs: dict[str, dict] = {SR: {}}


def _catalog(code: str) -> dict:
    if code not in _catalogs:
        try:
            if code == EN:  # običan import, da ga PyInstaller vidi i spakuje
                import i18n_en as mod
            elif code == ES:
                import i18n_es as mod
            elif code == DE:
                import i18n_de as mod
            else:
                mod = importlib.import_module(f"i18n_{code}")
            _catalogs[code] = dict(mod.MESSAGES)
        except Exception:  # nema kataloga ili je pokvaren: ostaje srpski
            _catalogs[code] = {}
    return _catalogs[code]


def _format(out: str, fallback: str, fmt: dict) -> str:
    if not fmt:
        return out
    try:
        return out.format(**fmt)
    except (KeyError, IndexError, ValueError):  # loš prevod ne sme da obori aplikaciju
        return fallback.format(**fmt)


def t(text: str, **fmt) -> str:
    out = _catalog(_language).get(text, text)
    if not isinstance(out, str):  # ključ za tn() pozvan preko t(): uzmi jedninu
        out = out[0]
    return _format(out, text, fmt)


def plural_form(n: int, code: str | None = None) -> int:
    """Indeks oblika: srpski 0 = 1, 21, 101 … / 1 = 2–4, 22–24 … / 2 = ostalo;
    engleski 0 = tačno 1 / 1 = ostalo."""
    n = abs(int(n))
    if (code or _language) == SR:
        if n % 10 == 1 and n % 100 != 11:
            return 0
        if 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14:
            return 1
        return 2
    return 0 if n == 1 else 1


def tn(n: int, one: str, few: str, many: str, **fmt) -> str:
    """Tekst sa brojem u pravilnom obliku. U formatu je uvek dostupno {n}."""
    fmt.setdefault("n", n)
    forms = (one, few, many)
    srb = forms[plural_form(n, SR)]
    out = _catalog(_language).get(one) if _language != SR else None
    if out is None:
        return _format(srb, srb, fmt)
    if isinstance(out, str):
        out = (out, out)
    return _format(out[min(plural_form(n, EN), len(out) - 1)], srb, fmt)


def set_language(code: str):
    global _language
    _language = code if code in LANGUAGES else resolve(code)


def language() -> str:
    return _language


# ---------------------------------------------------------------- izbor jezika

def language_for_langid(langid: int) -> str:
    """Srpski, hrvatski, bosanski i crnogorski (sr-ME) imaju isti primarni jezik 0x1A -> sr;
    španski 0x0A -> es, nemački 0x07 -> de; ostalo -> en."""
    return {0x1A: SR, 0x0A: ES, 0x07: DE}.get(langid & 0x3FF, EN)


def system_language() -> str:
    """Jezik Windows interfejsa (GetUserDefaultUILanguage)."""
    try:
        import ctypes

        return language_for_langid(ctypes.windll.kernel32.GetUserDefaultUILanguage())
    except Exception:
        return EN


def resolve(choice: str | None) -> str:
    return choice if choice in LANGUAGES else system_language()


def choice_from(settings: dict | None) -> str:
    c = (settings or {}).get(SETTING_KEY)
    return c if c in CHOICES else DEFAULT_CHOICE


def init(settings: dict | None = None) -> str:
    """Postavi jezik iz podešavanja (pre pravljenja prozora). Vraća aktivni jezik.
    Promenljiva okruženja KONVERTER_JEZIK=sr|en ima prednost (za testove)."""
    forced = os.environ.get(ENV_KEY, "").strip().lower()
    if forced in LANGUAGES:
        set_language(forced)
        return _language
    if LOCKED:
        set_language(LOCKED)
        return _language
    if settings is None:
        try:
            from ui_common import load_settings

            settings = load_settings()
        except Exception:
            settings = {}
    set_language(resolve(choice_from(settings)))
    return _language


def save_choice(choice: str):
    """Upiši izbor u podešavanja, ne dirajući ostale ključeve."""
    from ui_common import load_settings, save_settings

    s = load_settings()
    s[SETTING_KEY] = choice if choice in CHOICES else DEFAULT_CHOICE
    save_settings(s)


def choice_labels() -> list[tuple[str, str]]:
    """Opcije za Segmented/meni. Ime jezika je uvek na tom jeziku."""
    return [(EN, "English"), (SR, "Srpski"), (ES, "Español"), (DE, "Deutsch"), (SYSTEM, t("Kao sistem"))]


def relaunch_command(script: str | Path, args: list[str] | tuple = ()) -> list[str]:
    """Komanda za ponovno pokretanje aplikacije (posle promene jezika)."""
    if getattr(sys, "frozen", False):
        return [sys.executable, *map(str, args)]
    exe = Path(sys.executable)
    windowed = exe.with_name("pythonw.exe")
    return [str(windowed if windowed.exists() else exe), str(Path(script).resolve()), *map(str, args)]
