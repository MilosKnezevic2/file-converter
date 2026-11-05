"""Prevodi. Ključ je sam srpski tekst (kao gettext), pa kod ostaje čitljiv:

    from i18n import t
    label.configure(text=t("Konvertuj"))
    t("Konvertujem {n} od {total}", n=2, total=5)

Za sada t() samo vraća srpski tekst; prevodi na engleski dolaze kasnije.
"""

from __future__ import annotations

_language = "sr"
_catalogs: dict[str, dict[str, str]] = {"sr": {}}


def t(text: str, **fmt) -> str:
    out = _catalogs.get(_language, {}).get(text, text)
    return out.format(**fmt) if fmt else out


def set_language(code: str):
    global _language
    _language = code


def language() -> str:
    return _language
