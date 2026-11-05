"""Desni klik u Exploreru: „Konvertuj“ → „u Word“ / „u PDF“…

Upisuje se samo u HKCU (bez administratorskih prava):

    HKCU\\Software\\Classes\\SystemFileAssociations\\.pdf\\shell\\KonverterFajlova
        MUIVerb = Konvertuj, Icon = <exe>, SubCommands = "" (podmeni je u podključu shell)
        shell\\01_docx  MUIVerb = u Word   command\\(default) = "<exe>" --u docx --odmah "%1"
        …

Na Windows 11 ovo je klasični meni, pa se vidi pod „Prikaži više opcija“ (Shift+F10).
Novi (kompaktni) meni prima samo IExplorerCommand iz aplikacije sa identitetom paketa
(MSIX ili potpisan „sparse“ paket), pa ga bez takvog paketa nije moguće dobiti.
Koren ključa je parametar da bi testovi radili pod HKCU\\Software\\KonverterFajlovaTest.
"""

from __future__ import annotations

import ctypes
import sys
import winreg
from pathlib import Path

import converter as cv
from i18n import t

CLASSES_ROOT = r"Software\Classes"
VERB = "KonverterFajlova"


def _menus(extra_pdf_sources=()) -> dict[str, list[tuple[str, str, str]]]:
    """ekstenzija -> [(ime podključa, tekst stavke, cilj za --u)]; tekstovi idu kroz t() pri registraciji."""
    from_pdf = [("01_docx", t("u Word"), "docx"), ("02_pptx", t("u PowerPoint"), "pptx"),
                ("03_xlsx", t("u Excel"), "xlsx"), ("04_png", t("u slike (PNG)"), "png")]
    to_pdf = [("01_pdf", t("u PDF"), "pdf")]
    menus = {ext: from_pdf for ext in sorted(cv.PDF_EXT)}
    office = cv.WORD_EXT | cv.PPT_EXT | cv.EXCEL_EXT
    menus.update({ext: to_pdf for ext in sorted(office | {e.lower() for e in extra_pdf_sources})})
    return menus


def default_launcher() -> tuple[str, list[str], str]:
    """(program, argumenti pre naših, ikonica) za aplikaciju koja upravo radi."""
    if getattr(sys, "frozen", False):
        return sys.executable, [], f"{sys.executable},0"
    here = Path(__file__).resolve().parent
    exe = Path(sys.executable)
    pythonw = exe.with_name("pythonw.exe")
    return str(pythonw if pythonw.exists() else exe), [str(here / "app.pyw")], str(here / "ikona.ico")


def command_line(exe: str, target: str, prefix_args: list[str] | None = None) -> str:
    parts = [exe, *(prefix_args or [])]
    return " ".join(f'"{p}"' for p in parts) + f' --u {target} --odmah "%1"'


def register(exe_path: str | None = None, root_key: str = CLASSES_ROOT, *, prefix_args: list[str] | None = None,
             icon: str | None = None, extra_pdf_sources=(), hive=winreg.HKEY_CURRENT_USER) -> list[str]:
    """Upisuje meni za sve podržane ekstenzije; vraća spisak upisanih ključeva verba.
    extra_pdf_sources: dodatne ekstenzije koje dobijaju „u PDF“ (npr. slike)."""
    if exe_path is None:
        exe_path, default_prefix, default_icon = default_launcher()
        prefix_args = default_prefix if prefix_args is None else prefix_args
        icon = icon or default_icon
    icon = icon or f"{exe_path},0"
    _unregister(hive, root_key)  # stari meni (i ekstenzije koje više ne podržavamo) ne sme da ostane
    written = []
    for ext, items in _menus(extra_pdf_sources).items():
        base = rf"{root_key}\SystemFileAssociations\{ext}\shell\{VERB}"
        with winreg.CreateKeyEx(hive, base, 0, winreg.KEY_WRITE) as k:
            winreg.SetValueEx(k, "MUIVerb", 0, winreg.REG_SZ, t("Konvertuj"))
            winreg.SetValueEx(k, "Icon", 0, winreg.REG_SZ, icon)
            winreg.SetValueEx(k, "SubCommands", 0, winreg.REG_SZ, "")
            winreg.SetValueEx(k, "MultiSelectModel", 0, winreg.REG_SZ, "Player")  # bez granice od 15 fajlova
        for name, label, target in items:
            sub = rf"{base}\shell\{name}"
            with winreg.CreateKeyEx(hive, sub, 0, winreg.KEY_WRITE) as k:
                winreg.SetValueEx(k, "MUIVerb", 0, winreg.REG_SZ, label)
                winreg.SetValueEx(k, "MultiSelectModel", 0, winreg.REG_SZ, "Player")
            with winreg.CreateKeyEx(hive, rf"{sub}\command", 0, winreg.KEY_WRITE) as k:
                winreg.SetValueEx(k, "", 0, winreg.REG_SZ, command_line(exe_path, target, prefix_args))
        written.append(base)
    _notify(root_key)
    return written


def unregister(root_key: str = CLASSES_ROOT, *, hive=winreg.HKEY_CURRENT_USER) -> int:
    """Briše naš verb sa svih ekstenzija; ključeve SystemFileAssociations\\<ext>\\shell ostavlja
    (dele ih i drugi programi). Vraća broj obrisanih menija."""
    removed = _unregister(hive, root_key)
    _notify(root_key)
    return removed


def _unregister(hive, root_key: str) -> int:
    sfa = rf"{root_key}\SystemFileAssociations"
    try:
        with winreg.OpenKey(hive, sfa) as k:
            exts = []
            while True:
                try:
                    exts.append(winreg.EnumKey(k, len(exts)))
                except OSError:
                    break
    except FileNotFoundError:
        return 0
    return sum(_delete_tree(hive, rf"{sfa}\{ext}\shell\{VERB}") for ext in exts)


def is_registered(root_key: str = CLASSES_ROOT, *, hive=winreg.HKEY_CURRENT_USER) -> bool:
    try:
        winreg.CloseKey(winreg.OpenKey(hive, rf"{root_key}\SystemFileAssociations\.pdf\shell\{VERB}"))
        return True
    except OSError:
        return False


def _delete_tree(hive, path: str) -> int:
    try:
        key = winreg.OpenKey(hive, path, 0, winreg.KEY_READ | winreg.KEY_WRITE)
    except FileNotFoundError:
        return 0
    with key:
        while True:
            try:
                child = winreg.EnumKey(key, 0)
            except OSError:
                break
            _delete_tree(hive, rf"{path}\{child}")
    winreg.DeleteKey(hive, path)
    return 1


def _notify(root_key: str):
    """Explorer odmah osveži meni (samo za prave Classes, ne za test-ključ)."""
    if root_key.rstrip("\\").lower() == CLASSES_ROOT.lower():
        try:
            ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)  # SHCNE_ASSOCCHANGED
        except Exception:
            pass
