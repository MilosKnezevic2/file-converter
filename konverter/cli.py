"""Argumenti komandne linije.

    "File Converter.exe" --u docx --odmah "C:\\…\\ugovor.pdf"   (iz menija desnog klika)
    "File Converter.exe" a.pdf b.docx                          (prevučeno na prečicu, „Pošalji u“)
    "File Converter.exe" --registruj-meni | --odjavi-meni       (instaler)
    "File Converter.exe" --samotest <log> <docx|pptx|xlsx|pdf|images>[:režim] [--lozinka L]
                            [--strane "1-3"] [--spoji] fajl…    (provera zapakovane aplikacije)
    "File Converter.exe" --pozadina                             (pokretanje sa Windowsom, praćenje fascikli)
    "File Converter.exe" --istorija | --alati [pdf…] | --pregled original [rezultat]
    "File Converter.exe" --probna-greska tk|thread|glavni       (provera dnevnika i dijaloga greške)

Režim posle dvotačke: za xlsx „sheets|one|pick“, za pptx „editable|images“.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field
from pathlib import Path

import converter as cv
from i18n import t
from version import APP_NAME

IMAGE_TARGETS = ("png", "jpg")
TEST_ERROR_KINDS = ("tk", "thread", "glavni")
TARGETS = (cv.WORD, cv.PPT, cv.EXCEL, cv.PDF, *IMAGE_TARGETS)
PDF_TARGETS = (cv.WORD, cv.PPT, cv.EXCEL, *IMAGE_TARGETS)
_ALIASES = {"word": cv.WORD, "doc": cv.WORD, "ppt": cv.PPT, "powerpoint": cv.PPT, "excel": cv.EXCEL,
            "xls": cv.EXCEL, "jpeg": "jpg"}


class CliError(Exception):
    pass


@dataclass
class SelfTest:
    log: Path
    target: str
    files: list[str]
    mode: str | None = None          # „xlsx:one“ → one, „pptx:images“ → images
    password: str | None = None      # --lozinka: proba se za svaki šifrovan fajl, dijalog se ne otvara
    pages: str = ""                  # --strane
    merge: bool = False              # --spoji: sve slike u jedan PDF


@dataclass
class Options:
    target: str | None = None       # --u
    now: bool = False               # --odmah
    register_menu: bool = False     # --registruj-meni
    unregister_menu: bool = False   # --odjavi-meni
    selftest: SelfTest | None = None
    background: bool = False        # --pozadina: bez prozora, praćenje fascikli radi
    history: bool = False           # --istorija
    tools: bool = False             # --alati
    preview: bool = False           # --pregled
    test_error: str | None = None   # --probna-greska
    files: list[Path] = field(default_factory=list)

    @property
    def gui(self) -> bool:
        """Da li se otvara prozor (meni se registruje bez prozora)."""
        return not (self.register_menu or self.unregister_menu)

    def target_for(self, path: str | Path, pdf_target: str) -> str | None:
        """Cilj za jedan fajl: --u ako ima smisla za taj fajl, inače uobičajeno pravilo aplikacije."""
        kind = cv.kind_of(path)
        if kind is None:
            return None
        if self.target is None:
            return cv.target_for(path, pdf_target)
        if kind == cv.PDF:
            return self.target if self.target in PDF_TARGETS else None
        return cv.PDF if self.target == cv.PDF else None


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise CliError(t("Neispravan poziv programa: {m}", m=message))

    def exit(self, status=0, message=None):
        raise CliError(t("Neispravan poziv programa: {m}", m=message or status))


def _target(value: str) -> str:
    v = value.strip().lower().lstrip(".")
    v = _ALIASES.get(v, v)
    if v not in TARGETS:
        raise argparse.ArgumentTypeError(t("nepoznat format „{v}“ (dozvoljeno: {ok})", v=value, ok=", ".join(TARGETS)))
    return v


def _parser() -> _Parser:
    p = _Parser(prog=APP_NAME, add_help=False, allow_abbrev=False)
    p.add_argument("--u", dest="target", type=_target, metavar="FORMAT")
    p.add_argument("--odmah", dest="now", action="store_true")
    p.add_argument("--registruj-meni", dest="register_menu", action="store_true")
    p.add_argument("--odjavi-meni", dest="unregister_menu", action="store_true")
    p.add_argument("--samotest", nargs=2, metavar=("LOG", "FORMAT"))
    p.add_argument("--lozinka", metavar="LOZINKA")
    p.add_argument("--strane", metavar="STRANE")
    p.add_argument("--spoji", action="store_true")
    p.add_argument("--pozadina", dest="background", action="store_true")
    p.add_argument("--istorija", dest="history", action="store_true")
    p.add_argument("--alati", dest="tools", action="store_true")
    p.add_argument("--pregled", dest="preview", action="store_true")
    p.add_argument("--probna-greska", dest="test_error", choices=TEST_ERROR_KINDS)
    p.add_argument("files", nargs="*")
    return p


def parse(argv: list[str], cwd: str | Path | None = None) -> Options:
    """Relativne putanje se vezuju za cwd (kod prosleđivanja to je folder procesa koji je prosledio)."""
    ns = _parser().parse_intermixed_args(list(argv))
    if ns.register_menu and ns.unregister_menu:
        raise CliError(t("--registruj-meni i --odjavi-meni ne mogu zajedno"))
    base = Path(cwd) if cwd else Path.cwd()
    files = [Path(f) if Path(f).is_absolute() else base / f for f in ns.files if f.strip()]
    opts = Options(target=ns.target, now=ns.now, register_menu=ns.register_menu,
                   unregister_menu=ns.unregister_menu, background=ns.background, history=ns.history,
                   tools=ns.tools, preview=ns.preview, test_error=ns.test_error, files=files)
    if ns.samotest:
        log, target = ns.samotest
        target, _, mode = target.lower().partition(":")
        target = _ALIASES.get(target, target)
        if target not in (cv.WORD, cv.PPT, cv.EXCEL, cv.PDF, cv.IMAGES):
            raise CliError(t("--samotest prima docx, pptx, xlsx, pdf ili images"))
        opts.selftest = SelfTest(Path(log) if Path(log).is_absolute() else base / log, target,
                                 [str(f) for f in files], mode=mode or None, password=ns.lozinka,
                                 pages=ns.strane or "", merge=ns.spoji)
    return opts


def parse_forwarded(batch) -> list[Options]:
    """Argumenti koje su poslale druge instance (single_instance.Forwarded); neispravni se preskaču."""
    from applog import log

    out = []
    for fwd in batch:
        try:
            opts = parse(fwd.argv, cwd=fwd.cwd or None)
        except CliError:
            log.info("Preskočeni prosleđeni argumenti: %r", fwd.argv)
            continue
        if opts.gui and opts.selftest is None:
            out.append(opts)
    return out


def run_menu_command(opts: Options) -> int:
    """--registruj-meni / --odjavi-meni bez prozora; vraća izlazni kod procesa."""
    import shell_integration
    from applog import log

    try:
        if opts.register_menu:
            shell_integration.register(extra_pdf_sources=cv.IMAGE_EXT)  # i slike → „u PDF“
        elif opts.unregister_menu:
            shell_integration.unregister()
        return 0
    except OSError:
        log.exception("Meni u Exploreru nije upisan/obrisan")
        return 1
