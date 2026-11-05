"""PDF i Office fajlovi zaštićeni lozinkom.

    is_encrypted(path)            -> da li fajl traži lozinku za otvaranje
    unlock_pdf(src, lozinka, dst) -> dešifrovana kopija PDF-a (prazna lozinka se proba sama)
    open_word / open_excel / open_powerpoint -> otvaranje Office fajla sa lozinkom preko COM-a
    convert_protected(...)        -> converter.convert uz pitanje za lozinku kad zatreba

Office bez lozinke (ili sa praznom) otvara prozor „Password“ koji se u skrivenoj
instanci ne vidi i blokira je. Zato se uvek šalje neka lozinka: sa pogrešnom
Office odmah baca grešku, a nešifrovane fajlove otvara normalno.
"""

from __future__ import annotations

import shutil
import struct
import tempfile
import zipfile
from contextlib import contextmanager
from pathlib import Path

from applog import log
from converter import ConversionError, kind_of, PDF
from i18n import t

NO_PASSWORD = "kv-bez-lozinke"
_RPC_DEAD = {-2147023170, -2147023174, -2147417848}  # RPC poziv pao / server nedostupan / objekat odvojen


class PasswordError(ConversionError):
    """Fajl traži lozinku, a nije data tačna."""


class PasswordCancelled(PasswordError):
    """Korisnik je odustao od upisivanja lozinke."""


def _long(path: Path | str) -> str:
    s = str(path)
    return s if s.startswith("\\\\?\\") or len(s) < 240 else "\\\\?\\" + s


# ---------------------------------------------------------------- prepoznavanje

def is_encrypted(path: str | Path, include_restricted: bool = False) -> bool:
    """True ako fajl traži lozinku za otvaranje. Za PDF sa include_restricted=True
    vraća True i kad PDF ima samo vlasničku lozinku (zabrana štampe/kopiranja)."""
    path = Path(path)
    try:
        if kind_of(path) == PDF:
            return _pdf_encrypted(path, include_restricted)
        return _office_encrypted(path)
    except Exception:
        log.exception("Ne mogu da proverim šifrovanje: %s", path)
        return False


def _pdf_encrypted(path: Path, include_restricted: bool) -> bool:
    import pymupdf

    with pymupdf.open(_long(path)) as doc:
        # is_encrypted je False čim se PDF sam otključa praznom lozinkom, a metadata ostaje
        return bool(doc.needs_pass or (include_restricted and (doc.metadata or {}).get("encryption")))


_OLE_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


def _office_encrypted(path: Path) -> bool:
    with open(_long(path), "rb") as f:
        head = f.read(8)
    if head[:4] == b"PK\x03\x04":
        return _odf_encrypted(path)
    if head != _OLE_MAGIC:
        return False  # .rtf, .csv…
    streams = _ole_streams(path, {"WordDocument": 32, "Workbook": 1 << 16, "Book": 1 << 16, "Current User": 16})
    if "EncryptedPackage" in streams:  # šifrovani .docx/.xlsx/.pptx su OLE kontejner, a ne ZIP
        return True
    fib = streams.get("WordDocument")
    if fib and len(fib) >= 12:  # .doc: FIB, zastavica fEncrypted
        return bool(struct.unpack_from("<H", fib, 0x0A)[0] & 0x0100)
    book = streams.get("Workbook") or streams.get("Book")
    if book:  # .xls: zapis FILEPASS u globalnom delu (pre prvog EOF)
        return _xls_filepass(book)
    user = streams.get("Current User")
    if user and len(user) >= 16:  # .ppt: CurrentUserAtom.headerToken
        return struct.unpack_from("<I", user, 12)[0] == 0xF3D1C4DF
    return False


def _odf_encrypted(path: Path) -> bool:
    if path.suffix.lower() not in (".odt", ".ods", ".odp"):
        return False
    try:
        with zipfile.ZipFile(_long(path)) as z:
            return b"encryption-data" in z.read("META-INF/manifest.xml")
    except (KeyError, zipfile.BadZipFile):
        return False


def _xls_filepass(data: bytes) -> bool:
    pos = 0
    while pos + 4 <= len(data):
        rec, size = struct.unpack_from("<HH", data, pos)
        if rec == 0x002F:  # FILEPASS
            return True
        if rec == 0x000A:  # EOF
            return False
        pos += 4 + size
    return False


def _ole_streams(path: Path, wanted: dict[str, int]) -> dict[str, bytes | None]:
    """Mali čitač OLE (CFB) kontejnera. Vraća {ime: None} za sve elemente, a za
    tražene tokove i njihov početak (najviše `wanted[ime]` bajtova)."""
    END = 0xFFFFFFFA  # sve od ovoga naviše nije broj sektora
    with open(_long(path), "rb") as f:
        h = f.read(512)
        ss = 1 << struct.unpack_from("<H", h, 0x1E)[0]
        mss = 1 << struct.unpack_from("<H", h, 0x20)[0]
        n_fat, dir_start = struct.unpack_from("<II", h, 0x2C)
        cutoff, minifat_start, _, difat_start, n_difat = struct.unpack_from("<5I", h, 0x38)
        per = ss // 4

        def sector(n: int) -> bytes:
            f.seek((n + 1) * ss)
            return f.read(ss)

        def ints(data: bytes):
            return struct.unpack(f"<{len(data) // 4}I", data[: len(data) // 4 * 4])

        difat = list(struct.unpack_from("<109I", h, 0x4C))
        s = difat_start
        for _ in range(n_difat):
            if s >= END:
                break
            block = ints(sector(s))
            difat.extend(block[:-1])
            s = block[-1]
        fat: list[int] = []
        for s in difat[:n_fat]:
            if s < END:
                fat.extend(ints(sector(s)))

        def chain(start: int, table) -> list[int]:
            out = []
            while start < END and start < len(table) and len(out) <= len(table):
                out.append(start)
                start = table[start]
            return out

        entries = []
        for s in chain(dir_start, fat):
            block = sector(s)
            for i in range(0, len(block) - 127, 128):
                e = block[i:i + 128]
                n_len, typ = struct.unpack_from("<HB", e, 0x40)
                if typ == 0 or n_len < 2:
                    continue
                start, size = struct.unpack_from("<IQ", e, 0x74)
                if ss == 512:
                    size &= 0xFFFFFFFF
                entries.append((e[: n_len - 2].decode("utf-16-le", "replace"), typ, start, size))

        out: dict[str, bytes | None] = {}
        root = next((e for e in entries if e[1] == 5), None)
        minifat = mini_chain = None
        for name, typ, start, size in entries:
            out.setdefault(name, None)
            if typ != 2 or name not in wanted or out[name] is not None:
                continue
            limit = min(size, wanted[name])
            buf = bytearray()
            if size < cutoff and root:
                if minifat is None:
                    minifat = [x for s in chain(minifat_start, fat) for x in ints(sector(s))]
                    mini_chain = chain(root[2], fat)
                for m in chain(start, minifat):
                    off = m * mss
                    idx = off // ss
                    if idx >= len(mini_chain) or len(buf) >= limit:
                        break
                    f.seek((mini_chain[idx] + 1) * ss + off % ss)
                    buf += f.read(mss)
            else:
                for s in chain(start, fat):
                    if len(buf) >= limit:
                        break
                    buf += sector(s)
            out[name] = bytes(buf[:limit])
        return out


# ---------------------------------------------------------------- PDF

def unlock_pdf(src: str | Path, password: str | None, dst: str | Path) -> Path:
    """Sačuva PDF bez šifrovanja u dst. Prvo se proba prazna lozinka (PDF koji ima
    samo zabranu štampe/kopiranja), pa data lozinka. Pogrešna -> PasswordError."""
    import pymupdf

    src, dst = Path(src), Path(dst)
    try:
        doc = pymupdf.open(_long(src))
    except Exception as e:
        raise ConversionError(t("Ne mogu da otvorim PDF: {e}", e=e)) from e
    with doc:
        if doc.needs_pass and not doc.authenticate(""):
            if not password:
                raise PasswordError(t("PDF je zaštićen lozinkom."))
            if not doc.authenticate(password):
                raise PasswordError(t("Lozinka nije tačna."))
        dst.parent.mkdir(parents=True, exist_ok=True)
        doc.save(_long(dst), encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=1)
    return dst


@contextmanager
def unlocked_pdf(src: str | Path, password: str | None):
    """Privremena dešifrovana kopija sa istim imenom (pa i izlaz dobija isto ime);
    briše se po izlasku iz bloka."""
    work = Path(tempfile.mkdtemp(prefix="konv_pw_"))
    try:
        yield unlock_pdf(src, password, work / Path(src).name)
    finally:
        shutil.rmtree(work, ignore_errors=True)


# ---------------------------------------------------------------- Office (COM)

def _office_open(fn, path: Path, password: str | None):
    from converter import retry

    try:
        return retry(fn)
    except Exception as e:
        code = getattr(e, "hresult", None) or (e.args[0] if e.args else None)
        if code not in _RPC_DEAD and is_encrypted(path):
            raise PasswordError(t("Lozinka nije tačna.") if password else
                                t("Fajl je zaštićen lozinkom.")) from e
        raise


def open_word(word, path: str | Path, password: str | None = None, **extra):
    """Documents.Open sa PasswordDocument (prazna lozinka bi otvorila skriveni prozor)."""
    path = Path(path)
    kw = dict(ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False, Visible=False)
    kw.update(extra)
    return _office_open(lambda: word.Documents.Open(str(path), PasswordDocument=password or NO_PASSWORD, **kw),
                        path, password)


def open_excel(excel, path: str | Path, password: str | None = None):
    """Workbooks.Open: lozinka MORA kao peti pozicioni argument; imenovani
    Password= Excel preko kasnog povezivanja ignoriše i otvori prozor „Password“."""
    import pythoncom

    path = Path(path)
    # FileName, UpdateLinks, ReadOnly, Format, Password (pythoncom.Missing ovde pomeri argumente)
    return _office_open(lambda: excel.Workbooks.Open(str(path), 0, True, pythoncom.Empty, password or NO_PASSWORD),
                        path, password)


def open_powerpoint(ppt, path: str | Path, password: str | None = None):
    """Presentations.Open nema parametar za lozinku; ide u ime: „fajl::lozinka“."""
    path = Path(path)
    name = f"{path}::{password or NO_PASSWORD}"
    return _office_open(lambda: ppt.Presentations.Open(name, ReadOnly=True, Untitled=False, WithWindow=False),
                        path, password)


# ---------------------------------------------------------------- tok sa pitanjem

def with_password(attempt, ask, known: str | None = None, tries: int = 3):
    """attempt(lozinka|None) radi posao i baca PasswordError ako lozinka ne valja.
    Prvo se proba `known` (zapamćena za sve fajlove ili None), pa se korisnik pita
    najviše `tries` puta preko ask(poruka_o_grešci|None) -> lozinka|None.
    Vraća (rezultat, upotrebljena_lozinka)."""
    try:
        return attempt(known), known
    except PasswordCancelled:
        raise
    except PasswordError:
        pass
    error = t("Zapamćena lozinka ne odgovara ovom fajlu.") if known else None
    for i in range(tries):
        password = ask(error)
        if password is None:
            raise PasswordCancelled(t("Preskočeno: fajl je zaštićen lozinkom."))
        try:
            return attempt(password), password
        except PasswordCancelled:
            raise
        except PasswordError:
            left = tries - i - 1
            error = t("Lozinka nije tačna. Preostalo pokušaja: {n}.", n=left)
    raise PasswordError(t("Lozinka nije tačna ({n} pokušaja).", n=tries))


def convert_protected(session, src: str | Path, target: str, out_dir: str | Path | None = None,
                      ask=None, known: str | None = None, convert=None, **kw):
    """converter.convert koji ume sa lozinkom. Vraća (izlazni_fajl, lozinka|None).

    PDF: dešifruje se u privremenu kopiju (prazna lozinka se proba sama), pa se
    konvertuje kopija; izlaz ide pored originala ili u out_dir.
    Office: ako je šifrovan, lozinka ide u convert(..., password=...)."""
    if convert is None:
        from converter import convert
    src = Path(src).resolve()
    ask = ask or (lambda error: None)
    if kind_of(src) == PDF:
        if not is_encrypted(src, include_restricted=True):
            return convert(session, src, target, out_dir, **kw), None

        def attempt(password):
            with unlocked_pdf(src, password) as tmp:
                return convert(session, tmp, target, out_dir or src.parent, **kw)
    else:
        if not is_encrypted(src):
            return convert(session, src, target, out_dir, **kw), None

        def attempt(password):
            return convert(session, src, target, out_dir, password=password, **kw)
    return with_password(attempt, ask, known)
