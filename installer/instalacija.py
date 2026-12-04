"""Jezgro instalacije i deinstalacije (bez prozora), zajedničko za setup.exe i Deinstaliraj.exe.

Instalacija je po korisniku, bez administratorskih prava. U instaliranoj fascikli
`instalacija.json` pamti sve što je instaler napravio (fajlove, prečice, ključ u
registru), pa deinstalacija briše tačno to i ništa drugo.
"""

from __future__ import annotations

import ctypes
import json
import os
import shutil
import subprocess
import sys
import time
import winreg
import zipfile
from ctypes import wintypes
from dataclasses import asdict, dataclass, field
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "konverter"))
import version  # noqa: E402
from i18n import t  # noqa: E402

UNINSTALL_ROOT = r"Software\Microsoft\Windows\CurrentVersion\Uninstall"
UNINSTALL_EXE = "Deinstaliraj.exe"
INFO_FILE = "instalacija.json"
PAYLOAD_INFO = "paket.json"     # u zip-u: naziv, verzija, ime exe-a, da li aplikacija zna za meni
PAYLOAD_APP = "app/"            # u zip-u: sadržaj onedir fascikle + Deinstaliraj.exe
PUBLISHER = getattr(version, "PUBLISHER", version.APP_NAME)
MENU_TIMEOUT = 60
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
RUN_VALUE = "KonverterFajlova"     # isto ime koristi watch_folder.enable_autostart
LOCK_WAIT = 10.0                   # sekundi čekanja na fajl koji drži antivirus ili drugi proces


class InstallError(Exception):
    pass


@dataclass
class Options:
    app_id: str = version.APP_ID
    app_name: str = version.APP_NAME
    target: Path | None = None            # None = prethodna lokacija ili %LOCALAPPDATA%\Programs\<naziv>
    desktop: bool | None = None           # None = kao u prethodnoj instalaciji (nova: da)
    menu: bool = True                     # posle instalacije pozovi "<exe>" --registruj-meni
    start_menu_dir: Path | None = None    # samo za testove
    desktop_dir: Path | None = None       # samo za testove
    reg_root: str = UNINSTALL_ROOT        # samo za testove
    settings_dir: Path | None = None      # samo za testove


@dataclass
class Info:
    """Sadržaj instalacija.json."""
    app_id: str
    app_name: str
    version: str
    exe: str
    files: list[str] = field(default_factory=list)
    start_menu_lnk: str = ""
    desktop_lnk: str = ""
    reg_key: str = ""
    settings_dir: str = ""
    menu: bool = False
    modern_menu: bool = False             # moderni meni Windows 11 (sparse paket KonverterFajlova.Meni)

    @classmethod
    def load(cls, folder: Path) -> Info | None:
        try:
            data = json.loads((folder / INFO_FILE).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        return cls(**{k: v for k, v in data.items() if k in cls.__dataclass_fields__})

    def save(self, folder: Path):
        (folder / INFO_FILE).write_text(json.dumps(asdict(self), ensure_ascii=False, indent=1), encoding="utf-8")


# ---------------------------------------------------------------- putanje

def _shell_folder(csidl: int) -> Path:
    from win32com.shell import shell

    return Path(shell.SHGetFolderPath(0, csidl, 0, 0))


def start_menu_dir(opts: Options) -> Path:
    from win32com.shell import shellcon

    return opts.start_menu_dir or _shell_folder(shellcon.CSIDL_PROGRAMS)


def desktop_dir(opts: Options) -> Path:
    from win32com.shell import shellcon

    return opts.desktop_dir or _shell_folder(shellcon.CSIDL_DESKTOPDIRECTORY)


def default_settings_dir() -> Path:
    return Path(os.environ.get("APPDATA", Path.home())) / "Konverter"


def reg_key(opts: Options) -> str:
    return f"{opts.reg_root}\\{opts.app_id}"


def installed_location(opts: Options) -> Path | None:
    """Fascikla postojeće instalacije prema ključu u registru."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_key(opts)) as k:
            loc = Path(winreg.QueryValueEx(k, "InstallLocation")[0])
    except OSError:
        return None
    return loc if loc.exists() else None


def default_target(opts: Options) -> Path:
    if opts.target:
        return Path(opts.target)
    return installed_location(opts) or (
        Path(os.environ.get("LOCALAPPDATA", Path.home())) / "Programs" / opts.app_name)


def read_payload_info(zf: zipfile.ZipFile) -> dict:
    return json.loads(zf.read(PAYLOAD_INFO).decode("utf-8"))


# ---------------------------------------------------------------- procesi

_k32 = ctypes.WinDLL("kernel32", use_last_error=True)
_u32 = ctypes.WinDLL("user32", use_last_error=True)


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD), ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t), ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD), ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", ctypes.c_long), ("dwFlags", wintypes.DWORD),
                ("szExeFile", ctypes.c_wchar * 260)]


_k32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
_k32.OpenProcess.restype = wintypes.HANDLE
_k32.Process32FirstW.argtypes = _k32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
_k32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                            ctypes.POINTER(wintypes.DWORD)]
_k32.CloseHandle.argtypes = [wintypes.HANDLE]
_k32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
_k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]


def _image_path(pid: int) -> str | None:
    h = _k32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return None
    try:
        buf = ctypes.create_unicode_buffer(32768)
        n = wintypes.DWORD(len(buf))
        return buf.value if _k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)) else None
    finally:
        _k32.CloseHandle(h)


def processes_in(folder: Path) -> list[int]:
    """PID-ovi procesa čiji je exe unutar fascikle (pokrenuta aplikacija iz instalacije)."""
    root = os.path.normcase(str(Path(folder).resolve())) + os.sep
    snap = _k32.CreateToolhelp32Snapshot(0x2, 0)  # TH32CS_SNAPPROCESS
    if snap in (None, wintypes.HANDLE(-1).value):
        return []
    pids = []
    try:
        e = _PROCESSENTRY32W()
        e.dwSize = ctypes.sizeof(e)
        ok = _k32.Process32FirstW(snap, ctypes.byref(e))
        while ok:
            pid = e.th32ProcessID
            if pid and pid != os.getpid():
                img = _image_path(pid)
                if img and os.path.normcase(img).startswith(root):
                    pids.append(pid)
            ok = _k32.Process32NextW(snap, ctypes.byref(e))
    finally:
        _k32.CloseHandle(snap)
    return pids


def _post_close(pids: set[int]):
    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def cb(hwnd, _):
        pid = wintypes.DWORD()
        _u32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value in pids and _u32.IsWindowVisible(hwnd):
            _u32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
        return True

    _u32.EnumWindows(WNDENUMPROC(cb), 0)


def close_running(folder: Path, wait: float = 10.0) -> int:
    """Zatvara aplikaciju pokrenutu iz ove fascikle: prvo ljubazno (WM_CLOSE), pa na silu.
    Dira samo procese čiji je exe u toj fascikli. Vraća koliko ih je bilo."""
    pids = set(processes_in(folder))
    if not pids:
        return 0
    _post_close(pids)
    deadline = time.time() + wait
    while time.time() < deadline and set(processes_in(folder)) & pids:
        time.sleep(0.3)
    for pid in set(processes_in(folder)) & pids:
        h = _k32.OpenProcess(0x0001 | 0x00100000, False, pid)  # PROCESS_TERMINATE | SYNCHRONIZE
        if h:
            _k32.TerminateProcess(h, 1)
            _k32.WaitForSingleObject(h, 5000)
            _k32.CloseHandle(h)
    return len(pids)


MODERN_PACKAGE = "KonverterFajlova.Meni"


def developer_mode() -> bool:
    """„Režim za programere“ u Windows-u: dozvoljava registraciju nepotpisanog paketa iz fascikle."""
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\AppModelUnlock") as k:
            return winreg.QueryValueEx(k, "AllowDevelopmentWithoutDevLicense")[0] == 1
    except OSError:
        return False


def _ps(script: str, timeout: float = 120) -> bool:
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                       capture_output=True, text=True, timeout=timeout, creationflags=0x08000000)
    if r.returncode:
        log_line = (r.stderr or r.stdout).strip().splitlines()[-1:] or [""]
        print("powershell:", log_line[0])
    return r.returncode == 0


def register_modern_menu(folder: Path) -> str:
    """Moderni meni u Explorer-u (Windows 11) preko „sparse“ paketa sa identitetom.
    Potpisan Meni.msix se instalira uvek; bez potpisa samo u „Režimu za programere“.
    Vraća "ok" | "nema-dozvole" (nema potpisa ni režima) | "nema-fajlova" | "greska"."""
    q = lambda p: str(p).replace("'", "''")  # noqa: E731
    msix, manifest = folder / "Meni.msix", folder / "AppxManifest.xml"
    if not (folder / "KonverterMeni.dll").exists() or not manifest.exists():
        return "nema-fajlova"
    try:
        if msix.exists():
            ok = _ps(f"Add-AppxPackage -Path '{q(msix)}' -ExternalLocation '{q(folder)}' -ForceUpdateFromAnyVersion")
        elif developer_mode():
            ok = _ps(f"Add-AppxPackage -Register '{q(manifest)}' -ExternalLocation '{q(folder)}' -ForceUpdateFromAnyVersion")
        else:
            return "nema-dozvole"
    except (OSError, subprocess.TimeoutExpired):
        ok = False
    return "ok" if ok else "greska"


def unregister_modern_menu():
    try:
        _ps(f"Get-AppxPackage -Name '{MODERN_PACKAGE}' | Remove-AppxPackage")
    except (OSError, subprocess.TimeoutExpired):
        pass


def _run_app(exe: Path, arg: str):
    """--registruj-meni / --odjavi-meni; aplikacija sama radi upis i odmah izlazi."""
    try:
        subprocess.run([str(exe), arg], timeout=MENU_TIMEOUT, creationflags=0x08000000)  # CREATE_NO_WINDOW
    except subprocess.TimeoutExpired:
        close_running(exe.parent, wait=0)
        raise InstallError(t("Aplikacija nije završila „{arg}“ na vreme.", arg=arg))


# ---------------------------------------------------------------- prečice

def make_shortcut(lnk: Path, exe: Path, description: str = ""):
    import pythoncom
    from win32com.shell import shell

    pythoncom.CoInitialize()
    try:
        link = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER,
                                          shell.IID_IShellLink)
        link.SetPath(str(exe))
        link.SetWorkingDirectory(str(exe.parent))
        link.SetIconLocation(str(exe), 0)
        if description:
            link.SetDescription(description)
        lnk.parent.mkdir(parents=True, exist_ok=True)
        link.QueryInterface(pythoncom.IID_IPersistFile).Save(str(lnk), 0)
    finally:
        pythoncom.CoUninitialize()


def shortcut_target(lnk: Path) -> str:
    import pythoncom
    from win32com.shell import shell

    pythoncom.CoInitialize()
    try:
        link = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None, pythoncom.CLSCTX_INPROC_SERVER,
                                          shell.IID_IShellLink)
        link.QueryInterface(pythoncom.IID_IPersistFile).Load(str(lnk))
        return link.GetPath(0)[0]
    finally:
        pythoncom.CoUninitialize()


def _remove_file(path: str | Path):
    if path:
        try:
            Path(path).unlink()
        except FileNotFoundError:
            pass


# ---------------------------------------------------------------- registar

def write_uninstall_key(info: Info, folder: Path, size_kb: int):
    exe, uninst = folder / info.exe, folder / UNINSTALL_EXE
    values = {
        "DisplayName": info.app_name,
        "DisplayVersion": info.version,
        "DisplayIcon": f"{exe},0",
        "Publisher": PUBLISHER,
        "InstallLocation": str(folder),
        "UninstallString": f'"{uninst}"',
        "QuietUninstallString": f'"{uninst}" --tiho',
        "InstallDate": date.today().strftime("%Y%m%d"),
    }
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, info.reg_key, 0, winreg.KEY_WRITE) as k:
        for name, val in values.items():
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, val)
        for name, val in (("EstimatedSize", size_kb), ("NoModify", 1), ("NoRepair", 1)):
            winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, val)


def delete_reg_key(key: str):
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key)
    except FileNotFoundError:
        pass


def retarget_autostart(old_exe: Path, new_exe: Path, run_key: str = RUN_KEY) -> bool:
    """Pokretanje sa Windowsom (praćenje fascikli) pokazuje na exe pod starim imenom: preusmeri ga."""
    changed = False
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, run_key, 0,
                            winreg.KEY_READ | winreg.KEY_SET_VALUE) as k:
            i = 0
            while True:
                try:
                    name, value, kind = winreg.EnumValue(k, i)
                except OSError:
                    break
                i += 1
                if isinstance(value, str) and os.path.normcase(str(old_exe)) in os.path.normcase(value):
                    start = os.path.normcase(value).index(os.path.normcase(str(old_exe)))
                    new = value[:start] + str(new_exe) + value[start + len(str(old_exe)):]
                    winreg.SetValueEx(k, name, 0, kind, new)
                    changed = True
    except OSError:
        return False
    return changed


def remove_autostart(folder: Path, run_key: str = RUN_KEY) -> bool:
    """„Pokreni sa Windowsom“ (praćenje fascikli) briše se samo ako pokreće exe iz ove fascikle."""
    root = os.path.normcase(str(Path(folder).resolve())) + os.sep
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, run_key, 0, winreg.KEY_READ | winreg.KEY_SET_VALUE) as k:
            cmd = str(winreg.QueryValueEx(k, RUN_VALUE)[0])
            if root not in os.path.normcase(cmd.replace('"', "")):
                return False
            winreg.DeleteValue(k, RUN_VALUE)
            return True
    except OSError:
        return False


# ---------------------------------------------------------------- fajlovi

def _legacy_files(folder: Path, exe: str) -> list[str]:
    """Stara ručna instalacija (bez instalacija.json): exe + _internal."""
    files = [exe] if (folder / exe).exists() else []
    internal = folder / "_internal"
    if internal.is_dir():
        files += [p.relative_to(folder).as_posix() for p in internal.rglob("*") if p.is_file()]
    return files


def _owned_files(folder: Path, exe: str) -> list[str] | None:
    """Fajlovi naše instalacije u fascikli; None ako fascikla nije naša i nije prazna."""
    if not folder.exists() or not any(folder.iterdir()):
        return []
    info = Info.load(folder)
    if info:
        return info.files + [INFO_FILE]
    if (folder / exe).exists() and (folder / "_internal").is_dir():
        return _legacy_files(folder, exe)
    return None


def _delete_files(folder: Path, files: list[str], attempts: int = 20):
    """Briše navedene fajlove, pa prazne fascikle odozdo. Ponavlja dok proces ne pusti fajl.
    Diže InstallError sa brojem fajlova koji su ostali."""
    left = list(files)
    for n in range(attempts):
        still = []
        for rel in left:
            p = folder / rel
            try:
                p.unlink()
            except FileNotFoundError:
                pass
            except PermissionError:
                still.append(rel)
        left = still
        if not left:
            break
        time.sleep(0.5)
    dirs = sorted({(folder / rel).parent for rel in files}, key=lambda d: len(d.parts), reverse=True)
    for d in dirs:
        while d != folder and folder in d.parents:
            try:
                d.rmdir()
            except OSError:
                break
            d = d.parent
    if left:
        raise InstallError(t("Ne mogu da obrišem {n} fajl(ova), npr. „{f}“: drži ga neki program (npr. antivirus). "
                             "Pokušaj ponovo za minut.", n=len(left), f=left[0]))


def _move_files(src_dir: Path, dst_dir: Path, files: list[str], moved: list[str]):
    """Premešta fajlove (isti disk, bez kopiranja) i u `moved` beleži uspele, da bi se
    mogli vratiti. Zaključan fajl se čeka do LOCK_WAIT sekundi, pa diže PermissionError."""
    deadline = time.time() + LOCK_WAIT
    for rel in files:
        src = src_dir / rel
        if not src.exists():
            continue
        dst = dst_dir / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        while True:
            try:
                os.replace(src, dst)
                break
            except PermissionError:
                if time.time() >= deadline:
                    raise
                time.sleep(0.5)
        moved.append(rel)


def _move_back(src_dir: Path, dst_dir: Path, moved: list[str]):
    for rel in reversed(moved):
        try:
            (dst_dir / rel).parent.mkdir(parents=True, exist_ok=True)
            os.replace(src_dir / rel, dst_dir / rel)
        except OSError:
            pass


def _folder_size_kb(folder: Path, files: list[str]) -> int:
    total = 0
    for rel in files:
        try:
            total += (folder / rel).stat().st_size
        except OSError:
            pass
    return total // 1024


# ---------------------------------------------------------------- instalacija

def install(payload: Path, opts: Options, progress=None, before_close=None) -> Info:
    """Instalira ili nadograđuje. progress(udeo 0..1, tekst); before_close(broj_procesa) -> bool
    pita korisnika da li sme da zatvori pokrenutu aplikaciju (False = odustani)."""
    report = progress or (lambda f, s: None)
    target = default_target(opts)
    previous = installed_location(opts)
    with zipfile.ZipFile(payload) as zf:
        meta = read_payload_info(zf)
        exe_name = meta["exe"]
        members = [m for m in zf.infolist() if m.filename.startswith(PAYLOAD_APP) and not m.is_dir()]
        if not members:
            raise InstallError(t("Instalacioni paket je prazan."))
        old_files = _owned_files(target, exe_name)
        if old_files is None and previous is not None and _same(previous, target):
            # Naša fascikla po registru, ali bez instalacija.json (prekinuta ranija instalacija):
            # sve u njoj je ostatak naše instalacije
            old_files = [p.relative_to(target).as_posix() for p in target.rglob("*") if p.is_file()]
        if old_files is None:
            raise InstallError(t("Fascikla „{d}“ nije prazna i u njoj nije Konverter. Izaberi drugu.", d=target))
        old = Info.load(target)

        other = previous if previous is not None and not _same(previous, target) else None
        running = len(processes_in(target)) + (len(processes_in(other)) if other else 0)
        if running:
            if before_close and not before_close(running):
                raise InstallError(t("Instalacija je otkazana."))
            report(0.02, t("Zatvaram Konverter…"))
            close_running(target)
            if other:
                close_running(other)

        # 1) raspakuj pored, da bi pokvaren paket ili pun disk ostavili staru verziju netaknutu
        staging = target.with_name(target.name + ".novo")
        if staging.exists():
            shutil.rmtree(staging, ignore_errors=True)
        staging.mkdir(parents=True)
        total = sum(m.file_size for m in members) or 1
        done = 0
        files = []
        try:
            for m in members:
                rel = m.filename[len(PAYLOAD_APP):]
                dst = staging / rel
                dst.parent.mkdir(parents=True, exist_ok=True)
                with zf.open(m) as src, open(dst, "wb") as out:
                    shutil.copyfileobj(src, out, 1024 * 1024)
                files.append(rel)
                done += m.file_size
                report(0.05 + 0.75 * done / total, t("Raspakujem fajlove…"))
        except Exception:
            shutil.rmtree(staging, ignore_errors=True)
            raise

    # 2) stara verzija se premešta u rezervnu fasciklu, nova na njeno mesto. Ako bilo koji
    #    fajl ne može da se pomeri (drži ga antivirus ili drugi program), sve se vraća:
    #    stara verzija ostaje cela i ispravna.
    report(0.82, t("Zamenjujem fajlove…"))
    backup = target.with_name(target.name + ".staro")
    if backup.exists():
        shutil.rmtree(backup, ignore_errors=True)
    moved, placed = [], []
    try:
        if old_files:
            if processes_in(target):
                close_running(target, wait=0)
            _move_files(target, backup, [f for f in old_files if f != INFO_FILE] + [INFO_FILE], moved)
        target.mkdir(parents=True, exist_ok=True)
        _move_files(staging, target, files, placed)
    except OSError as e:
        _move_back(target, staging, placed)
        _move_back(backup, target, moved)
        shutil.rmtree(staging, ignore_errors=True)
        shutil.rmtree(backup, ignore_errors=True)
        raise InstallError(t("Fajl „{f}“ je zauzet (drži ga neki program, npr. antivirus), pa nova verzija nije "
                             "instalirana. Prethodna je ostala netaknuta; pokušaj ponovo za minut.",
                             f=Path(getattr(e, "filename", "") or "?").name)) from e
    shutil.rmtree(staging, ignore_errors=True)
    shutil.rmtree(backup, ignore_errors=True)

    # 3) prečice, registar, meni
    report(0.9, t("Pravim prečice…"))
    exe = target / exe_name
    info = Info(app_id=opts.app_id, app_name=opts.app_name, version=meta["version"], exe=exe_name, files=files,
                reg_key=reg_key(opts), settings_dir=str(opts.settings_dir or default_settings_dir()))
    sm = start_menu_dir(opts) / f"{opts.app_name}.lnk"
    make_shortcut(sm, exe, t("PDF ⇄ Word · PowerPoint · Excel"))
    info.start_menu_lnk = str(sm)
    want_desktop = opts.desktop if opts.desktop is not None else wanted_desktop(old)
    dl = desktop_dir(opts) / f"{opts.app_name}.lnk"
    if want_desktop:
        make_shortcut(dl, exe, t("PDF ⇄ Word · PowerPoint · Excel"))
        info.desktop_lnk = str(dl)
    elif old and old.desktop_lnk:
        _remove_file(old.desktop_lnk)
    if old and old.start_menu_lnk and Path(old.start_menu_lnk) != sm:
        _remove_file(old.start_menu_lnk)
    if old and old.desktop_lnk and want_desktop and Path(old.desktop_lnk) != dl:
        _remove_file(old.desktop_lnk)          # prečica pod starim imenom (npr. „Konverter fajlova“)
    if old and old.exe and old.exe != exe_name:
        retarget_autostart(target / old.exe, exe)
    info.save(target)
    write_uninstall_key(info, target, _folder_size_kb(target, files))
    if previous and previous.resolve() != target.resolve():
        _remove_previous(previous, exe_name, info)

    if opts.menu and meta.get("menu"):
        report(0.96, t("Dodajem stavku u meni desnog klika…"))
        try:
            _run_app(exe, "--registruj-meni")
            info.menu = True
        except Exception:
            info.menu = False  # aplikacija radi i bez stavke u meniju
        info.modern_menu = register_modern_menu(target) == "ok"   # Windows 11; klasični meni ostaje
        info.save(target)
    report(1.0, t("Gotovo."))
    return info


def wanted_desktop(old: Info | None) -> bool:
    """Prečica na radnoj površini pri nadogradnji: samo ako je ima i sada (korisnik je
    mogao da je obriše); nova instalacija je dobija."""
    if old is None:
        return True
    return bool(old.desktop_lnk) and Path(old.desktop_lnk).exists()


def _same(a: Path, b: Path) -> bool:
    return os.path.normcase(str(Path(a).resolve())) == os.path.normcase(str(Path(b).resolve()))


def _remove_previous(folder: Path, exe_name: str, new: Info):
    """Nova verzija je otišla u drugu fasciklu: stara se briše (podešavanja ostaju)."""
    old = Info.load(folder)
    files = _owned_files(folder, exe_name)
    if not files:
        return
    close_running(folder)
    if old:
        for lnk in (old.start_menu_lnk, old.desktop_lnk):
            if lnk and lnk not in (new.start_menu_lnk, new.desktop_lnk):
                _remove_file(lnk)
    try:
        _delete_files(folder, files)
        folder.rmdir()
    except (OSError, InstallError):
        pass


# ---------------------------------------------------------------- deinstalacija

def uninstall(folder: Path, delete_settings: bool = False, progress=None) -> Info:
    """Ako neki fajl ne može da se obriše, Deinstaliraj.exe, instalacija.json i ključ u
    registru ostaju, pa se deinstalacija može ponoviti iz „Instalirane aplikacije“."""
    report = progress or (lambda f, s: None)
    info = Info.load(folder)
    if info is None:
        raise InstallError(t("U fascikli „{d}“ nema instalacije Konvertera.", d=folder))
    report(0.05, t("Zatvaram Konverter…"))
    close_running(folder)
    exe = folder / info.exe
    if info.menu and exe.exists():
        report(0.15, t("Uklanjam stavku iz menija desnog klika…"))
        try:
            _run_app(exe, "--odjavi-meni")
        except Exception:
            pass  # deinstalacija ide dalje i bez toga
    if getattr(info, "modern_menu", False):
        unregister_modern_menu()
    remove_autostart(folder)
    report(0.35, t("Brišem fajlove…"))
    me = Path(sys.executable).resolve() if getattr(sys, "frozen", False) else None
    keep = {UNINSTALL_EXE, INFO_FILE}
    files = [f for f in info.files if f not in keep and (me is None or (folder / f).resolve() != me)]
    try:
        _delete_files(folder, files)
    finally:
        if not exe.exists():  # prečice bez programa nemaju smisla; ako je exe ostao, ostaju i one
            report(0.7, t("Brišem prečice…"))
            _remove_file(info.start_menu_lnk)
            _remove_file(info.desktop_lnk)
    rest = [f for f in (UNINSTALL_EXE, INFO_FILE) if f in info.files + [INFO_FILE]
            and (me is None or (folder / f).resolve() != me)]
    _delete_files(folder, rest)
    try:
        folder.rmdir()
    except OSError:
        pass  # ostali su fajlovi koje nije napravio instaler
    delete_reg_key(info.reg_key)
    if delete_settings and info.settings_dir:
        report(0.9, t("Brišem podešavanja…"))
        shutil.rmtree(info.settings_dir, ignore_errors=True)
    report(1.0, t("Gotovo."))
    return info


def delete_self_later(path: Path):
    """Exe koji radi ne može da obriše sam sebe: to radi cmd posle nekoliko sekundi."""
    subprocess.Popen(f'cmd /c ping -n 5 127.0.0.1 >nul & del /f /q "{path}"',
                     creationflags=0x08000000 | 0x00000008, close_fds=True)  # CREATE_NO_WINDOW | DETACHED_PROCESS
