"""Test za #17: praćenje fascikli, pokretanje sa Windowsom (pod test-ključem) i sekcija podešavanja.

    py -I -X utf8 konverter\\tests\\test_pracenje.py
"""

from __future__ import annotations

import os
import shutil
import sys
import threading
import time
import winreg
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import watch_folder as wf  # noqa: E402

WORK = Path(os.environ["TEMP"]) / "kf_pracenje"
TEST_BASE = r"Software\KonverterFajlovaTest"
TEST_RUN = TEST_BASE + r"\pracenje\Run"
PDF = b"%PDF-1.4\n% test\n" + b"0" * 2000


def wait_until(fn, timeout=8.0, step=0.05):
    end = time.time() + timeout
    while time.time() < end:
        if fn():
            return True
        time.sleep(step)
    return bool(fn())


class Sink:
    def __init__(self, fail_on=()):
        self.lock = threading.Lock()
        self.items: list[tuple[Path, str, Path | None]] = []
        self.fail_on = set(fail_on)

    def __call__(self, path, target, out_dir):
        if path.name in self.fail_on:
            raise RuntimeError("red je pun")
        with self.lock:
            self.items.append((Path(path), target, out_dir))

    def names(self, target=None):
        with self.lock:
            return [p.name for p, tg, _ in self.items if target is None or tg == target]


def make_watcher(sink, state, **kw):
    kw.setdefault("settle", 0.4)
    kw.setdefault("tick", 0.05)
    return wf.Watcher(sink, state_file=state, **kw)


def write(path: Path, data: bytes = PDF):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return path


# ---------------------------------------------------------------------- pravila

def test_rules():
    assert wf.parse_filter("pdf, *.DOCX;.xlsx  .pdf") == [".docx", ".pdf", ".xlsx"]
    assert wf.parse_filter(["PDF", ".Docx"]) == [".docx", ".pdf"]
    assert wf.parse_filter("") == [] and wf.parse_filter(" * . ") == []
    assert wf.default_filter("docx") == [".pdf"] and wf.default_filter("png") == [".pdf"]
    assert ".docx" in wf.default_filter("pdf") and ".pdf" not in wf.default_filter("pdf")

    for name in ("~$ugovor.docx", "a.pdf.crdownload", "b.pdf.part", "x.tmp", "~WRL0001.tmp", ".~lock.a.docx#",
                 "c.pdf.download", "d.PDF.CRDOWNLOAD"):
        assert wf.is_temporary(name), name
    for name in ("ugovor.pdf", "a~b.pdf", "temp.pdf", "partija.docx"):
        assert not wf.is_temporary(name), name

    r = wf.Rule.from_dict({"ulaz": str(WORK), "cilj": "DOCX", "filter": "PDF", "izlaz": "pored", "posle": "xx"})
    assert r.cilj == "docx" and r.filter == [".pdf"] and r.izlaz == "" and r.out_dir is None and r.posle == "ostavi"
    assert r.ukljuceno and not r.podfascikle and not r.postojece and len(r.id) == 8
    assert wf.Rule.from_dict(r.to_dict()) == r
    assert r.accepts("a.PDF") and not r.accepts("a.docx") and not r.accepts("~$a.pdf")
    office = wf.Rule(ulaz=str(WORK), cilj="pdf")
    assert office.accepts("a.docx") and office.accepts("b.xlsx") and not office.accepts("c.pdf")

    s = wf.rules_to_settings([r, office], {"drugo": 1})
    assert s["drugo"] == 1 and [x.id for x in wf.rules_from_settings(s)] == [r.id, office.id]
    assert wf.rules_from_settings({wf.KEY_RULES: ["smeće", {"ulaz": "C:\\x"}]})[0].ulaz == "C:\\x"

    assert wf.validate_rule(wf.Rule()) is not None
    assert wf.validate_rule(wf.Rule(ulaz=str(WORK / "nema"))) is not None
    assert wf.validate_rule(wf.Rule(ulaz=str(WORK), cilj="gif")) is not None
    assert wf.validate_rule(wf.Rule(ulaz=str(WORK), cilj="docx", filter=[".docx"])) is not None
    assert wf.validate_rule(wf.Rule(ulaz=str(WORK), cilj="docx", izlaz="relativno")) is not None
    assert wf.validate_rule(wf.Rule(ulaz=str(WORK), cilj="docx", izlaz=str(WORK / "izlaz"))) is None
    assert wf.validate_rule(office) is None

    a = wf.Rule(ulaz=str(WORK), cilj="docx")
    b = wf.Rule(ulaz=str(WORK) + "\\", cilj="xlsx")
    assert wf.validate_rules([a, b]) is None                    # oba ostavljaju original
    b.posle = wf.AFTER_MOVE
    assert wf.validate_rules([a, b]) is not None                # jedno bi pomerilo fajl drugom
    b.ukljuceno = False
    assert wf.validate_rules([a, b]) is None
    c = wf.Rule(ulaz=str(WORK), cilj="pdf", posle=wf.AFTER_DELETE)
    assert wf.validate_rules([a, c]) is None                    # različiti fajlovi (.pdf / Office)
    d = wf.Rule(ulaz=str(WORK.parent), cilj="png", podfascikle=True, posle=wf.AFTER_MOVE)
    assert wf.validate_rules([a, d]) is not None                # d vidi i WORK kroz podfascikle


# ---------------------------------------------------------------------- praćenje

def test_detection(native: bool):
    tag = "n" if native else "p"
    src, state = WORK / f"in_{tag}", WORK / f"st_{tag}.json"
    write(src / "staro.pdf")
    write(src / "sub" / "dublje.pdf")
    sink = Sink()
    rule = wf.Rule(ulaz=str(src), cilj="docx", posle=wf.AFTER_MOVE)
    w = make_watcher(sink, state, native=native, poll=0.3)
    w.apply_settings(wf.rules_to_settings([rule], {wf.KEY_ON: True}))
    try:
        assert w.running
        if native:
            assert wait_until(lambda: w.status()[rule.id]["nacin"] == "native"), w.status()
        else:
            assert wait_until(lambda: w.status()[rule.id]["nacin"] == "poll"), w.status()

        # privremeni fajlovi i fajlovi koji nisu PDF se ne diraju
        write(src / "~$privremeno.pdf")
        write(src / "skida.pdf.crdownload")
        write(src / "x.tmp")
        write(src / "beleska.docx")
        write(src / "novo.pdf")
        assert wait_until(lambda: "novo.pdf" in sink.names(), 6), sink.names()
        p, target, out = sink.items[0]
        assert p == src / "novo.pdf" and target == "docx" and out is None

        # preuzimanje: .crdownload se preimenuje u .pdf
        os.replace(src / "skida.pdf.crdownload", src / "skida.pdf")
        assert wait_until(lambda: "skida.pdf" in sink.names(), 6), sink.names()

        # fajl koji raste ne ide u red dok ne prestane da raste
        grow = src / "raste.pdf"
        with open(grow, "wb") as f:
            for _ in range(6):
                f.write(PDF)
                f.flush()
                time.sleep(0.2)
                assert "raste.pdf" not in sink.names()
        assert wait_until(lambda: "raste.pdf" in sink.names(), 6)

        # zaključan fajl (neko ga još piše) čeka da se oslobodi
        import win32file

        locked = src / "zakljucan.pdf"
        h = win32file.CreateFile(str(locked), win32file.GENERIC_WRITE, 0, None, win32file.CREATE_ALWAYS, 0, None)
        win32file.WriteFile(h, PDF)
        time.sleep(1.5)
        assert "zakljucan.pdf" not in sink.names()
        h.Close()
        assert wait_until(lambda: "zakljucan.pdf" in sink.names(), 6)

        time.sleep(1.0)
        names = sink.names()
        assert sorted(names) == ["novo.pdf", "raste.pdf", "skida.pdf", "zakljucan.pdf"], names  # bez duplikata
        assert w.status()[rule.id]["nacin"] == ("native" if native else "poll")

        # kraj posla: original ide u „Obrađeno“, rezultat se pamti; „Obrađeno“ se ne prati
        result = write(src / "novo.docx", b"PK rezultat")
        assert w.finished(src / "novo.pdf", result, ok=True) == "premesten"
        assert not (src / "novo.pdf").exists() and (src / wf.DONE_DIR / "novo.pdf").exists()
        assert w.finished(src / "skida.pdf", None, ok=False) is None          # greška: original ostaje
        assert (src / "skida.pdf").exists()
        assert w.finished(src / "nije_iz_pracenja.pdf", None) is None
        assert w.status()[rule.id]["obradjeno"] == 1
        write(src / wf.DONE_DIR / "rucno.pdf")
        time.sleep(1.5)
        assert sorted(sink.names()) == ["novo.pdf", "raste.pdf", "skida.pdf", "zakljucan.pdf"], sink.names()
    finally:
        w.stop()
    assert not w.running

    # posle ponovnog pokretanja: obrađeni i stari se ne ponavljaju, a stigli dok nije radio — da
    write(src / "dok_je_ugaseno.pdf")
    sink2 = Sink()
    w2 = make_watcher(sink2, state, native=native, poll=0.3)
    w2.apply_settings(wf.rules_to_settings([rule], {}))
    try:
        assert wait_until(lambda: "dok_je_ugaseno.pdf" in sink2.names(), 6), sink2.names()
        # raste/zakljucan su bili u redu kad je app „zatvorena“ (bez finished) -> ponovo u red
        assert wait_until(lambda: {"raste.pdf", "zakljucan.pdf"} <= set(sink2.names()), 6), sink2.names()
        time.sleep(1.0)
        assert "staro.pdf" not in sink2.names() and "skida.pdf" not in sink2.names(), sink2.names()
        assert "dublje.pdf" not in sink2.names()                               # podfascikle isključene
        assert len(sink2.names()) == len(set(sink2.names())), sink2.names()
    finally:
        w2.stop()


def test_options():
    src, out, state = WORK / "in_o", WORK / "izlaz_o", WORK / "st_o.json"
    write(src / "postojeci.pdf")
    write(src / "a" / "u_podfascikli.pdf")
    write(src / wf.DONE_DIR / "vec_obradjen.pdf")
    write(src / "tabela.pdf")
    sink = Sink(fail_on={"pun_red.pdf"})
    r_docx = wf.Rule(ulaz=str(src), cilj="docx", postojece=True, podfascikle=True, izlaz=str(out))
    r_xlsx = wf.Rule(ulaz=str(src), cilj="xlsx", filter=[".pdf"])      # isti fajlovi, drugi cilj
    w = make_watcher(sink, state)
    w.apply_settings(wf.rules_to_settings([r_docx, r_xlsx], {}))
    try:
        assert wait_until(lambda: {"postojeci.pdf", "u_podfascikli.pdf", "tabela.pdf"} <= set(sink.names("docx")))
        assert all(o == out for _, tg, o in sink.items if tg == "docx") and out.is_dir()   # izlaz se pravi sam
        time.sleep(0.8)
        assert "vec_obradjen.pdf" not in sink.names()
        assert sink.names("xlsx") == []                  # r_xlsx nije „postojece“: stari fajlovi se ne diraju

        write(src / "novi.pdf")
        write(src / "pun_red.pdf")
        assert wait_until(lambda: sink.names("xlsx") == ["novi.pdf"] and "novi.pdf" in sink.names("docx"))
        time.sleep(0.8)
        assert "pun_red.pdf" not in sink.names()
        assert w.state.entry(r_docx.id, src / "pun_red.pdf")["vrsta"] == "greska"   # ne pokušava u krug

        # dva pravila nad istim fajlom: „posle“ tek kad su oba gotova
        w.rules[r_docx.id].posle = wf.AFTER_MOVE
        assert w.finished(src / "novi.pdf", out / "novi.docx", target="docx") is None
        assert (src / "novi.pdf").exists() and w.state.entry(r_docx.id, src / "novi.pdf")["vrsta"] == "obradjen"
        assert w.state.entry(r_xlsx.id, src / "novi.pdf")["vrsta"] == "u_redu"
        assert w.finished(src / "novi.pdf", src / "novi.xlsx", target="xlsx") == "premesten"   # sad oba gotova
        assert not (src / "novi.pdf").exists() and (src / wf.DONE_DIR / "novi.pdf").exists()
        assert w.finished(src / "novi.pdf", None, target="xlsx") is None                 # već završeno

        # rezultat u praćenoj fascikli (izlaz „pored“) ne obrađuje drugo pravilo
        res = write(src / "rezultat.pdf")
        w.state.mark("*", res, "rezultat")
        time.sleep(1.0)
        assert "rezultat.pdf" not in sink.names()

        # isključeno praćenje zaustavlja sve
        w.apply_settings({wf.KEY_ON: False, wf.KEY_RULES: [r_docx.to_dict()]})
        assert not w.running
        w.apply_settings({wf.KEY_RULES: [dict(r_docx.to_dict(), ukljuceno=False)]})
        assert not w.running
    finally:
        w.stop()

    # nepostojeća fascikla: stanje „nema“, bez pada
    w = make_watcher(Sink(), WORK / "st_x.json")
    ghost = wf.Rule(ulaz=str(WORK / "ne_postoji"), cilj="docx")
    w.apply_settings(wf.rules_to_settings([ghost], {}))
    try:
        assert wait_until(lambda: w.status()[ghost.id]["nacin"] == "nema")
        assert w.status()[ghost.id]["greska"]
    finally:
        w.stop()


def test_after_actions():
    src = WORK / "in_a"
    w = make_watcher(Sink(), WORK / "st_a.json")
    rule = wf.Rule(ulaz=str(src), cilj="docx", posle=wf.AFTER_DELETE)
    calls = []
    orig = wf.send_to_recycle_bin
    try:
        wf.send_to_recycle_bin = lambda p: calls.append(p) or False      # disk bez Korpe
        f = write(src / "a.pdf")
        assert w._after(rule, f) == "premesten" and (src / wf.DONE_DIR / "a.pdf").exists() and calls == [f]
        f = write(src / "a.pdf")                                          # isto ime još jednom: dobija broj
        assert w._after(rule, f) == "premesten" and (src / wf.DONE_DIR / "a (1).pdf").exists()

        def fake_recycle(p):
            calls.append(p)
            p.unlink()
            return True
        wf.send_to_recycle_bin = fake_recycle
        f = write(src / "b.pdf")
        assert w._after(rule, f) == "obrisan" and not f.exists()
        assert w._after(wf.Rule(ulaz=str(src), posle=wf.AFTER_KEEP), write(src / "c.pdf")) is None
        assert (src / "c.pdf").exists()
    finally:
        wf.send_to_recycle_bin = orig
        w.stop()
    # mreža i USB nemaju Korpu: ništa se ne briše
    assert wf.send_to_recycle_bin(Path(r"\\server\share\x.pdf")) is False

    # stanje: zapis ostaje čitljiv i posle oštećenog fajla
    bad = WORK / "pokvareno.json"
    bad.write_text("{nije json", encoding="utf-8")
    st = wf.State(bad)
    assert st.files == {}
    st.mark("r1", src / "c.pdf", "obradjen")
    st.save()
    assert wf.State(bad).entry("r1", src / "c.pdf")["vrsta"] == "obradjen"


def test_exclusive_open():
    import win32file

    f = write(WORK / "ex.pdf")
    assert wf.can_open_exclusive(f)
    h = win32file.CreateFile(str(f), win32file.GENERIC_READ, win32file.FILE_SHARE_READ, None,
                             win32file.OPEN_EXISTING, 0, None)
    try:
        assert not wf.can_open_exclusive(f)
    finally:
        h.Close()
    assert not wf.can_open_exclusive(WORK / "nema.pdf")


# ---------------------------------------------------------------------- pokretanje sa Windowsom

def _delete_tree(path: str):
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ | winreg.KEY_WRITE)
    except FileNotFoundError:
        return
    with key:
        while True:
            try:
                child = winreg.EnumKey(key, 0)
            except OSError:
                break
            _delete_tree(rf"{path}\{child}")
    winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)


def test_autostart():
    exe = r"C:\Program Files\Konverter fajlova\Konverter fajlova.exe"
    try:
        assert not wf.is_autostart_enabled(key=TEST_RUN)
        cmd = wf.enable_autostart(exe, key=TEST_RUN)
        assert cmd == f'"{exe}" --pozadina'
        assert wf.autostart_command_registered(key=TEST_RUN) == cmd and wf.is_autostart_enabled(key=TEST_RUN)
        assert wf.disable_autostart(key=TEST_RUN) and not wf.is_autostart_enabled(key=TEST_RUN)
        assert wf.disable_autostart(key=TEST_RUN) is False

        assert wf.apply_autostart({wf.KEY_AUTOSTART: True}, exe, key=TEST_RUN)
        assert wf.is_autostart_enabled(key=TEST_RUN)
        assert not wf.apply_autostart({}, exe, key=TEST_RUN) and not wf.is_autostart_enabled(key=TEST_RUN)

        dev = wf.autostart_command()                              # iz izvornog koda: pythonw + app.pyw
        assert dev.endswith('app.pyw" --pozadina') and dev.startswith('"')
    finally:
        _delete_tree(TEST_BASE + r"\pracenje")
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, TEST_BASE)  # samo ako je prazan (drugi testovi)
        except OSError:
            pass


# ---------------------------------------------------------------------- interfejs

def test_ui():
    import tkinter as tk

    import settings_dialog
    import ui_common
    import watch_ui
    from i18n import t

    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    ui_common.SETTINGS_FILE = WORK / "podesavanja.json"
    try:
        src = WORK / "ui_in"
        src.mkdir(exist_ok=True)
        r1 = wf.Rule(ulaz=str(src), cilj="docx")
        r2 = wf.Rule(ulaz=str(src), cilj="pdf", izlaz=str(WORK / "ui_out"), posle=wf.AFTER_MOVE, ukljuceno=False)
        settings = wf.rules_to_settings([r1, r2], {wf.KEY_ON: True, "drugo": 5})

        sec = watch_ui.WatchSection(root, settings)
        sec.pack()
        root.update_idletasks()
        assert sec.tree.get_children() == (r1.id, r2.id)
        assert sec.tree.item(r1.id, "values")[0] == "✓" and sec.tree.item(r2.id, "values")[0] == "–"
        assert "Word" in sec.tree.item(r1.id, "values")[2] and "PDF" in sec.tree.item(r2.id, "values")[2]
        assert not sec.btn_edit.enabled
        sec.tree.selection_set(r2.id)
        root.update()
        assert sec.btn_edit.enabled and sec.btn_toggle.cget("text") == t("Uključi")
        sec.toggle()
        assert sec.rules[1].ukljuceno and sec.tree.item(r2.id, "values")[0] == "✓"
        assert sec.validate() is None              # r2 premešta, ali prati druge fajlove (Office)
        sec.toggle()

        new = wf.Rule(ulaz=str(src), cilj="png")
        sec.editor = lambda parent, rule: new if rule is None else wf.Rule.from_dict(dict(rule.to_dict(), cilj="xlsx"))
        sec.add()
        assert sec.tree.get_children()[-1] == new.id and sec.tree.selection() == (new.id,)
        sec.tree.selection_set(r1.id)
        root.update()
        sec.edit()
        assert sec.rules[0].cilj == "xlsx" and sec.rules[0].id == r1.id
        sec.tree.selection_set(new.id)
        root.update()
        sec.remove()
        assert [r.id for r in sec.rules] == [r1.id, r2.id] and sec.tree.selection() == (r2.id,)
        sec.autostart.set(True)
        out = {}
        sec.collect(out)
        assert out[wf.KEY_ON] is True and out[wf.KEY_AUTOSTART] is True
        assert [d["cilj"] for d in out[wf.KEY_RULES]] == ["xlsx", "pdf"]
        sec.editor = lambda parent, rule: None      # Otkaži ne menja ništa
        sec.add()
        assert len(sec.rules) == 2
        for r in list(sec.rules):
            sec.tree.selection_set(r.id)
            root.update()
            sec.remove()
        assert not sec.rules and sec.empty.winfo_manager() == "place" and not sec.btn_remove.enabled
        sec.destroy()

        # dijalog za pravilo
        dlg = watch_ui.RuleDialog(root, None)
        root.update()
        assert dlg.filter.get() == wf.format_filter(wf.default_filter("pdf"))
        assert ("png" in dlg.target.labels) == wf.png_supported()   # PNG tek kad converter ume (#08)
        png_dlg = watch_ui.RuleDialog(root, wf.Rule(ulaz=str(src), cilj="png"))
        assert "png" in png_dlg.target.labels
        png_dlg.destroy()
        dlg.target.select("docx")
        assert dlg.filter.get() == ".pdf"                  # podrazumevani filter prati cilj
        dlg.filter.set(".pdf .docx")
        dlg.target.select("xlsx")
        assert dlg.filter.get() == ".pdf .docx"            # ručno upisan filter ostaje
        dlg._ok()
        assert dlg.winfo_exists() and dlg.error.cget("text")   # nema fascikle
        dlg.src.set(str(src))
        dlg._ok()
        assert dlg.winfo_exists() and ".docx" in dlg.error.cget("text")   # Excel se ne pravi od .docx
        dlg.filter.set("pdf")
        dlg.out_mode.select("fascikla")
        assert dlg.out_row.winfo_manager() == "pack"
        dlg._ok()
        assert dlg.winfo_exists() and dlg.error.cget("text")   # izabrano „U fasciklu“, a prazno
        dlg.out.set(str(WORK / "ui_out"))
        dlg.after_seg.select(wf.AFTER_DELETE)
        dlg.sub.set(True)
        dlg._ok()
        res = dlg.result
        assert res is not None and not dlg.winfo_exists()
        assert (res.ulaz, res.cilj, res.filter, res.izlaz, res.posle, res.podfascikle) == \
            (str(src), "xlsx", [], str(WORK / "ui_out"), wf.AFTER_DELETE, True)

        dlg = watch_ui.RuleDialog(root, res)
        root.update()
        assert dlg.target.value == "xlsx" and dlg.out_mode.value == "fascikla" and dlg.after_seg.value == "obrisi"
        dlg.out_mode.select("pored")
        dlg._ok()
        assert dlg.result.id == res.id and dlg.result.izlaz == "" and res.izlaz   # original nije menjan

        # modalno: edit_rule čeka zatvaranje (ovde Esc posle pola sekunde)
        def press_escape():
            for wdg in root.winfo_children():
                if isinstance(wdg, watch_ui.RuleDialog):
                    wdg.event_generate("<Escape>")
        root.after(600, press_escape)
        assert watch_ui.edit_rule(root, res) is None

        # u pravom dijalogu podešavanja: Sačuvaj dopisuje svoje ključeve, tuđi ostaju
        ui_common.save_settings(settings)
        d = settings_dialog.SettingsDialog(root)
        frame = d.add_section(t("Praćenje fascikli"), watch_ui.WatchSection)
        d.show(t("Praćenje fascikli"))
        root.update()
        assert isinstance(frame, watch_ui.WatchSection) and len(frame.rules) == 2
        frame.on.set(False)
        d.save()
        saved = ui_common.load_settings()
        assert saved["drugo"] == 5 and saved[wf.KEY_ON] is False and len(saved[wf.KEY_RULES]) == 2

        assert watch_ui.tray_available() == (watch_ui.start_tray(root, lambda: None, lambda: None) is not None)
        if os.environ.get("KF_KEEP"):
            _snapshot(root, watch_ui, settings_dialog, t, settings)
    finally:
        root.destroy()


def _snapshot(root, watch_ui, settings_dialog, t, settings):
    """Samo sa KF_KEEP=1: slike prozora (ne celog ekrana) u %TEMP%\\kf_pracenje."""
    import ctypes

    from PIL import ImageGrab

    def grab(win, name):
        win.update()
        time.sleep(0.4)
        win.update()
        x, y = win.winfo_rootx(), win.winfo_rooty()
        ImageGrab.grab(bbox=(x, y, x + win.winfo_width(), y + win.winfo_height()), all_screens=True).save(WORK / name)

    ctypes.windll.shcore.SetProcessDpiAwareness(1)
    d = settings_dialog.SettingsDialog(root)
    d.add_section(t("Praćenje fascikli"), watch_ui.WatchSection)
    d.show(t("Praćenje fascikli"))
    grab(d, "podesavanja.png")
    dlg = watch_ui.RuleDialog(d, wf.rules_from_settings(settings)[1])
    grab(dlg, "pravilo.png")
    dlg.destroy()
    d.destroy()


def main():
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True)
    try:
        test_rules()
        test_exclusive_open()
        test_detection(native=True)
        test_detection(native=False)
        test_options()
        test_after_actions()
        test_autostart()
        test_ui()
    finally:
        if not os.environ.get("KF_KEEP"):
            shutil.rmtree(WORK, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
