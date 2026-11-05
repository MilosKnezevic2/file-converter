"""Testovi za istoriju konverzija (history, history_window).

    py -I -X utf8 konverter\\tests\\test_istorija.py
"""

from __future__ import annotations

import ctypes
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from datetime import datetime, timedelta
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE))
import history as hist  # noqa: E402

WORK = Path(tempfile.gettempdir()) / "kf_istorija"


def fresh(name: str, **kw) -> hist.History:
    path = WORK / name
    path.unlink(missing_ok=True)
    return hist.History(path, **kw)


def make_file(name: str, size: int = 100) -> Path:
    p = WORK / "fajlovi" / name
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(b"x" * size)
    return p


def test_add_load():
    h = fresh("osnovno.jsonl")
    src, dst = make_file("Izveštaj Šašić.pdf", 2048), make_file("Izveštaj Šašić.docx", 4096)
    rec = h.add(source=src, result=dst, source_kind="pdf", target="docx", status=hist.DONE, duration=1.234,
                strane="1-3")
    assert len(rec["id"]) == 12 and rec["source_size"] == 2048 and rec["result_size"] == 4096
    assert rec["duration"] == 1.23 and rec["strane"] == "1-3" and rec["time"].startswith(str(datetime.now().year))
    h.add(source=make_file("tabela.pdf"), target="xlsx", status=hist.ERROR, error="Puklo\nna strani 3",
          duration=0.5, ts=time.time() - 3 * 86400)
    h.add(source=WORK / "nema.pptx", target="pdf", status=hist.CANCELLED, ts=time.time() - 30 * 86400)
    assert "source_size" not in h.load(text="nema")[0]
    recs = h.load()
    assert [r["status"] for r in recs] == [hist.DONE, hist.ERROR, hist.CANCELLED], recs
    assert h.load(limit=2) == recs[:2]
    assert [r["status"] for r in h.load(status=hist.STATUS_OK)] == [hist.DONE]
    assert [r["status"] for r in h.load(status=hist.STATUS_ERROR)] == [hist.ERROR]
    assert len(h.load(period=hist.PERIOD_TODAY)) == 1
    assert len(h.load(period=hist.PERIOD_WEEK)) == 2
    assert len(h.load(period=hist.PERIOD_ALL)) == 3
    # pretraga: bez obzira na velika slova i dijakritike, po imenu, fascikli i grešci
    assert len(h.search("sasic")) == 1 and len(h.search("ŠAŠIĆ")) == 1
    assert len(h.search("strani 3")) == 1 and len(h.search("fajlovi")) == 2 and h.search("zzz") == []
    assert h.load(status=hist.STATUS_ERROR, text="sasic") == []
    # uklanjanje i brisanje
    assert h.remove([recs[1]["id"], "nepostojeci"]) == 1 and h.count() == 2 and h.count(cached=True) == 2
    h.clear()
    assert h.load() == [] and h.count() == 0 and not h.path.exists()
    h.clear()  # i kad fajla nema
    assert hist.History(WORK / "nema" / "x.jsonl").load() == []


def test_corrupt_lines():
    h = fresh("osteceno.jsonl")
    h.add(source="a.pdf", target="docx", status=hist.DONE)
    with open(h.path, "ab") as f:
        f.write(b"ovo nije json\n[1, 2]\n{\"ts\": \"juce\"}\n\xff\xfe\n\n")
        f.write(b'{"source": "b.pdf", "status": "done", "ts": 5}\n')  # stari zapis bez id-a
        f.write(b'{"source": "prekinut.pdf", "sta')  # pad usred upisa
    recs = h.load()
    assert [Path(r["source"]).name for r in recs] == ["a.pdf", "b.pdf"], recs
    legacy = recs[1]["id"]
    assert legacy.startswith("h") and h.load()[1]["id"] == legacy  # stabilan id
    h.add(source="c.pdf", target="docx", status=hist.DONE)
    assert [Path(r["source"]).name for r in h.load()] == ["c.pdf", "a.pdf", "b.pdf"]
    assert h.remove([legacy]) == 1
    assert [Path(r["source"]).name for r in h.load()] == ["c.pdf", "a.pdf"]
    for line in h.path.read_text(encoding="utf-8").splitlines():  # prepisivanje izbacuje oštećene redove
        json.loads(line)


def test_trim():
    h = fresh("skracivanje.jsonl", max_records=50)
    for i in range(130):
        h.add(source=f"f{i:03}.pdf", target="docx", status=hist.DONE, ts=1_700_000_000 + i)
    n = h.count()
    assert 50 <= n <= 50 + 20, n
    names = [Path(r["source"]).name for r in h.load()]
    assert names[0] == "f129.pdf" and "f000.pdf" not in names
    assert len(h.path.read_text(encoding="utf-8").splitlines()) == n
    assert not h.path.with_name(h.path.name + ".tmp").exists()


def test_threads():
    path = WORK / "niti.jsonl"
    path.unlink(missing_ok=True)
    errors = []

    def worker(k):
        h = hist.History(path, max_records=300)  # svaki thread svoj objekat, ista brava
        try:
            for i in range(100):
                h.add(source=f"t{k}-{i}.pdf", target="docx", status=hist.DONE)
                if i % 25 == 0:
                    h.load(limit=5)
        except Exception as e:  # pragma: no cover
            errors.append(e)

    threads = [threading.Thread(target=worker, args=(k,)) for k in range(8)]
    for th in threads:
        th.start()
    for th in threads:
        th.join()
    assert not errors, errors
    lines = path.read_text(encoding="utf-8").splitlines()
    assert all(json.loads(x)["source"] for x in lines)
    assert 300 <= len(lines) <= 320, len(lines)
    ids = [json.loads(x)["id"] for x in lines]
    assert len(set(ids)) == len(ids)


def test_record_and_env():
    h = fresh("record.jsonl")
    src = make_file("prezentacija.pdf")
    rec = hist.record(src, "pptx", hist.DONE, result=WORK / "fajlovi" / "nema.pptx", mode="images",
                      duration=2, history=h)
    assert rec["source_kind"] == "pdf" and rec["mode"] == "images" and "result_size" not in rec
    rec = hist.record(make_file("pismo.docx"), "pdf", hist.ERROR, result="x.pdf", error="Word je zauzet",
                      history=h)
    assert rec["source_kind"] == "docx" and "result" not in rec and rec["error"] == "Word je zauzet"
    assert hist.record("a.pdf", "docx", hist.DONE, error="x" * 5000, history=h)["error"] == "x" * hist.MAX_ERROR_LEN
    # istorija ne sme da obori konverziju: fascikla umesto fajla -> None, bez izuzetka
    folder = WORK / "fascikla.jsonl"
    folder.mkdir(exist_ok=True)
    assert hist.record("a.pdf", "docx", hist.DONE, history=hist.History(folder)) is None
    # putanja iz promenljive okruženja (za samotest gotove aplikacije)
    env_path = WORK / "env.jsonl"
    env = dict(os.environ, KONVERTER_ISTORIJA=str(env_path))
    code = ("import sys; sys.path.insert(0, sys.argv[1]); import history as h; "
            "h.record('a.pdf', 'docx', 'done'); print(h.HISTORY_FILE, len(h.load()))")
    out = subprocess.run([sys.executable, "-I", "-X", "utf8", "-c", code, str(HERE)], env=env,
                         capture_output=True, text=True, encoding="utf-8", timeout=60)
    assert out.returncode == 0, out.stderr
    assert out.stdout.strip() == f"{env_path} 1", out.stdout
    assert hist.History(env_path).load()[0]["source"] == "a.pdf"


def test_long_path():
    deep = WORK / ("d" * 120) / ("e" * 120)
    os.makedirs("\\\\?\\" + str(deep), exist_ok=True)
    f = deep / ("f" * 40 + ".pdf")
    with open("\\\\?\\" + str(f), "wb") as fh:
        fh.write(b"1234")
    assert len(str(f)) > 260 and hist.exists(f)
    h = fresh("dugo.jsonl")
    assert h.add(source=f, target="docx", status=hist.ERROR)["source_size"] == 4
    assert not hist.exists(None) and not hist.exists(str(f) + "x")


def test_formatting():
    import history_window as hw
    now = datetime(2026, 11, 5, 15, 0).timestamp()
    assert hw.fmt_time(datetime(2026, 11, 5, 9, 7).timestamp(), now) == "danas 09:07"
    assert hw.fmt_time(datetime(2026, 11, 4, 23, 59).timestamp(), now) == "juče 23:59"
    assert hw.fmt_time(datetime(2026, 1, 2, 3, 4).timestamp(), now) == "02.01.2026. 03:04"
    assert [hw.fmt_duration(x) for x in (None, 0.04, 2.35, 12.4, 65, 3725)] == \
        ["—", "0,0 s", "2,4 s", "12 s", "1 min 05 s", "1 h 02 min"]
    assert [hw.fmt_size(x) for x in (None, 512, 2048, 1536 * 1024, 300 * 1024 * 1024, 3 * 1024 ** 3)] == \
        ["", "512 B", "2,0 KB", "1,5 MB", "300 MB", "3,0 GB"]
    assert hw.conv_label({"source_kind": "pdf", "target": "pptx", "mode": "images"}) == "PDF  →  PowerPoint  (slike)"
    assert hw.conv_label({"source_kind": "xlsx", "target": "pdf", "mode": "editable"}) == "Excel  →  PDF"
    assert hw.conv_label({"target": "zzz"}) == "?  →  ZZZ"


def test_window():
    import tkinter as tk

    import history_window as hw
    import ui_common

    ui_common.SETTINGS_FILE = WORK / "podesavanja.json"
    ui_common.save_settings({"pdf_target": "docx", "out_mode": "same"})
    opened, revealed, redo, asked = [], [], [], []
    hw._startfile = opened.append
    hw._reveal = revealed.append

    h = fresh("prozor.jsonl")
    src_ok, dst_ok = make_file("ugovor.pdf"), make_file("ugovor.docx")
    gone_src = make_file("staro.pdf")
    h.add(source=gone_src, result=WORK / "fajlovi" / "obrisan.docx", source_kind="pdf", target="docx",
          status=hist.DONE, duration=4, ts=time.time() - 2 * 86400)
    gone_src.unlink()
    h.add(source=make_file("tabela.pdf"), source_kind="pdf", target="xlsx", status=hist.ERROR,
          error="Nema tabela u PDF-u.", duration=0.7, ts=time.time() - 60)
    ok = h.add(source=src_ok, result=dst_ok, source_kind="pdf", target="docx", status=hist.DONE, duration=1.5)

    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    try:
        win = hw.open_history(root, on_reconvert=lambda recs: redo.append(recs) or len(recs), history=h)
        root.update()
        assert hw.open_history(root, history=h) is win  # drugi poziv samo podiže isti prozor
        tree = win.tree
        rows = tree.get_children()
        assert list(rows) == [ok["id"], h.load()[1]["id"], h.load()[2]["id"]]
        v = tree.item(rows[0], "values")
        assert v[0].startswith("danas") and v[1] == "ugovor.pdf" and v[2] == "PDF  →  Word"
        assert v[3] == "✓ Gotovo" and v[4] == "1,5 s"
        assert tree.item(rows[1], "values")[3] == "✕ Nema tabela u PDF-u." and tree.item(rows[1], "tags") == ("error",)
        assert tree.item(rows[2], "values")[3] == "Fajl više ne postoji" and tree.item(rows[2], "tags") == ("missing",)
        assert win.info.cget("text") == "Zapisa: 3"

        # dvoklik/Otvori: rezultat; za grešku izvor; nepostojeći se ne otvara
        tree.selection_set(rows[0])
        root.update()
        win.open_selected()
        assert opened == [str(dst_ok)]
        assert "Rezultat: " in win.detail.cget("text") and win.detail_err.cget("text") == ""
        tree.selection_set(rows[1])
        root.update()
        assert "Nema tabela" in win.detail_err.cget("text")
        tree.selection_set(rows[2])
        root.update()
        win.open_selected()
        assert len(opened) == 1 and "ne postoji" in win.info.cget("text")
        assert "više ne postoji" in win.detail_err.cget("text")
        st = win.menu_states()
        assert st == {"open": False, "reveal": True, "reconvert": False, "remove": True}, st
        win.reveal_selected()
        assert revealed == [str(WORK / "fajlovi" / "obrisan.docx")]
        win.reconvert_selected()
        assert redo == [] and "Originalni fajl" in win.info.cget("text")

        # Konvertuj ponovo: samo zapisi čiji izvor postoji
        tree.selection_set(rows)
        root.update()
        assert win.menu_states()["reconvert"] is True
        win.reconvert_selected()
        assert [r["id"] for r in redo[0]] == [rows[0], rows[1]] and "2" in win.info.cget("text")
        assert "Izabrano: 3" in win.detail.cget("text")

        # filteri i pretraga
        win.seg_status.select(hist.STATUS_ERROR)
        assert tree.get_children() == (rows[1],) and win.info.cget("text").startswith("Dodato")
        win.seg_status.select(hist.STATUS_ALL)
        win.seg_period.select(hist.PERIOD_TODAY)
        assert len(tree.get_children()) == 2
        win.seg_period.select(hist.PERIOD_ALL)
        win.search_var.set("UGOVOR")
        root.update()
        assert not win.placeholder.winfo_ismapped()
        root.after(400, root.quit)
        root.mainloop()  # pretraga čeka 250 ms da korisnik završi kucanje
        assert tree.get_children() == (rows[0],)
        win.search_var.set("nepostojece ime")
        win._run_search()
        assert tree.get_children() == () and "filter" in win.empty.cget("text")
        win.search_var.set("")
        win._run_search()
        assert len(tree.get_children()) == 3

        # samostalno osvežavanje kad konverzija u pozadini doda zapis
        hist.record(make_file("novo.docx"), "pdf", hist.DONE, result=make_file("novo.pdf"), duration=0.2, history=h)
        win._watch()
        assert len(tree.get_children()) == 4 and tree.item(tree.get_children()[0], "values")[2] == "Word  →  PDF"

        # uklanjanje iz istorije
        tree.selection_set(rows[1])
        win.remove_selected()
        assert len(tree.get_children()) == 3 and h.count() == 3 and "Uklonjeno" in win.info.cget("text")

        # brisanje cele istorije: pita, i na „Ne“ ništa ne dira
        win.confirm = lambda title, text: asked.append(text) or False
        win.clear_all()
        assert h.count() == 3 and "Broj zapisa: 3" in asked[0]
        win.confirm = lambda title, text: True
        win.clear_all()
        assert h.count() == 0 and tree.get_children() == () and "prazna" in win.empty.cget("text")
        assert not win.btn_clear.enabled

        win.seg_status.select(hist.STATUS_OK)
        win.close()
        s = ui_common.load_settings()
        assert s["istorija_status"] == "ok" and s["pdf_target"] == "docx" and "x" in s["istorija_prozor"]
        win2 = hw.open_history(root, history=h)
        assert win2 is not win and win2.status_filter == "ok"
        win2.close()
    finally:
        root.destroy()


def screenshot(out: Path):
    """Slika samo prozora istorije (za ručnu proveru izgleda)."""
    import tkinter as tk

    from PIL import ImageGrab

    import history_window as hw
    import ui_common

    ctypes.windll.shcore.SetProcessDpiAwareness(1)
    ui_common.SETTINGS_FILE = WORK / "podesavanja.json"
    h = fresh("slika.jsonl")
    now = time.time()
    samples = [("Godišnji izveštaj 2025.pdf", "docx", hist.DONE, None, 3.4, 0),
               ("Prezentacija prodaje.pdf", "pptx", hist.DONE, None, 12.8, 600),
               ("Fakture oktobar.pdf", "xlsx", hist.ERROR, "U PDF-u nema tabela koje mogu da se izvuku.", 1.1, 3600),
               ("Ponuda.docx", "pdf", hist.DONE, None, 2.0, 86400 + 50),
               ("Budžet.xlsx", "pdf", hist.CANCELLED, None, 40, 3 * 86400)]
    for name, target, status, err, dur, ago in samples:
        src = make_file(name)
        res = make_file(Path(name).stem + "." + target) if status == hist.DONE and ago != 600 else \
            WORK / "fajlovi" / (Path(name).stem + "." + target)
        hist.record(src, target, status, result=res, error=err, duration=dur, ts=now - ago, history=h,
                    mode="images" if target == "pptx" else None)
    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    win = hw.open_history(root, history=h)
    win.tree.selection_set(win.tree.get_children()[2])
    root.update()
    time.sleep(0.4)
    root.update()
    x, y = win.winfo_rootx(), win.winfo_rooty()
    img = ImageGrab.grab(bbox=(x, y, x + win.winfo_width(), y + win.winfo_height()))
    if not img.getbbox():  # ekran zaključan ili prozor prekriven: PrintWindow crta samo naš prozor
        img = _print_window(win)
    img.save(out)
    root.destroy()


def _print_window(win):
    import win32gui
    import win32ui
    from PIL import Image

    hwnd = int(win.wm_frame(), 16)
    w, h = win.winfo_width(), win.winfo_height()
    src = win32ui.CreateDCFromHandle(win32gui.GetWindowDC(hwnd))
    mem = src.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(src, w, h)
    mem.SelectObject(bmp)
    ctypes.windll.user32.PrintWindow(hwnd, mem.GetSafeHdc(), 3)  # PW_CLIENTONLY | PW_RENDERFULLCONTENT
    info = bmp.GetInfo()
    img = Image.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), bmp.GetBitmapBits(True), "raw", "BGRX", 0, 1)
    mem.DeleteDC()
    src.DeleteDC()
    win32gui.DeleteObject(bmp.GetHandle())
    return img


def main():
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True)
    try:
        if sys.argv[1:2] == ["--slika"]:
            screenshot(Path(sys.argv[2]))
            print("slika:", sys.argv[2])
            return
        for test in (test_add_load, test_corrupt_lines, test_trim, test_threads, test_record_and_env,
                     test_long_path, test_formatting, test_window):
            test()
            print("ok ", test.__name__)
    finally:
        shutil.rmtree("\\\\?\\" + str(WORK), ignore_errors=True)
    assert not WORK.exists()
    print("OK")


if __name__ == "__main__":
    main()
