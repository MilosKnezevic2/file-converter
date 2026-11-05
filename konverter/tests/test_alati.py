"""Test PDF alata (pdf_tools.py) i prozora „PDF alati“ (tools_window.py).

    py -I -X utf8 konverter\\tests\\test_alati.py
"""

from __future__ import annotations

import io
import os
import shutil
import sys
import time
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import pymupdf  # noqa: E402

import pdf_tools as pt  # noqa: E402
import ui_common  # noqa: E402

TMP = Path(os.environ.get("TEMP", "C:/Temp")) / "kf_alati"


def make_pdf(path: Path, n: int, label: str, photo: bool = False, toc: bool = True) -> Path:
    doc = pymupdf.open()
    for i in range(n):
        page = doc.new_page()
        page.insert_text((72, 72), f"{label}-{i + 1}", fontsize=20)
        if photo:  # šum se loše pakuje bez gubitka, kao prava fotografija; 1200 px na 300 pt = 288 dpi
            from PIL import Image

            img = Image.merge("RGB", [Image.effect_noise((1200, 900), 30 + 10 * k) for k in range(3)])
            buf = io.BytesIO()
            img.save(buf, "PNG")
            page.insert_image(pymupdf.Rect(72, 100, 372, 325), stream=buf.getvalue())
    if toc:
        doc.set_toc([[1, "Uvod", 1], [2, "Detalji", min(2, n)]])
    doc.save(path, deflate=True)
    doc.close()
    return path


def labels(path: Path) -> list[str]:
    with pymupdf.open(path) as doc:
        return [p.get_text().split()[0] for p in doc]


def rotations(path: Path) -> list[int]:
    with pymupdf.open(path) as doc:
        return [p.rotation for p in doc]


def expect_error(fn, *a, **kw):
    try:
        fn(*a, **kw)
    except pt.ToolError as e:
        return str(e)
    raise AssertionError(f"{fn.__name__} je trebalo da baci ToolError")


# ------------------------------------------------------------------ pdf_tools

def test_functions():
    a = make_pdf(TMP / "a.pdf", 3, "A")
    b = make_pdf(TMP / "b.pdf", 5, "B")

    assert pt.parse_ranges("1-3, 5; 8-", 10) == [(1, 3), (5, 5), (8, 10)]
    assert pt.parse_ranges("-2, 4–3", 10) == [(1, 2), (3, 4)]
    assert pt.parse_pages("3, 1-2, 2", 5) == [3, 1, 2]
    for bad in ("", "x", "0-2", "1-11", "5,,a"):
        expect_error(pt.parse_ranges, bad, 10)
    assert pt.human_size(512) == "512 B" and pt.human_size(1536) == "1,5 KB"

    m = pt.merge([a, b], TMP / "m.pdf")
    assert labels(m) == ["A-1", "A-2", "A-3", "B-1", "B-2", "B-3", "B-4", "B-5"]
    with pymupdf.open(m) as doc:
        assert doc.get_toc() == [[1, "a", 1], [2, "Uvod", 1], [3, "Detalji", 2],
                                 [1, "b", 4], [2, "Uvod", 4], [3, "Detalji", 5]], doc.get_toc()
    m2 = pt.merge([a, b], TMP / "m2.pdf", bookmarks=False)
    with pymupdf.open(m2) as doc:
        assert doc.get_toc() == []
    expect_error(pt.merge, [a], TMP / "x.pdf")

    parts = pt.split_every(m, 3, TMP / "every")
    assert [p.name for p in parts] == ["m_1-3.pdf", "m_4-6.pdf", "m_7-8.pdf"]
    assert labels(parts[2]) == ["B-4", "B-5"]
    calls = []
    parts = pt.split_ranges(m, "2, 4-5, 7-", TMP / "ranges", progress=lambda d, n: calls.append((d, n)))
    assert [p.name for p in parts] == ["m_2.pdf", "m_4-5.pdf", "m_7-8.pdf"]
    assert labels(parts[1]) == ["B-1", "B-2"] and calls[-1] == (3, 3)
    parts = pt.split_ranges(m, [(1, 1)], TMP / "ranges")
    assert parts[0].name == "m_1 (1).pdf" or parts[0].name == "m_1.pdf"
    expect_error(pt.split_ranges, m, "1-20", TMP)
    expect_error(pt.split_every, m, 0, TMP)

    e = pt.extract(m, [8, 1, 4], TMP / "e.pdf")
    assert labels(e) == ["B-5", "A-1", "B-1"]
    r = pt.reorder(m, [2, 1, 3], TMP / "r.pdf")
    assert labels(r) == ["A-2", "A-1", "A-3"]

    d = TMP / "d.pdf"
    shutil.copyfile(m, d)
    pt.delete_pages(d, [1, 8])  # bez dst menja sam fajl
    assert labels(d) == ["A-2", "A-3", "B-1", "B-2", "B-3", "B-4"]
    expect_error(pt.delete_pages, d, range(1, 7))
    expect_error(pt.delete_pages, d, [99])

    rot = pt.rotate_pages(d, [1, 2], 90, TMP / "rot.pdf")
    assert rotations(rot) == [90, 90, 0, 0, 0, 0]
    pt.rotate_pages(rot, None, -90)
    assert rotations(rot) == [0, 0, 270, 270, 270, 270]
    expect_error(pt.rotate_pages, rot, [1], 45)

    # ponovljena strana sa različitim rotacijama mora biti posebna kopija
    dup = pt.rebuild(m, [(3, 90), (1, 0), (1, 180), (2, -90)], TMP / "dup.pdf")
    assert labels(dup) == ["A-3", "A-1", "A-1", "A-2"]
    assert rotations(dup) == [90, 0, 180, 270]
    with pymupdf.open(dup) as doc:
        assert all(1 <= e[2] <= doc.page_count for e in doc.get_toc())

    with pymupdf.open(a) as doc:
        png = pt.thumbnail_png(doc, 1, 100, 90)
        pix = pymupdf.Pixmap(png)
        assert max(pix.width, pix.height) <= 101 and pix.width > pix.height  # rotirana uspravna strana

    enc = TMP / "enc.pdf"
    with pymupdf.open(a) as doc:
        doc.save(enc, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="tajna", owner_pw="vlasnik")
    assert "lozink" in expect_error(pt.merge, [a, enc], TMP / "x.pdf")
    (TMP / "lazni.pdf").write_text("nije pdf", encoding="utf-8")
    expect_error(pt.page_count, TMP / "lazni.pdf")
    assert not list(TMP.glob("~kf*")), "ostali su privremeni fajlovi"

    photo = make_pdf(TMP / "foto.pdf", 3, "F", photo=True)
    sizes = {}
    for level in pt.LEVELS:
        old, new = pt.compress(photo, TMP / f"c_{level}.pdf", level)
        assert old == photo.stat().st_size and new == (TMP / f"c_{level}.pdf").stat().st_size
        assert new <= old
        assert labels(TMP / f"c_{level}.pdf") == ["F-1", "F-2", "F-3"]
        sizes[level] = new
    assert sizes["jaka"] < sizes["srednja"] < sizes["niska"], sizes
    assert sizes["jaka"] < photo.stat().st_size * 0.2, sizes
    for level, want in (("niska", 1200), ("srednja", 625), ("jaka", 400)):  # 1200 px · cilj / 288 dpi
        with pymupdf.open(TMP / f"c_{level}.pdf") as doc:
            widths = {w for _, _, w, *_ in doc[0].get_images(full=True)}
            assert widths == {want}, (level, widths)
    expect_error(pt.compress, photo, TMP / "x.pdf", "ekstremna")
    # već optimalan fajl: kopija originala, iste veličine
    small = pt.compress(TMP / "c_jaka.pdf", TMP / "c_opet.pdf", "niska")
    assert small[1] <= small[0] and (TMP / "c_opet.pdf").exists()
    print("pdf_tools: OK", {k: pt.human_size(v) for k, v in sizes.items()},
          "original", pt.human_size(photo.stat().st_size))


# ------------------------------------------------------------------ prozor

def pump(root: tk.Tk, cond, timeout: float = 30.0):
    end = time.time() + timeout
    while not cond():
        if time.time() > end:
            raise AssertionError("isteklo vreme čekanja")
        root.update()
        time.sleep(0.01)
    root.update()


def test_window():
    ui_common.SETTINGS_FILE = TMP / "podesavanja.json"  # ne diramo prava podešavanja
    ui_common.save_settings({"pdf_target": "docx", "out_mode": "same"})
    import tools_window as tw

    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)

    made = []

    class Extra(tk.Frame):
        def __init__(self, parent, win):
            super().__init__(parent, bg=ui_common.C["bg"])
            made.append(win)
            tk.Label(self, text="dodatak").pack()

    tw.register_tool("zig", "Vodeni žig", Extra, icon="\uE7C3")
    tw.register_tool("zig", "Duplikat", Extra)
    win = tw.open_tools(root)
    win.withdraw()
    assert tw.open_tools(root) is win
    win.withdraw()
    assert list(win._tools) == ["merge", "split", "pages", "compress", "zig"]
    win.show("zig")
    assert made == [win] and win.current == "zig"
    win.add_tool("zig2", "Brojevi strana", Extra)
    win.show("zig2")
    assert len(made) == 2
    assert ui_common.load_settings()["alati_tool"] == "zig2"
    assert ui_common.load_settings()["pdf_target"] == "docx", "podešavanja glavnog prozora su pregažena"

    a, b, m = TMP / "a.pdf", TMP / "b.pdf", TMP / "m.pdf"

    # Spoji
    out = TMP / "ui"
    out.mkdir(exist_ok=True)
    win.add_files([a, b, TMP / "lazni.txt"], "merge")
    merge = win.frame("merge")
    assert win.current == "merge" and len(merge.files) == 2
    kids = merge.tree.get_children()
    merge.tree.selection_set(kids[1])
    merge._move(-1)  # b ide ispred a
    win.ask_save = lambda initial, title=None: out / "spojeno.pdf"
    merge._go()
    pump(root, lambda: not win.busy() and win._events.empty())
    assert labels(out / "spojeno.pdf")[:4] == ["B-1", "B-2", "B-3", "B-4"], labels(out / "spojeno.pdf")
    assert "Gotovo" in win.status.cget("text") and win._reveal_target == out / "spojeno.pdf"

    # Podeli
    split = win.frame("split")
    win.add_files([m], "split")
    assert split.count == 8
    split.out_dir = out
    split._on_mode("ranges")
    split.r_var.set("1-2, 5-")
    assert "Novih fajlova: 2" in split.preview.cget("text"), split.preview.cget("text")
    split._go()
    pump(root, lambda: not win.busy() and win._events.empty())
    assert labels(out / "m_5-8.pdf") == ["B-2", "B-3", "B-4", "B-5"]
    split.r_var.set("3-1, 99")
    assert split.preview.cget("fg") == ui_common.C["err"] and not split.btn_go.enabled
    split._on_mode("every")
    split.n_var.set("4")
    assert "Novih fajlova: 2" in split.preview.cget("text")

    # Strane
    pages = win.frame("pages")
    win.add_files([m], "pages")
    pump(root, lambda: not win.busy() and win._events.empty())
    assert len(pages.base) == 8 and len(pages.pages) == 8
    pages.sel = {pages.pages[7], pages.pages[6]}
    pages._rotate(90)
    pages.move_selected(0)
    assert [p.orig for p in pages.pages] == [7, 8, 1, 2, 3, 4, 5, 6]
    assert pages._image(pages.pages[0]) is not None  # rotirana sličica
    pages.sel = {pages.pages[2]}
    pages._delete()
    pages.sel = {pages.pages[4]}
    pages.move_selected(len(pages.pages))  # na kraj
    assert [p.orig for p in pages.pages] == [7, 8, 2, 3, 5, 6, 4]
    assert pages.dirty and pages.btn_save.enabled
    win.ask_save = lambda initial, title=None: out / "strane.pdf"
    pages._save()
    pump(root, lambda: not win.busy() and win._events.empty() and not pages.dirty and len(pages.base) == 7)
    assert labels(out / "strane.pdf") == ["B-4", "B-5", "A-2", "A-3", "B-2", "B-3", "B-1"]
    assert rotations(out / "strane.pdf") == [90, 90, 0, 0, 0, 0, 0]
    assert pages.src == out / "strane.pdf"  # mreža prikazuje sačuvani fajl
    assert "Sačuvano: strane.pdf" in win.status.cget("text") and win._reveal_target == out / "strane.pdf"
    # klikovi mišem: izbor i prevlačenje
    pages.canvas.configure(width=800, height=600)
    win.deiconify()
    win.geometry("+-3000+-3000")  # van ekrana: treba nam stvarna širina platna
    pump(root, lambda: pages.canvas.winfo_width() > 100, 5)
    pages._redraw()
    cols = pages._cols()
    assert cols >= 2, cols

    class Ev:
        def __init__(self, x, y, state=0):
            self.x, self.y, self.state = x, y, state

    def center(i):
        x, y = pages._origin(i)
        return x + pages._cell()[0] // 3, y + pages._cell()[1] // 3

    pages._on_press(Ev(*center(0)))
    pages._on_release(Ev(*center(0)))
    pages._on_press(Ev(*center(2), 0x1))  # Shift+klik
    pages._on_release(Ev(*center(2), 0x1))
    assert {pages.pages.index(p) for p in pages.sel} == {0, 1, 2}
    pages._on_press(Ev(*center(1), 0x4))  # Ctrl+klik skida
    pages._on_release(Ev(*center(1), 0x4))
    assert {pages.pages.index(p) for p in pages.sel} == {0, 2}
    first, third = pages.pages[0], pages.pages[2]
    x, y = pages._origin(6)
    pages._on_press(Ev(*center(0)))
    pages._on_motion(Ev(*center(3)))
    pages._on_motion(Ev(x + pages._cell()[0] - 5, y + 20))  # desna polovina poslednje strane
    assert pages._dragging and pages._insert_at == 7
    pages._on_release(Ev(x + pages._cell()[0] - 5, y + 20))
    assert pages.pages[-2:] == [first, third] and pages.dirty
    pages._reset()
    assert not pages.dirty and [p.orig for p in pages.pages] == list(range(1, 8))
    win.withdraw()

    # Smanji veličinu
    comp = win.frame("compress")
    win.add_files([TMP / "foto.pdf", TMP / "enc.pdf"], "compress")
    comp._on_level("jaka")
    comp._go()
    pump(root, lambda: not win.busy() and win._events.empty(), 60)
    rows = [comp.tree.item(i) for i in comp.tree.get_children()]
    assert rows[0]["values"][2].startswith("✓") and rows[0]["tags"] == ["done"], rows[0]
    assert rows[1]["values"][2].startswith("✕") and "lozink" in rows[1]["values"][2], rows[1]
    assert (TMP / "foto_smanjeno.pdf").exists()
    assert ui_common.load_settings()["alati_compress_level"] == "jaka"

    # Otkazivanje
    def slow(job):
        for i in range(200):
            job.progress(i, 200)
            time.sleep(0.01)

    win.run(slow, lambda r: None, "spor posao")
    root.after(100, win.cancel)
    pump(root, lambda: not win.busy() and win._events.empty())
    assert win.status.cget("text") == "Otkazano."
    # Greška u poslu ide u status
    win.run(lambda job: (_ for _ in ()).throw(pt.ToolError("namerna greška")))
    pump(root, lambda: not win.busy() and win._events.empty())
    assert win.status.cget("text") == "namerna greška"

    win._on_close()
    assert tw._instance is None
    root.update()
    root.destroy()
    print("tools_window: OK")


if __name__ == "__main__":
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        test_functions()
        test_window()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")
