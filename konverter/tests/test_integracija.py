"""Integracija pozadine (korak 1): App u skrivenom Tk prozoru, batch_runner i converter.convert
sa lozinkom, stranama, slikama, izborom tabela, sukobom imena, istorijom i prosleđenim fajlovima.

Bez Office-a (samo Python konverzije); dijalozi se zamenjuju funkcijama koje odgovaraju same.
Pokretanje: py -I -X utf8 konverter\\tests\\test_integracija.py   → na kraju „OK“.
Probni fajlovi, podešavanja i istorija su u %TEMP%\\kf_integracija i brišu se.
"""

from __future__ import annotations

import importlib.machinery
import importlib.util
import json
import os
import shutil
import sys
import time
from pathlib import Path

TMP = Path(os.environ.get("TEMP", ".")) / "kf_integracija"
os.environ["KONVERTER_ISTORIJA"] = str(TMP / "istorija.jsonl")   # pre uvoza history
SRC = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SRC))

import ui_common  # noqa: E402

ui_common.SETTINGS_FILE = TMP / "podesavanja.json"


def make_pdf(path: Path, pages: int = 3, password: str | None = None):
    import pymupdf

    doc = pymupdf.open()
    for n in range(pages):
        page = doc.new_page()
        page.insert_text((72, 72), f"Strana {n + 1}", fontname="helv", fontsize=14)
        rows = [("Artikal", "Kom", "Cena"), ("Olovka", "12", "1.234,50"), ("Sveska", "3", "250,00"),
                ("Gumica", "7", "45,90")]
        for r, row in enumerate(rows):
            for c, val in enumerate(row):
                rect = pymupdf.Rect(72 + c * 120, 120 + r * 22, 72 + (c + 1) * 120, 120 + (r + 1) * 22)
                page.draw_rect(rect, color=(0, 0, 0), width=0.7)
                page.insert_text((rect.x0 + 4, rect.y1 - 6), val, fontname="helv", fontsize=10)
    if password:
        doc.save(str(path), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw=password, owner_pw="vlasnik")
    else:
        doc.save(str(path))
    doc.close()


def make_png(path: Path, color):
    from PIL import Image

    Image.new("RGB", (400, 300), color).save(path)


def load_app():
    loader = importlib.machinery.SourceFileLoader("app_integracija", str(SRC / "app.pyw"))
    spec = importlib.util.spec_from_loader("app_integracija", loader)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["app_integracija"] = mod
    loader.exec_module(mod)
    mod.TkinterDnD = None
    return mod


def wait(root, app, timeout: float = 120):
    """Pumpa Tk događaje dok se serija ne završi (worker postaje None u _finished)."""
    end = time.monotonic() + timeout
    while app.worker is not None:
        assert time.monotonic() < end, "serija nije završena na vreme"
        root.update()
        time.sleep(0.02)
    root.update()


def item(app, name):
    return next(i for i in app.items if i.path.name == name)


MM = 72 / 25.4


def check_layout_pdf(path: Path, lay):
    """PDF ima strane papira iz rasporeda i svaku sliku u njenom pravougaoniku (< 0,1 mm)."""
    import pymupdf

    pw, ph = lay.page_size()
    with pymupdf.open(path) as d:
        assert d.page_count == lay.used_page_count(), (d.page_count, lay.used_page_count())
        for n, pg in enumerate(d):
            assert abs(pg.rect.width / MM - pw) < 0.1 and abs(pg.rect.height / MM - ph) < 0.1, (n, pg.rect)
            want = sorted(lay.rect(i) for i, p in enumerate(lay.placements) if p.page == n)
            got = sorted(tuple(v / MM for v in info["bbox"]) for info in pg.get_image_info())
            assert len(want) == len(got), (n, want, got)
            for w, g in zip(want, got):
                assert max(abs(a - b) for a, b in zip(w, g)) < 0.1, (n, w, g)


def raspored(root, app, src: Path, app_mod):
    """Dugme „Rasporedi na papiru…“ i konverzija sa rasporedom (layout_dialog.arrange je zamenjen pa vraćen)."""
    import layout_dialog

    real = layout_dialog.arrange
    try:
        _raspored(root, app, src, app_mod)
    finally:
        layout_dialog.arrange = real


def _raspored(root, app, src: Path, app_mod):
    import history
    import layout_dialog
    import paper_layout as pl
    import pymupdf

    calls = []
    choice = {"orientation": pl.LANDSCAPE, "preset": "vizitkarta", "copies": 1, "cancel": False, "during": None}

    def fake_arrange(parent, sources, saved=None, settings=None):
        calls.append(([(Path(s.path).name, s.frame) for s in sources], saved))
        if choice["during"]:   # prozor je modalan, ali događaji (praćenje, Explorer) i dalje stižu
            choice["during"]()
        if choice["cancel"]:
            return None
        lay = pl.PaperLayout.create(sources, "A4", choice["orientation"], choice["preset"])
        for p in range(len(lay.pictures)):
            lay.set_copies(p, choice["copies"])
        return lay

    layout_dialog.arrange = fake_arrange
    ui_common.save_settings({**ui_common.load_settings(), "slike_merge": True, "slike_page": "prilagodi",
                             "izlaz_sukob": "broj"})
    app._clear()
    app.segment.select("pdf")
    app._add_paths([str(src / "a.pdf"), str(src / "s1.png")])
    root.update()
    assert app.img_row.winfo_manager() and app.img_arrange_btn.winfo_manager(), "dugme se vidi uz slike za PDF"
    assert app.img_arrange_btn.enabled
    a = item(app, "a.pdf")
    a_before = (a.status, a.message, a.result)
    n_hist = len(history.load())

    # a) a.pdf + s1.png: konvertuje se samo s1.png, A4 položeno, jedna slika
    app._arrange_images()
    assert calls[-1] == ([("s1.png", 0)], None), calls
    assert app.worker is not None, "Napravi PDF pokreće konverziju"
    assert not app.img_arrange_btn.enabled, "dok konverzija traje dugme je isključeno"
    wait(root, app)
    assert app.img_arrange_btn.enabled
    s1 = item(app, "s1.png")
    assert s1.status == "done" and s1.result.name.startswith("s1") and "spojeno" not in s1.result.name, \
        (s1.status, s1.message, s1.result)   # ime jedne slike (s1.pdf postoji iz dela 6, pa „s1 (1).pdf“)
    assert (a.status, a.message, a.result) == a_before, "ostale stavke se ne diraju"
    key, lay1 = app.img_layout
    assert key == (str(s1.path),) and lay1.orientation == pl.LANDSCAPE, app.img_layout
    check_layout_pdf(s1.result, lay1)
    with pymupdf.open(s1.result) as d:
        assert abs(d[0].rect.width - 841.89) < 0.1 and abs(d[0].rect.height - 595.28) < 0.1, d[0].rect
    recs = history.load()
    assert len(recs) == n_hist + 1 and Path(recs[0]["source"]).name == "s1.png", recs[0]   # od najnovijeg
    assert app.batch_results and all(r == s1.result for r in app.batch_results), app.batch_results

    # b) isti skup ponovo: prozor dobija zapamćen raspored; „Spoji“ isključeno, 3 kopije jedne slike
    ui_common.save_settings({**ui_common.load_settings(), "slike_merge": False})
    choice["copies"] = 3
    app._arrange_images()
    assert calls[-1][1] is lay1, "isti skup slika dobija zapamćeni raspored"
    wait(root, app)
    assert s1.status == "done" and s1.result.suffix == ".pdf", (s1.status, s1.message)
    _, lay2 = app.img_layout
    assert len(lay2.placements) == 3 and lay2.used_page_count() == 1
    check_layout_pdf(s1.result, lay2)
    assert (a.status, a.message, a.result) == a_before

    # c) dodavanje slike briše zapamćen raspored; dve slike idu u jedan PDF i bez „Spoji“, uspravno
    app._add_paths([str(src / "s2.png")])
    assert app.img_layout is None, "promena liste briše zapamćen raspored"
    choice.update(orientation=pl.PORTRAIT, copies=1)
    app._arrange_images()
    assert calls[-1] == ([("s1.png", 0), ("s2.png", 0)], None), calls[-1]
    wait(root, app)
    s2 = item(app, "s2.png")
    assert s1.status == s2.status == "done" and s1.result == s2.result, (s1, s2)
    assert "spojeno 2 slik" in s1.result.name, s1.result
    check_layout_pdf(s1.result, app.img_layout[1])
    with pymupdf.open(s1.result) as d:
        assert abs(d[0].rect.width - 595.28) < 0.1 and abs(d[0].rect.height - 841.89) < 0.1, d[0].rect

    # c2) dok je prozor otvoren krene serija iz praćenja fascikli: „Napravi PDF“ čeka da se ona završi,
    #     a dve serije nikad ne rade istovremeno
    active, peak, started = [0], [0], []
    real_run = app._run_batch

    def tracked(*a, **kw):
        active[0] += 1
        peak[0] = max(peak[0], active[0])
        try:
            return real_run(*a, **kw)
        finally:
            active[0] -= 1

    def watched_starts():
        app._add_watched(src / "a.pdf", "xlsx", TMP / "izlaz_r")
        app._start_watched()
        started.append(app.worker)

    app._run_batch = tracked
    choice["during"] = watched_starts
    before = s1.result
    try:
        app._arrange_images()
        assert len(started) == 1 and started[0] is not None and app.worker is started[0], \
            "raspored ne sme da pokrene drugu seriju dok jedna traje"
        assert app.layout_pending is not None and s1.status == "done" and s1.result == before, s1
        assert "čim se završi" in app.status.cget("text") or "as soon as" in app.status.cget("text")
        end = time.monotonic() + 120
        while app.worker is not None or app.layout_pending is not None or s1.result == before:
            assert time.monotonic() < end, "odložen raspored nije pokrenut"
            root.update()
            time.sleep(0.02)
        wait(root, app)
    finally:
        del app._run_batch
        choice["during"] = None
    assert peak[0] == 1, f"istovremeno je radilo {peak[0]} serija"
    w = next(i for i in app.items if i.watch_target)
    assert w.status == "done" and w.result.parent == TMP / "izlaz_r", w
    assert s1.status == s2.status == "done" and s1.result == s2.result != before, (s1, s2)
    check_layout_pdf(s1.result, app.img_layout[1])

    # d) „Otkaži“ u prozoru: ništa se ne pokreće i zapamćen raspored ostaje
    kept = app.img_layout
    choice["cancel"] = True
    app._arrange_images()
    assert app.worker is None and app.img_layout is kept
    choice["cancel"] = False

    # e) uklanjanje stavke briše zapamćen raspored; „Očisti listu“ takođe
    app.tree.selection_set(s2.iid)
    app._remove_selected()
    assert app.img_layout is None, "uklanjanje slike briše zapamćen raspored"
    app._arrange_images()
    wait(root, app)
    assert app.img_layout is not None
    app._clear()
    assert app.img_layout is None, "Očisti listu briše zapamćen raspored"

    # e2) lista se promeni dok je prozor otvoren (fajl iz Explorera): ništa ne kreće, raspored se ne pamti
    make_png(src / "s3.png", "green")
    app._add_paths([str(src / "s1.png")])
    choice["during"] = lambda: app._add_paths([str(src / "s3.png")])
    try:
        app._arrange_images()
    finally:
        choice["during"] = None
    assert app.worker is None and app.img_layout is None and app.layout_pending is None
    assert "promenila" in app.status.cget("text") or "changed" in app.status.cget("text"), app.status.cget("text")
    assert [i.status for i in app.items] == ["waiting", "waiting"], [(i.path.name, i.status) for i in app.items]

    # f) neispravna slika: greška kao i druge greške u prozoru, prozor se ne otvara, ništa ne kreće
    (src / "los.png").write_bytes(b"ovo nije slika")
    app._add_paths([str(src / "s1.png"), str(src / "los.png")])
    shown = []
    real_error = app_mod.messagebox.showerror
    app_mod.messagebox.showerror = lambda title, msg, **kw: shown.append((title, msg))
    try:
        n_calls = len(calls)
        app._arrange_images()
    finally:
        app_mod.messagebox.showerror = real_error
    assert len(shown) == 1 and "los.png" in shown[0][1], shown
    assert len(calls) == n_calls and app.worker is None
    assert all(i.status == "waiting" for i in app.items), [(i.path.name, i.status) for i in app.items]

    # g) obično „Konvertuj“ ne koristi raspored: strana je veličine slike, kao u 1.7.1
    app._clear()
    app._add_paths([str(src / "s1.png")])
    app._arrange_images()
    wait(root, app)
    assert app.img_layout is not None
    s1 = item(app, "s1.png")
    s1.status = "waiting"
    app._start_or_cancel()
    wait(root, app)
    assert s1.status == "done", (s1.status, s1.message)
    with pymupdf.open(s1.result) as d:
        pg = d[0]
        assert d.page_count == 1 and abs(pg.rect.width - 841.89) > 1 and abs(pg.rect.width - 595.28) > 1, pg.rect
        (info,) = pg.get_image_info()
        assert max(abs(a - b) for a, b in zip(info["bbox"], pg.rect)) < 0.5, (info["bbox"], pg.rect)
        assert abs(pg.rect.width / pg.rect.height - 4 / 3) < 0.01, pg.rect

    # g2) dve slike, „Spoji“ uključeno i zapamćen raspored za obe: Konvertuj daje strane veličine slika
    ui_common.save_settings({**ui_common.load_settings(), "slike_merge": True})
    app._add_paths([str(src / "s2.png")])
    app._arrange_images()
    wait(root, app)
    assert app.img_layout and len(app.img_layout[0]) == 2, app.img_layout
    s2 = item(app, "s2.png")
    for i in (s1, s2):
        i.status = "waiting"
    app._start_or_cancel()
    wait(root, app)
    assert s1.status == s2.status == "done" and s1.result == s2.result, (s1, s2)
    assert "spojeno 2 slik" in s1.result.name, s1.result
    with pymupdf.open(s1.result) as d:
        assert d.page_count == 2, d.page_count
        for pg in d:
            assert abs(pg.rect.width - 841.89) > 1 and abs(pg.rect.width - 595.28) > 1, pg.rect
            (info,) = pg.get_image_info()
            assert max(abs(a - b) for a, b in zip(info["bbox"], pg.rect)) < 0.5, (info["bbox"], pg.rect)
            assert abs(pg.rect.width / pg.rect.height - 4 / 3) < 0.01, pg.rect

    # h) u prozor idu samo slike koje se konvertuju u PDF: slika sa drugim ciljem i slika iz praćenja fascikli
    #    se ne šalju i ostaju kako su bile; dok se čitaju mere slika kursor je „watch“, posle se vraća
    import converter as cv
    import images

    app._clear()
    make_png(src / "s4.png", "yellow")
    app._add_paths([str(src / "s1.png"), str(src / "s4.png")])
    item(app, "s4.png").target = cv.WORD
    app._add_watched(src / "s2.png", cv.PDF, TMP / "izlaz_w")
    assert any(i.watch_target and i.path.name == "s2.png" for i in app.items)
    before = [(i.path.name, i.status, i.target, i.result, i.watch_target) for i in app.items]
    cursor = root.cget("cursor")
    seen = []
    real_probe = images.probe
    images.probe = lambda files: (seen.append(([Path(f).name for f in files], root.cget("cursor"))),
                                  real_probe(files))[1]
    choice["cancel"] = True
    try:
        app._arrange_images()
    finally:
        images.probe = real_probe
        choice["cancel"] = False
    assert calls[-1][0] == [("s1.png", 0)], calls[-1]
    assert seen == [(["s1.png"], "watch")], seen
    assert root.cget("cursor") == cursor, root.cget("cursor")
    assert app.worker is None
    assert [(i.path.name, i.status, i.target, i.result, i.watch_target) for i in app.items] == before
    # neispravna slika: kursor se vraća i posle greške
    real_error = app_mod.messagebox.showerror
    app_mod.messagebox.showerror = lambda title, msg, **kw: seen.append(("greška", root.cget("cursor")))
    try:
        app._add_paths([str(src / "los.png")])
        app._arrange_images()
    finally:
        app_mod.messagebox.showerror = real_error
    assert seen[-1] == ("greška", cursor) and root.cget("cursor") == cursor, seen
    app._clear()
    assert not app.items


def main():
    shutil.rmtree(TMP, ignore_errors=True)
    (TMP / "in").mkdir(parents=True)
    ui_common.save_settings({"pdf_target": "xlsx", "jezik": "sr", "neki_tudji_kljuc": 7})
    import i18n

    i18n.set_language("sr")
    import tkinter as tk

    import batch_runner
    import cli
    import history
    import password_dialog
    import settings_dialog
    import single_instance
    import table_picker

    app_mod = load_app()
    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    app = app_mod.App(root)
    try:
        src = TMP / "in"
        make_pdf(src / "a.pdf")
        make_pdf(src / "z.pdf", password="Tajna123")
        make_png(src / "s1.png", "red")
        make_png(src / "s2.png", "blue")
        (src / "los.pdf").write_bytes(b"ovo nije pdf")

        # 1) PDF → Excel, šifrovan PDF (pogrešna pa tačna lozinka), dve slike spojene u jedan PDF, pokvaren PDF
        answers = [("pogresna", False), ("Tajna123", True)]
        asked = []

        def fake_password(parent, filename, error=None, apply_all=False):
            asked.append((filename, error))
            return answers.pop(0)

        password_dialog.ask_password = fake_password
        app._add_paths([str(src / n) for n in ("a.pdf", "z.pdf", "los.pdf")])
        assert [i.target for i in app.items] == ["xlsx"] * 3, [i.target for i in app.items]
        assert app.target_label.cget("text") in ("Konvertuj fajlove u:", "Convert files to:")
        app._start_or_cancel()
        wait(root, app)
        st = {i.path.name: i.status for i in app.items}
        assert st == {"a.pdf": "done", "z.pdf": "done", "los.pdf": "error"}, st
        assert item(app, "z.pdf").result.name == "z.xlsx"
        assert item(app, "los.pdf").trace, "greška treba da ima traceback"
        assert app.newbar.winfo_manager() or root.after(450) or True       # traka „nova konverzija?“
        root.update()
        time.sleep(0.5)
        root.update()
        assert app.newbar.winfo_manager(), "posle serije treba ponuditi novu konverziju"
        assert "sa greškom" in app.newbar_text.cget("text") or "failed" in app.newbar_text.cget("text")
        assert app.btn_out_folder.winfo_manager(), "posle uspešne konverzije traka nudi fasciklu sa rezultatima"
        folders = app._result_folders()
        assert folders and all(f == r.parent and r.exists() for f, r in folders), folders
        assert {r.name for _, r in folders} <= {"a.xlsx", "z.xlsx"}, folders

        # Slike u PDF: izbor „PDF“ važi za sve fajlove; PDF-ovi su već PDF i preskaču se
        app._add_paths([str(src / n) for n in ("s1.png", "s2.png")])
        assert not app.newbar.winfo_manager(), "dodavanje fajlova sklanja traku"
        app.segment.select("pdf")
        assert [i.same_format for i in app.items] == [True, True, True, False, False], [i.same_format for i in app.items]
        assert [i.target for i in app.items] == ["pdf"] * 5
        assert app.order_hint.winfo_manager(), "uz više fajlova treba napomena da se redosled menja"
        # redosled: druga slika ide ispred prve (spajanje prati redosled liste)
        app.tree.selection_set(item(app, "s2.png").iid)
        app._move_selected(-1)
        assert [i.path.name for i in app.items][-2:] == ["s2.png", "s1.png"], [i.path.name for i in app.items]
        app._move_selected(1)
        assert [i.path.name for i in app.items][-2:] == ["s1.png", "s2.png"]
        app._start_or_cancel()
        wait(root, app)
        st = {i.path.name: i.status for i in app.items}
        assert st["s1.png"] == "done" and st["s2.png"] == "done" and st["a.pdf"] == "skipped", st
        assert len(asked) == 2 and asked[0] == ("z.pdf", None) and "nije tačna" in asked[1][1], asked
        assert item(app, "s1.png").result == item(app, "s2.png").result
        assert "spojeno 2 slik" in item(app, "s1.png").result.name, item(app, "s1.png").result
        recs = history.load()
        assert sorted(r["status"] for r in recs) == ["done"] * 4 + ["error"], [r["status"] for r in recs]
        print("  lozinka, slike, greška, istorija: OK")

        # 2) Strane + šablon imena + „Pitaj“ kad izlaz postoji (Preskoči, pa Prepiši za sve)
        s = ui_common.load_settings()
        assert s["neki_tudji_kljuc"] == 7 and s["jezik"] == "sr", s
        ui_common.save_settings({**s, "izlaz_sablon": "{ime}_{format}", "izlaz_sukob": "pitaj"})
        app._clear()
        app.segment.select("xlsx")
        app._add_paths([str(src / "a.pdf")], pages="2")
        app._start_or_cancel()
        wait(root, app)
        out = item(app, "a.pdf").result
        assert out.name == "a_Excel.xlsx", out
        from openpyxl import load_workbook

        assert len(load_workbook(out).sheetnames) == 1, load_workbook(out).sheetnames
        conflicts = []
        settings_dialog.ask_conflict = lambda parent, path, apply_all=False: (conflicts.append(path) or ("preskoci", False))
        item(app, "a.pdf").status = "waiting"
        app._start_or_cancel()
        wait(root, app)
        assert item(app, "a.pdf").status == "skipped" and conflicts, (item(app, "a.pdf"), conflicts)
        assert "a_Excel.xlsx" in app.tree.set(item(app, "a.pdf").iid, "status")
        settings_dialog.ask_conflict = lambda parent, path, apply_all=False: ("prepisi", True)
        app._start_or_cancel()
        wait(root, app)
        assert item(app, "a.pdf").status == "done" and item(app, "a.pdf").result == out
        assert not list(src.glob("~kf*")), "radni fajl pri prepisivanju je ostao"
        print("  strane, šablon imena, sukob (preskoči/prepiši): OK")

        # 3) Izbor tabela (excel_mode = pick) i pogrešan opseg strana
        s = ui_common.load_settings()
        ui_common.save_settings({**s, "izlaz_sablon": "{ime}", "izlaz_sukob": "broj", "excel_mode": "pick"})
        picked = []

        def fake_pick(parent, tables, title="", one_sheet=False):
            picked.append(len(tables))
            return [tables[0]["index"]], True

        table_picker.pick_tables = fake_pick
        app._clear()
        app._add_paths([str(src / "a.pdf")])
        app._add_paths([str(src / "z.pdf")], pages="5-3")
        app._start_or_cancel()
        wait(root, app)
        assert picked and picked[0] >= 2, picked
        wb = load_workbook(item(app, "a.pdf").result)
        assert len(wb.sheetnames) == 1, wb.sheetnames
        assert item(app, "z.pdf").status == "error" and "obrnut" in item(app, "z.pdf").message
        print("  izbor tabela, provera opsega pre pokretanja: OK")

        # 4) Fajlovi od druge instance (desni klik u Exploreru): --u png --odmah
        ui_common.save_settings({**ui_common.load_settings(), "excel_mode": "sheets"})
        app._clear()
        fwd = single_instance.Forwarded(["--u", "png", "--odmah", str(src / "a.pdf")], str(src), os.getpid())
        app.events.put(("forwarded", None, [fwd]))
        end = time.monotonic() + 60
        while not (app.items and app.items[0].status in ("done", "error")):
            assert time.monotonic() < end, [(i.path.name, i.status, i.message) for i in app.items]
            root.update()
            time.sleep(0.02)
        wait(root, app)
        it = app.items[0]
        assert it.target == "images" and it.image_fmt == "png" and it.status == "done", it
        assert sorted(p.name for p in src.glob("a_str-*.png")) == ["a_str-001.png", "a_str-002.png", "a_str-003.png"]
        assert cli.parse(["--samotest", "l.txt", "xlsx:one", "--spoji", "--strane", "1", "a.pdf"]).selftest.mode == "one"
        print("  prosleđeni fajlovi (--u png --odmah): OK")

        # 5) Podešavanja: _save čuva tuđe ključeve
        app._save()
        s = ui_common.load_settings()
        assert s["neki_tudji_kljuc"] == 7 and s["jezik"] == "sr" and s["pdf_target"] == "xlsx", s
        print("  podešavanja se spajaju: OK")

        # 6) Interfejs (korak 2): opcije cilja, polje „Strane“, prozor Podešavanja, praćenje, dorada PDF-a
        C = ui_common.C
        app._clear()
        app.segment.select("images")
        assert app.ctx.winfo_manager() and app.img_box.winfo_manager() and not app.excel_box.winfo_manager()
        app.segment.select("docx")   # Word ima red „Izgled“: Automatski / Tok teksta / Verni izgled
        assert app.ctx.winfo_manager() and app.word_box.winfo_manager() and not app.img_box.winfo_manager()
        app.segment.select("xlsx")
        assert app.excel_box.winfo_manager() and not app.img_box.winfo_manager()
        app.excel_seg.select("one")
        assert ui_common.load_settings()["excel_mode"] == "one"
        app.excel_seg.select("sheets")
        app.pages_field.set("5-3")
        root.update()
        assert app.hint.cget("fg") == C["err"] and "obrnut" in app.hint.cget("text"), app.hint.cget("text")
        app.pages_field.set("2")
        root.update()
        assert app.hint.cget("fg") == C["muted"] and "obrnut" not in app.hint.cget("text")
        app._add_paths([str(src / "a.pdf"), str(src / "s1.png")])
        assert item(app, "a.pdf").pages == "2" and item(app, "s1.png").pages == ""
        assert app.tree.set(item(app, "a.pdf").iid, "pages") == "2" and app.img_row.winfo_manager()
        app._set_item_pages(item(app, "a.pdf").iid, "1")
        app.pages_field.set("")
        assert item(app, "a.pdf").pages == "1" and item(app, "a.pdf").pages_custom   # zadato za fajl ostaje
        acts = app.shortcut_actions()
        assert {"preview", "history", "tools", "settings", "help", "target_images"} <= set(acts)

        dlg = settings_dialog.SettingsDialog(root, None)
        names = [n for n, _, _ in dlg.sections]
        assert names == ["Izlaz", "PDF", "Posle konverzije", "Konverzija", "OCR", "Izgled", "Praćenje fascikli",
                         "Ažuriranje", "Dnevnik"], names
        dlg.save()
        s = ui_common.load_settings()
        assert s["powerpoint_slide_size"] == "auto" and s["tema_rezim"] in ("sistem", "svetla", "tamna"), s
        assert s["neki_tudji_kljuc"] == 7 and s["jezik"] == "sr" and "pracenje_pravila" in s, s

        # Dorada posle konverzije u PDF (#16): brojevi strana na slici pretvorenoj u PDF
        ui_common.save_settings({**s, "zig_posle_brojevi": True, "zig_brojevi_format": "Strana {n} od {N}"})
        app._clear()
        app.segment.select("pdf")                       # slika u PDF (izbor važi za sve fajlove)
        app._add_paths([str(src / "s1.png")])
        app._start_or_cancel()
        wait(root, app)
        res = item(app, "s1.png").result
        import pymupdf

        with pymupdf.open(res) as d:
            assert "Strana 1 od 1" in d[0].get_text(), d[0].get_text()
        ui_common.save_settings({**ui_common.load_settings(), "zig_posle_brojevi": False})

        # Praćenje fascikli: posao iz pravila ide u svoju izlaznu fasciklu i kreće sam
        app._clear()
        app.events.put(("pracenje", src / "a.pdf", "xlsx", TMP / "izlaz"))
        end = time.monotonic() + 60
        while not (app.items and app.items[0].status in ("done", "error")):
            assert time.monotonic() < end, [(i.path.name, i.status, i.message) for i in app.items]
            root.update()
            time.sleep(0.02)
        wait(root, app)
        it = app.items[0]
        assert it.watch_target == "xlsx" and it.status == "done" and it.result.parent == TMP / "izlaz", it
        print("  interfejs: opcije, strane, podešavanja, dorada, praćenje: OK")

        # 7) „Rasporedi na papiru…“: samo slike za PDF, tačno po rasporedu iz prozora (prozor je zamenjen)
        raspored(root, app, src, app_mod)
        print("  raspored na papiru: dugme, samo slike, kopije, zapamćen raspored, obična konverzija: OK")
    finally:
        batch_runner.shutdown()
        root.destroy()
        time.sleep(0.3)
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
