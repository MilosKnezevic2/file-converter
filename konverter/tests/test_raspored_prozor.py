"""Test za layout_dialog.py (prozor „Rasporedi na papiru“).

Pokretanje: py -I -X utf8 konverter\\tests\\test_raspored_prozor.py   → na kraju „OK“.
Tk koren je skriven; prozor se pravi direktno (LayoutDialog), bez wait_window.
Slike i podešavanja su u %TEMP%\\kf_raspored_prozor i brišu se. Ekran se ne snima.
"""

from __future__ import annotations

import os
import shutil
import sys
import time
from pathlib import Path

TMP = Path(os.environ.get("TEMP", ".")) / "kf_raspored_prozor"
SRC = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SRC))

import ui_common  # noqa: E402

ui_common.SETTINGS_FILE = TMP / "podesavanja.json"   # nikad prava podešavanja korisnika

import tkinter as tk  # noqa: E402

import i18n  # noqa: E402
import images  # noqa: E402
from i18n import t  # noqa: E402

CARDS = {"raspored_mera": "vizitkarta"}


def make_png(name: str, w: int, h: int, color="red", dpi: int = 100) -> Path:
    from PIL import Image

    p = TMP / name
    Image.new("RGB", (w, h), color).save(p, dpi=(dpi, dpi))
    return p


def close(a, b, tol=1e-6):
    if isinstance(a, (tuple, list)):
        return len(a) == len(b) and all(close(x, y, tol) for x, y in zip(a, b))
    return abs(a - b) <= tol


def pump(root, n: int = 3):
    for _ in range(n):
        root.update()


def new_dialog(root, files, **kw):
    import layout_dialog

    dlg = layout_dialog.LayoutDialog(root, images.probe(files), **kw)
    pump(root)
    return dlg


def drag(dlg, start_mm, delta_mm, state: int = 0):
    """Prevlačenje mišem po platnu: pritisak u start_mm, pomeranje za delta_mm, puštanje."""
    cv = dlg.canvas
    x0, y0 = dlg.to_canvas(*start_mm)
    x1, y1 = dlg.to_canvas(start_mm[0] + delta_mm[0], start_mm[1] + delta_mm[1])
    cv.event_generate("<ButtonPress-1>", x=round(x0), y=round(y0), state=state)
    mid = ((x0 + x1) / 2, (y0 + y1) / 2)
    cv.event_generate("<B1-Motion>", x=round(mid[0]), y=round(mid[1]), state=state | 0x100)
    cv.event_generate("<B1-Motion>", x=round(x1), y=round(y1), state=state | 0x100)
    guides = len(cv.find_withtag("guide"))
    cv.event_generate("<ButtonRelease-1>", x=round(x1), y=round(y1), state=state | 0x100)
    return guides


def center(dlg, i):
    x0, y0, x1, y1 = dlg.layout.rect(i)
    return (x0 + x1) / 2, (y0 + y1) / 2


def walk(w):
    yield w
    for c in w.winfo_children():
        yield from walk(c)


def focus(root, widget):
    widget.focus_force()
    pump(root)


def enter(root, widget):
    """Enter u polju: tasteri idu prozoru koji ima fokus."""
    focus(root, widget)
    widget.event_generate("<Return>")


# ---------------------------------------------------------------- testovi

def test_opens_and_shows(root, a, b):
    dlg = new_dialog(root, [a, b], settings=CARDS)
    try:
        assert len(dlg.rows) == 2, len(dlg.rows)
        assert len(dlg.canvas.find_withtag("body")) == 2, dlg.canvas.find_withtag("body")
        info = dlg.info.cget("text")
        assert "A4" in info and "1" in info, info
        assert dlg.note.cget("text") == t("Za tačnu veličinu štampaj na 100 % (isključi ‘Prilagodi papiru’)."), \
            dlg.note.cget("text")
        assert dlg.note.winfo_manager(), "napomena o štampi na 100 % mora stalno da se vidi"
        assert not dlg.overlap_label.winfo_manager(), "nema preklapanja, nema ni natpisa"
        # Klik na sliku 1 u pregledu bira njen red; klik na red 0 bira sliku 0
        dlg.canvas.event_generate("<ButtonPress-1>", **dict(zip("xy", map(round, dlg.to_canvas(*center(dlg, 1))))))
        dlg.canvas.event_generate("<ButtonRelease-1>", **dict(zip("xy", map(round, dlg.to_canvas(*center(dlg, 1))))))
        assert dlg.selected == 1 and dlg.selected_picture() == 1, dlg.selected
        assert dlg.rows[1].selected and not dlg.rows[0].selected
        dlg.rows[0].name.event_generate("<Button-1>")
        assert dlg.selected == 0 and dlg.rows[0].selected
        # to_mm je obrnuto od to_canvas
        assert close(dlg.to_mm(*dlg.to_canvas(12.5, 40)), (12.5, 40), 1e-6)
        # Sličice stižu iz pozadinske niti i zamenjuju sive okvire
        end = time.monotonic() + 10
        while len(dlg.canvas.find_withtag("thumb")) < 2:
            assert time.monotonic() < end, "sličice nisu stigle"
            root.update()
            time.sleep(0.02)
        assert dlg.rows[0].thumb.find_withtag("thumb"), "sličica i u redu liste"
    finally:
        dlg.cancel()


def test_drag_moves_and_snaps(root, a, b):
    dlg = new_dialog(root, [a, b], settings=CARDS)
    lay = dlg.layout
    try:
        assert close(lay.pictures[0].size_mm, (85, 55)) and close(lay.pictures[1].size_mm, (55 * 4 / 3, 55))
        assert (lay.placements[0].x, lay.placements[0].y) == (5, 5)
        assert (lay.placements[1].x, lay.placements[1].y) == (95, 5)

        drag(dlg, center(dlg, 0), (0, 20))
        p = lay.placements[0]
        assert abs(p.x - 5) <= 1 and abs(p.y - 25) <= 1, (p.x, p.y)
        assert p.x == round(p.x) and p.y == round(p.y), "položaj se zaokružuje na 1 mm"
        assert lay.manually_moved
        assert dlg.selected == 0
        assert not dlg.canvas.find_withtag("guide"), "vodilice nestaju posle puštanja"

        # Desna ivica na 1 mm od slike 1 → lepi se tačno uz nju (x = 95 − 85)
        p.x, p.y = 5.0, 25.0
        guides = drag(dlg, center(dlg, 0), (4, 0))
        assert p.x == 10, p.x
        assert guides >= 1, "dok se lepi, prikazuje se vodilica"

        # Sa Alt nema lepljenja
        p.x, p.y = 5.0, 25.0
        import layout_dialog
        drag(dlg, center(dlg, 0), (4, 0), state=layout_dialog.ALT_MASK)
        assert p.x == 9, p.x

        # Prevlačenje van papira: slika ostaje na papiru
        drag(dlg, center(dlg, 0), (-200, -200))
        assert (p.x, p.y) == (0, 0), (p.x, p.y)
    finally:
        dlg.cancel()


def test_keyboard(root, a, b):
    dlg = new_dialog(root, [a, b], settings=CARDS)
    lay = dlg.layout
    try:
        dlg.select(0)
        focus(root, dlg.canvas)
        x, y = lay.placements[0].x, lay.placements[0].y
        dlg.canvas.event_generate("<Right>")
        assert lay.placements[0].x == x + 1, lay.placements[0].x
        dlg.canvas.event_generate("<Shift-Right>")
        assert lay.placements[0].x == x + 11, lay.placements[0].x
        dlg.canvas.event_generate("<Down>")
        assert lay.placements[0].y == y + 1
        dlg.canvas.event_generate("<Shift-Up>")
        assert lay.placements[0].y == max(0, y + 1 - 10)
        assert lay.manually_moved

        # Tab prelazi na sledeću sliku na strani
        dlg.canvas.event_generate("<Tab>")
        assert dlg.selected == 1, dlg.selected

        # Delete smanjuje kopije izabrane slike; poslednja ostaje
        row = dlg.rows[0]
        row.copies_var.set("3")
        enter(root, row.copies_entry)
        assert lay.pictures[0].copies == 3 and sum(p.picture == 0 for p in lay.placements) == 3
        dlg.select(0)
        focus(root, dlg.canvas)
        dlg.canvas.event_generate("<Delete>")
        assert lay.pictures[0].copies == 2 and row.copies_var.get() == "2", row.copies_var.get()
        assert dlg.selected is not None and dlg.selected_picture() == 0, "izbor ostaje na istoj slici"
        dlg.canvas.event_generate("<Delete>")
        dlg.canvas.event_generate("<Delete>")
        assert lay.pictures[0].copies == 1 and sum(p.picture == 0 for p in lay.placements) == 1
        assert dlg.selected_picture() == 0

        # Enter u polju ne zatvara prozor; Esc otkazuje
        assert dlg.top.winfo_exists() and dlg.result is None
        dlg.top.event_generate("<Escape>")
        pump(root)
        assert dlg.closed and dlg.result is None
    finally:
        dlg.cancel()


def test_size_fields_and_preset(root, a, b, small):
    dlg = new_dialog(root, [a, b, small])
    lay = dlg.layout
    try:
        row = dlg.rows[0]
        row.w_var.set("85")
        enter(root, row.w_entry)
        assert close(lay.pictures[0].size_mm, (85, 55)), lay.pictures[0].size_mm
        assert row.h_var.get() == "55", row.h_var.get()
        assert not dlg.closed, "Enter u polju samo potvrđuje meru"
        assert dlg.selected_picture() == 0

        row.h_var.set("27,5")                       # i decimalni zarez
        row.h_entry.event_generate("<FocusOut>")
        assert close(lay.pictures[0].size_mm, (42.5, 27.5)), lay.pictures[0].size_mm
        assert row.w_var.get() == "42,5", row.w_var.get()
        row.w_var.set("nije broj")
        enter(root, row.w_entry)
        assert close(lay.pictures[0].size_mm, (42.5, 27.5)) and row.w_var.get() == "42,5"

        # Brza mera „Vizitkarta“ za sliku 4:3 (b): uklapa se cela u 85 × 55
        rb = dlg.rows[1]
        rb.preset.set(t("Vizitkarta"))
        rb.preset.event_generate("<<ComboboxSelected>>")
        assert close(lay.pictures[1].size_mm, (55 * 4 / 3, 55)), lay.pictures[1].size_mm
        assert rb.preset.get() == t("Vizitkarta")
        rb.w_var.set("60")
        enter(root, rb.w_entry)
        assert rb.preset.get() == t("Po meri"), rb.preset.get()

        # Okreni 90°: odnos se menja, širina postaje stara visina
        h_before = lay.pictures[1].size_mm[1]
        rb.btn_turn.command()
        assert lay.pictures[1].turned == 90
        assert close(lay.pictures[1].size_mm[0], h_before), lay.pictures[1].size_mm

        # Mala slika počinje u prirodnoj veličini (bez napomene); na „Cela strana“ je uvećana i ima napomenu,
        # a velika slika na vizitkarti nema
        rs = dlg.rows[2]
        assert close(lay.pictures[2].size_mm, lay.pictures[2].source.natural_mm) and not rs.warn.winfo_manager()
        choose(rs, "Cela strana")
        assert lay.pictures[2].enlarged
        assert rs.warn.winfo_manager() and "uvećano" in rs.warn.cget("text"), rs.warn.cget("text")
        assert not dlg.rows[1].warn.winfo_manager()
    finally:
        dlg.cancel()


def test_copies_and_pages(root, a, b):
    dlg = new_dialog(root, [a, b], settings=CARDS)
    lay = dlg.layout
    try:
        row = dlg.rows[0]
        row.copies_var.set("50")
        enter(root, row.copies_entry)
        assert lay.pictures[0].copies == 50 and lay.page_count > 1, (lay.pictures[0].copies, lay.page_count)
        total = lay.page_count
        assert f"1 od {total}" in dlg.info.cget("text"), dlg.info.cget("text")
        row.copies_var.set("99")                       # najviše 50
        enter(root, row.copies_entry)
        assert lay.pictures[0].copies == 50 and row.copies_var.get() == "50"

        assert dlg.page == 0
        dlg.btn_next.command()
        assert dlg.page == 1 and f"2 od {total}" in dlg.info.cget("text")
        on_page = [i for i, p in enumerate(lay.placements) if p.page == 1]
        assert len(dlg.canvas.find_withtag("body")) == len(on_page)
        dlg.btn_prev.command()
        dlg.btn_prev.command()                         # ne ide ispod prve strane
        assert dlg.page == 0
        dlg.btn_add.command()
        assert lay.page_count == total + 1 and dlg.page == total, (lay.page_count, dlg.page)
        assert not dlg.canvas.find_withtag("body"), "nova strana je prazna"

        # Premeštanje na drugu stranu (meni „Premesti na stranu…“)
        dlg.go(0)
        dlg.select(0)
        dlg.move_selected_to_page(total)
        assert lay.placements[0].page == total and dlg.page == total and dlg.selected == 0

        # Prevlačenje slike na ◀: ista mesto, prethodna strana
        i = dlg.selected
        start = (lay.placements[i].x, lay.placements[i].y)
        cv, btn = dlg.canvas, dlg.btn_prev
        bx, by = btn.winfo_rootx() + btn.winfo_width() // 2, btn.winfo_rooty() + btn.winfo_height() // 2
        if dlg.top.winfo_containing(bx, by) is btn:          # drugi prozor ne pokriva dugme
            cx, cy = map(round, dlg.to_canvas(*center(dlg, i)))
            tx, ty = bx - cv.winfo_rootx(), by - cv.winfo_rooty()
            cv.event_generate("<ButtonPress-1>", x=cx, y=cy)
            cv.event_generate("<B1-Motion>", x=tx, y=ty, rootx=bx, rooty=by, state=0x100)
            cv.event_generate("<ButtonRelease-1>", x=tx, y=ty, rootx=bx, rooty=by, state=0x100)
            assert lay.placements[i].page == total - 1 and dlg.page == total - 1, lay.placements[i].page
            assert (lay.placements[i].x, lay.placements[i].y) == start
        else:
            print("  (prevlačenje na ◀ preskočeno: dugme nije vidljivo na ekranu)")

        # Preklapanje: crven okvir i natpis
        dlg.go(0)
        a0 = next(i for i, p in enumerate(lay.placements) if p.page == 0)
        a1 = next(i for i, p in enumerate(lay.placements) if p.page == 0 and i != a0)
        lay.placements[a1].x, lay.placements[a1].y = lay.placements[a0].x + 10, lay.placements[a0].y + 10
        dlg.redraw()
        reds = dlg.canvas.find_withtag("overlap")
        assert len(reds) >= 2, reds
        import layout_dialog
        assert all(dlg.canvas.itemcget(r, "outline") == layout_dialog.ON_PAPER["err"] for r in reds)
        assert dlg.overlap_label.winfo_manager() and dlg.overlap_label.cget("text") == t("Slike se preklapaju")
    finally:
        dlg.cancel()


def test_paper_change_asks(root, a, b):
    dlg = new_dialog(root, [a, b], settings=CARDS)
    lay = dlg.layout
    asked = []
    try:
        dlg._ask = lambda *a_, **k: asked.append(a_) or False
        dlg.paper_seg.select("Letter")                 # ništa nije pomereno rukom: ne pita
        assert not asked and lay.paper == "Letter" and lay.orientation == "portrait"
        assert "Letter" in dlg.info.cget("text")

        drag(dlg, center(dlg, 0), (0, 20))
        before = [(p.x, p.y, p.page) for p in lay.placements]
        dlg.orient_seg.select("landscape")
        assert len(asked) == 1, asked
        assert lay.orientation == "portrait" and dlg.orient_seg.value == "portrait"
        assert [(p.x, p.y, p.page) for p in lay.placements] == before
        assert lay.manually_moved

        dlg._ask = lambda *a_, **k: asked.append(a_) or True
        dlg.orient_seg.select("landscape")
        assert len(asked) == 2
        assert lay.orientation == "landscape" and lay.page_size() == (279.4, 215.9)
        assert (lay.placements[0].x, lay.placements[0].y) == (5, 5) and not lay.manually_moved
        assert t("položeno") in dlg.info.cget("text"), dlg.info.cget("text")
    finally:
        dlg.cancel()


def test_ok_cancel(root, a, b):
    import layout_dialog

    # Otkaži: nema rezultata i ništa se ne upisuje
    ui_common.SETTINGS_FILE.unlink(missing_ok=True)
    dlg = new_dialog(root, [a, b])
    dlg.paper_seg.select("Letter")
    dlg.cancel()
    pump(root)
    assert dlg.result is None and dlg.closed
    assert not ui_common.SETTINGS_FILE.exists()

    # Napravi PDF: rezultat je raspored, a tri podešavanja se pamte (uz tuđe ključeve)
    ui_common.save_settings({"tudji_kljuc": 7, "raspored_papir": "smece"})
    dlg = new_dialog(root, [a, b])
    assert dlg.layout.paper == "A4", "neispravna vrednost znači podrazumevanu"
    dlg.paper_seg.select("Letter")
    dlg.orient_seg.select("landscape")
    dlg.rows[0].preset.set(t("10×15"))
    dlg.rows[0].preset.event_generate("<<ComboboxSelected>>")
    dlg.ok()
    pump(root)
    assert dlg.closed and dlg.result is dlg.layout
    s = ui_common.load_settings()
    assert s == {"tudji_kljuc": 7, "raspored_papir": "Letter", "raspored_orijentacija": "landscape",
                 "raspored_mera": "10x15"}, s
    saved = dlg.result

    # Ponovo otvoren sa zapamćenim rasporedom: isti položaji; Otkaži ga ne menja
    saved.placements[1].x = 150.0
    saved.manually_moved = True
    before = saved.to_dict()
    dlg = new_dialog(root, [a, b], saved=saved)
    assert dlg.layout is not saved, "prozor radi na kopiji"
    assert dlg.layout.to_dict() == before
    assert dlg.paper_seg.value == "Letter" and dlg.orient_seg.value == "landscape"
    dlg.layout.nudge(1, 5, 0)
    dlg.cancel()
    assert saved.to_dict() == before

    # Enter u prozoru = Napravi PDF
    dlg = new_dialog(root, [a, b], saved=saved)
    focus(root, dlg.canvas)
    dlg.canvas.event_generate("<Return>")
    pump(root)
    assert dlg.closed and dlg.result is not None
    assert layout_dialog.arrange(root, []) is None, "bez slika nema prozora"

    # arrange() je modalno: zatvaranje prozora (X) = Otkaži, klik na „Napravi PDF“ = raspored
    def dialog_top():
        return [w for w in root.winfo_children() if isinstance(w, tk.Toplevel) and w.winfo_exists()][-1]

    def close_x():
        top = dialog_top()
        top.tk.call(top.protocol("WM_DELETE_WINDOW"))

    def click_ok():
        btn = next(w for w in walk(dialog_top()) if w.winfo_class() == "Label" and w.cget("text") == t("Napravi PDF"))
        btn.event_generate("<Button-1>")

    root.after(300, close_x)
    assert layout_dialog.arrange(root, images.probe([a, b]), saved=saved) is None
    root.after(300, click_ok)
    got = layout_dialog.arrange(root, images.probe([a, b]), saved=saved)
    assert got is not None and got is not saved and got.to_dict() == saved.to_dict(), got


def test_tab_scrolls_list(root, files):
    """Tab u polje reda ispod vidljivog dela liste pomera listu (korisnik ne kuca u nevidljivo polje)."""
    dlg = new_dialog(root, files, settings=CARDS)
    try:
        cv, inner = dlg.list_canvas, dlg.list_inner
        assert inner.winfo_height() > cv.winfo_height(), "lista treba da bude duža od vidljivog dela"
        assert cv.yview()[0] == 0
        target = dlg.rows[4].w_entry
        focus(root, dlg.rows[3].btn_turn)
        dlg.rows[3].btn_turn.event_generate("<Tab>")
        pump(root, 5)
        assert dlg.top.focus_get() is target, dlg.top.focus_get()
        y0 = target.winfo_rooty() - cv.winfo_rooty()
        y1 = y0 + target.winfo_height()
        assert 0 <= y0 and y1 <= cv.winfo_height(), (y0, y1, cv.winfo_height())
        f = dlg.rows[4].frame                       # ceo red staje, pa se vidi ceo
        r0 = f.winfo_rooty() - cv.winfo_rooty()
        assert 0 <= r0 and r0 + f.winfo_height() <= cv.winfo_height(), (r0, f.winfo_height())
        assert dlg.selected_picture() == 4 and dlg.rows[4].selected
        # Shift+Tab nazad u prvi red: lista se vraća gore
        focus(root, dlg.rows[0].copies_entry)
        pump(root, 5)
        r0 = dlg.rows[0].frame.winfo_rooty() - cv.winfo_rooty()
        assert r0 >= 0, r0
    finally:
        dlg.cancel()


def test_selection_follows_copies(root, a, b):
    """Posle smanjenja kopija izbor je na prikazanoj strani (okvir izbora se vidi)."""
    dlg = new_dialog(root, [a, b], settings=CARDS)
    lay = dlg.layout
    try:
        row = dlg.rows[0]
        row.copies_var.set("50")
        enter(root, row.copies_entry)
        last_page = max(p.page for p in lay.placements if p.picture == 0)
        assert last_page >= 3
        dlg.go(last_page)
        dlg.select(max(i for i in dlg._on_page() if lay.placements[i].picture == 0))
        for n in ("30", "2"):
            row.copies_var.set(n)
            enter(root, row.copies_entry)
            i = dlg.selected
            assert i is not None and lay.placements[i].picture == 0, i
            assert lay.placements[i].page == dlg.page, (n, lay.placements[i].page, dlg.page)
            assert dlg.canvas.find_withtag("selection"), n
        # Kad na prikazanoj strani ima kopija iste slike, izbor ostaje na toj strani
        row.copies_var.set("20")
        enter(root, row.copies_entry)
        page = max(p.page for p in lay.placements if p.picture == 0)
        dlg.go(page)
        dlg.select(max(i for i in dlg._on_page() if lay.placements[i].picture == 0))
        row.copies_var.set("19")
        enter(root, row.copies_entry)
        if any(p.page == page and p.picture == 0 for p in lay.placements):
            assert dlg.page == page and lay.placements[dlg.selected].page == page
    finally:
        dlg.cancel()


def test_paper_colors_dark(root, a, b):
    """Na belom papiru i u tamnoj temi: vodilice, okviri i tekst imaju kontrast ≥ 3:1 prema beloj."""
    import theme

    saved = dict(ui_common.C)
    ui_common.C.update(theme.DARK)
    try:
        dlg = new_dialog(root, [a, b], settings=CARDS)
        lay = dlg.layout
        try:
            cv = dlg.canvas
            lay.placements[1].x, lay.placements[1].y = lay.placements[0].x + 10, lay.placements[0].y + 10
            dlg._guides = [("x", 50.0), ("y", 80.0)]
            dlg.select(0)
            colors = [("overlap", "outline"), ("guide", "fill"), ("selection", "outline"), ("safe", "outline")]
            found = {}
            for tag, opt in colors:
                items = cv.find_withtag(tag)
                assert items, tag
                found[tag] = {cv.itemcget(i, opt) for i in items}
            dlg._guides = []
            dlg.add_page()
            items = cv.find_withtag("empty")
            assert items, "tekst prazne strane"
            found["empty"] = {cv.itemcget(i, "fill") for i in items}
            for tag, cols in found.items():
                for col in cols:
                    r = theme.contrast_ratio(col, "#FFFFFF")
                    assert r >= 3, (tag, col, round(r, 2))
        finally:
            dlg.cancel()
    finally:
        ui_common.C.clear()
        ui_common.C.update(saved)


def test_all_languages(root, a, b, small):
    try:
        for lang in ("sr", "en", "es", "de"):
            i18n.set_language(lang)
            dlg = new_dialog(root, [a, b, small], settings=CARDS)
            try:
                dlg.top.update_idletasks()
                empty = [w for w in walk(dlg.top)
                         if w.winfo_class() in ("Label", "Button", "Menubutton") and w.winfo_manager()
                         and not str(w.cget("text")).strip() and not getattr(w, "_no_text", False)]
                assert not empty, (lang, empty)
                # Ništa se ne seče: lista je široka koliko njeni redovi, prozor koliko trake
                assert dlg.list_canvas.winfo_reqwidth() >= dlg.list_inner.winfo_reqwidth(), lang
                min_w, min_h = dlg.top.minsize()
                for bar in dlg.bars:
                    assert min_w >= bar.winfo_reqwidth(), (lang, bar, min_w, bar.winfo_reqwidth())
                assert dlg.top.winfo_width() >= min_w - 1, (lang, dlg.top.winfo_width(), min_w)
                for key, name, _mm in __import__("paper_layout").PRESETS:
                    assert t(name), (lang, key)
                    if lang != "sr" and key in ("vizitkarta", "pasos", "cela"):
                        assert t(name) != name, (lang, name)
            finally:
                dlg.cancel()
    finally:
        i18n.set_language("sr")


def choose(row, name):
    row.preset.set(t(name))
    row.preset.event_generate("<<ComboboxSelected>>")


def spots(lay):
    """(slika, x, y, strana) po položaju; mm zaokruženi na 1e-6 da poređenje ne zavisi od zaokruživanja."""
    return [(p.picture, round(p.x, 6), round(p.y, 6), p.page) for p in lay.placements]


def test_reflow(root, a):
    """Promena mere, okretanja ili kopija ponovo slaže raspored, ako ništa nije pomereno rukom."""
    from paper_layout import PaperLayout

    f1 = make_png("foto1.png", 1200, 900, "blue", dpi=72)      # 4:3, 423 mm -> počinje na „Cela strana“
    f2 = make_png("foto2.png", 1200, 900, "green", dpi=72)
    dlg = new_dialog(root, [f1, f2], settings={})
    lay = dlg.layout
    try:
        assert [p.page for p in lay.placements] == [0, 1] and lay.page_count == 2, spots(lay)
        for row in dlg.rows:
            choose(row, "10×15")
        assert close(lay.pictures[0].size_mm, (400 / 3, 100)), lay.pictures[0].size_mm
        assert lay.page_count == 1 and lay.used_page_count() == 1, spots(lay)
        assert spots(lay) == [(0, 5, 5, 0), (1, 5, 110, 0)], spots(lay)     # police: jedna ispod druge
        assert not lay.overlaps() and dlg.info.cget("text").endswith("od 1"), dlg.info.cget("text")
        # kopije: ponovo složeno kao „Složi ponovo“
        dlg.rows[1].copies_var.set("2")
        enter(root, dlg.rows[1].copies_entry)
        want = PaperLayout.from_dict(lay.to_dict(), [p.source for p in lay.pictures])
        want.pack()
        assert spots(lay) == spots(want), (spots(lay), spots(want))
        # Delete (prva kopija slike 1): rupa se popuni, kao „Složi ponovo“
        dlg.select(next(i for i, p in enumerate(lay.placements) if p.picture == 1))
        dlg.delete_selected()
        assert lay.pictures[1].copies == 1 and dlg.selected_picture() == 1
        assert spots(lay) == [(0, 5, 5, 0), (1, 5, 110, 0)], spots(lay)
        # „Okreni 90°“ i upis mere takođe
        dlg.rows[0].btn_turn.command()
        want = PaperLayout.from_dict(lay.to_dict(), [p.source for p in lay.pictures])
        want.pack()
        assert spots(lay) == spots(want)
        dlg.rows[0].w_var.set("50")
        enter(root, dlg.rows[0].w_entry)
        want = PaperLayout.from_dict(lay.to_dict(), [p.source for p in lay.pictures])
        want.pack()
        assert spots(lay) == spots(want) and not lay.manually_moved
    finally:
        dlg.cancel()

    # dve vizitkarte (počinju na „Cela strana“, jedna ispod druge) -> „Vizitkarta“: jedna pored druge
    a2 = make_png("vizitkarta2.png", 850, 550, "blue")
    dlg = new_dialog(root, [a, a2], settings={})
    lay = dlg.layout
    try:
        assert lay.placements[0].y != lay.placements[1].y
        for row in dlg.rows:
            choose(row, "Vizitkarta")
        assert spots(lay) == [(0, 5, 5, 0), (1, 95, 5, 0)], spots(lay)

        # posle ručnog pomeranja promena mere NE slaže ponovo
        drag(dlg, center(dlg, 1), (0, 100))
        assert lay.manually_moved
        before = spots(lay)
        choose(dlg.rows[0], "Pasoš")
        dlg.rows[1].w_var.set("60")
        enter(root, dlg.rows[1].w_entry)
        dlg.rows[0].btn_turn.command()
        dlg.rows[0].copies_var.set("2")
        enter(root, dlg.rows[0].copies_entry)
        mine = [s for s in spots(lay) if s[0] == 0]
        assert len(mine) == 2 and mine[0] == before[0], (before, spots(lay))
        assert [s for s in spots(lay) if s[0] == 1] == [before[1]], (before, spots(lay))
        assert lay.manually_moved
    finally:
        dlg.cancel()


def test_apply_to_all(root, a):
    a2 = make_png("vizitkarta2.png", 850, 550, "blue")
    tall = make_png("uspravna.png", 550, 850, "green")
    dlg = new_dialog(root, [a, a2, tall], settings={})
    lay = dlg.layout
    try:
        r0 = dlg.rows[0]
        assert r0.btn_all.cget("text") == t("Primeni na sve")
        choose(r0, "Vizitkarta")
        r0.btn_all.command()
        assert close(lay.pictures[1].size_mm, (85, 55)) and close(lay.pictures[2].size_mm, (55, 85))
        assert [dlg.rows[i].preset.get() for i in range(3)] == [t("Vizitkarta")] * 3
        assert spots(lay) == [(0, 5, 5, 0), (1, 95, 5, 0), (2, 5, 65, 0)], spots(lay)   # ponovo složeno
        assert dlg._last_preset == "vizitkarta"
        # tačna mera po meri: isti okvir, svaka slika zadržava svoj odnos
        r0.w_var.set("60")
        enter(root, r0.w_entry)
        r0.btn_all.command()
        h = 60 * 55 / 85
        assert close(lay.pictures[1].size_mm, (60, h)) and close(lay.pictures[2].size_mm, (h, 60))
        assert dlg.rows[1].preset.get() == t("Po meri")
        # posle ručnog pomeranja: mere se primene, položaji ostaju
        drag(dlg, center(dlg, 2), (0, 80))
        before = spots(lay)
        choose(dlg.rows[2], "Pasoš")
        dlg.rows[2].btn_all.command()
        assert close(lay.pictures[0].size_mm, (45, 45 * 55 / 85)) and close(lay.pictures[2].size_mm, (45 * 55 / 85, 45))
        assert spots(lay) == before, (before, spots(lay))
    finally:
        dlg.cancel()


def test_turn_whole_page(root):
    """„Okreni 90°“ slike na „Cela strana“ ostaje „Cela strana“ (sada uspravno)."""
    f1 = make_png("foto1.png", 1200, 900, "blue", dpi=72)
    dlg = new_dialog(root, [f1], settings={})
    lay = dlg.layout
    try:
        assert dlg._preset_of(0) == "cela" and close(lay.pictures[0].size_mm, (200, 150))
        dlg.rows[0].btn_turn.command()
        assert lay.pictures[0].turned == 90
        assert close(lay.pictures[0].size_mm, (200, 800 / 3)), lay.pictures[0].size_mm
        assert dlg._preset_of(0) == "cela" and dlg.rows[0].preset.get() == t("Cela strana")
    finally:
        dlg.cancel()


def test_exact_size_over_safe_area(root):
    """Upisana mera veća od sigurne površine (200 mm na uspravnom A4) ostaje tačna i posle ponovnog slaganja."""
    f1 = make_png("foto1.png", 1200, 900, "blue", dpi=72)      # 4:3, počinje na „Cela strana“ 200 × 150
    small = make_png("mala2.png", 100, 100, "green", dpi=96)   # 26,5 mm
    dlg = new_dialog(root, [f1, small], settings={})
    lay = dlg.layout
    row = dlg.rows[0]
    try:
        assert close(lay.pictures[0].size_mm, (200, 150)) and not lay.manually_moved
        type_in(root, row.w_entry, row.w_var, "210")
        assert close(lay.pictures[0].size_mm, (210, 157.5)), lay.pictures[0].size_mm
        assert row.w_var.get() == "210" and not lay.manually_moved
        assert all_inside(lay) and not lay.overlaps(), spots(lay)
        type_in(root, row.w_entry, row.w_var, "297")      # papir je granica, ne sigurna ivica
        assert close(lay.pictures[0].size_mm[0], 210) and row.w_var.get() == "210", row.w_var.get()
        # strelica gore sa 200 ide preko 200
        type_in(root, row.w_entry, row.w_var, "200")
        row.w_entry.invoke("buttonup")
        assert close(lay.pictures[0].size_mm[0], 200.5), lay.pictures[0].size_mm
        assert row.w_var.get() == "200,5"
        # korak visine koji gura širinu preko 200
        type_in(root, row.h_entry, row.h_var, "150")
        row.h_entry.invoke("buttonup")
        assert close(lay.pictures[0].size_mm[1], 150.5) and lay.pictures[0].size_mm[0] > 200, lay.pictures[0].size_mm
        # „Složi ponovo“ i promena papira ne vraćaju na „Cela strana“
        type_in(root, row.w_entry, row.w_var, "210")
        dlg.repack()
        assert close(lay.pictures[0].size_mm[0], 210) and all_inside(lay) and not lay.overlaps()
        dlg._change_paper("A4", "landscape", dlg.orient_seg)
        assert close(lay.pictures[0].size_mm[0], 210), lay.pictures[0].size_mm
        dlg._change_paper("A4", "portrait", dlg.orient_seg)
        assert close(lay.pictures[0].size_mm[0], 210) and all_inside(lay) and not lay.overlaps(), spots(lay)
    finally:
        dlg.cancel()


def type_in(root, widget, var, text):
    """Kao korisnik: fokus u polje, upis, Enter (FocusOut prethodnog polja osvežava ceo red pre upisa)."""
    focus(root, widget)
    var.set(text)
    widget.event_generate("<Return>")


def all_inside(lay):
    pw, ph = lay.page_size()
    e = 1e-6
    return all(x0 >= -e and y0 >= -e and x1 <= pw + e and y1 <= ph + e
               for x0, y0, x1, y1 in (lay.rect(i) for i in range(len(lay.placements))))


def test_press_commits_field(root, a):
    """Klik na sliku dok polje mere ima nepotvrđen upis: upis se potvrdi PRE izbora slike,
    pa ponovno slaganje ne stiže usred prevlačenja."""
    a2 = make_png("vizitkarta2.png", 850, 550, "blue")
    dlg = new_dialog(root, [a, a2], settings=CARDS)
    lay = dlg.layout
    try:
        assert spots(lay) == [(0, 5, 5, 0), (1, 95, 5, 0)], spots(lay)
        row = dlg.rows[0]
        focus(root, row.w_entry)
        row.w_var.set("40")                                      # otkucano, bez Enter
        # slika 1 je na x 95..180, a posle upisa (slika 0 uža) na 50..135: x = 100 je u obe
        x, y = map(round, dlg.to_canvas(100, 30))
        dlg.canvas.event_generate("<ButtonPress-1>", x=x, y=y)
        assert close(lay.pictures[0].size_mm[0], 40), lay.pictures[0].size_mm   # potvrđeno odmah
        assert spots(lay) == [(0, 5, 5, 0), (1, 50, 5, 0)], spots(lay)
        pump(root)                                               # FocusOut polja stiže posle pritiska
        d = dlg._drag
        assert d is not None and dlg.selected == d["i"] and dlg.selected_picture() == 1, (d, dlg.selected)
        p = lay.placements[d["i"]]
        assert (p.x, p.y) == d["start"], ((p.x, p.y), d["start"])   # nije ponovo složeno posle pritiska
        assert close(lay.pictures[0].size_mm[0], 40) and row.w_var.get() == "40"
        dlg.canvas.event_generate("<ButtonRelease-1>", x=x, y=y)
    finally:
        dlg.cancel()


def test_decimal_comma(root, b):
    """Polja mera: decimalni zarez u srpskom, nemačkom i španskom, tačka u engleskom; strelice rade i sa zarezom."""
    try:
        for lang, sep in (("sr", ","), ("de", ","), ("es", ","), ("en", ".")):
            i18n.set_language(lang)
            dlg = new_dialog(root, [b], settings={})
            try:
                row = dlg.rows[0]
                row.w_var.set("42.5")
                enter(root, row.w_entry)
                assert row.w_var.get() == f"42{sep}5", (lang, row.w_var.get())
                assert row.h_var.get() == f"31{sep}9", (lang, row.h_var.get())   # 31,875 -> 31,9
                row.w_entry.invoke("buttonup")
                assert close(dlg.layout.pictures[0].size_mm[0], 43), (lang, dlg.layout.pictures[0].size_mm)
                assert row.w_var.get() == "43", (lang, row.w_var.get())
                row.w_entry.invoke("buttondown")
                row.w_entry.invoke("buttondown")
                assert close(dlg.layout.pictures[0].size_mm[0], 42), (lang, dlg.layout.pictures[0].size_mm)
                row.h_var.set(f"30{sep}5")                     # otkucano, nepotvrđeno, pa strelica
                row.h_entry.invoke("buttonup")
                assert close(dlg.layout.pictures[0].size_mm[1], 31), (lang, dlg.layout.pictures[0].size_mm)
                assert row.h_var.get() == "31"
            finally:
                dlg.cancel()
            assert not row.w_var.trace_info() and not row.h_var.trace_info(), "zatvaranje uklanja praćenje polja"
    finally:
        i18n.set_language("sr")


def main():
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    i18n.set_language("sr")
    a = make_png("vizitkarta.png", 850, 550, "red")     # 216 × 140 mm na 100 dpi; odnos 85:55
    b = make_png("cetiri_tri.png", 400, 300, "blue")    # 4:3
    small = make_png("mala.png", 100, 100, "green", dpi=96)
    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    try:
        test_opens_and_shows(root, a, b)
        test_drag_moves_and_snaps(root, a, b)
        test_keyboard(root, a, b)
        test_size_fields_and_preset(root, a, b, small)
        test_copies_and_pages(root, a, b)
        test_paper_change_asks(root, a, b)
        test_ok_cancel(root, a, b)
        test_tab_scrolls_list(root, [a, b, small] + [make_png(f"s{k}.png", 600, 400, "gray") for k in range(5)])
        test_selection_follows_copies(root, a, b)
        test_paper_colors_dark(root, a, b)
        test_all_languages(root, a, b, small)
        test_reflow(root, a)
        test_apply_to_all(root, a)
        test_turn_whole_page(root)
        test_exact_size_over_safe_area(root)
        test_press_commits_field(root, a)
        test_decimal_comma(root, b)
    finally:
        root.destroy()
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
