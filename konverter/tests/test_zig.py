"""Test vodenog žiga, brojeva strana i zaštite (pdf_stamp.py) i kartica (stamp_ui.py).

    py -I -X utf8 konverter\\tests\\test_zig.py
"""

from __future__ import annotations

import os
import shutil
import sys
import time
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import pymupdf  # noqa: E402

import pdf_stamp as ps  # noqa: E402
import pdf_tools as pt  # noqa: E402
import ui_common  # noqa: E402

TMP = Path(os.environ.get("TEMP", "C:/Temp")) / "kf_zig"
TEXT = "Poverljivo čćšđž ČĆŠĐŽ"
calls: list = []


def make_pdf(path: Path, n: int = 4, rotations=(0, 90, 180, 270)) -> Path:
    doc = pymupdf.open()
    for i in range(n):
        page = doc.new_page(width=595, height=842)
        page.insert_text((72, 72), f"Sadrzaj {i + 1}", fontsize=14)
        page.set_rotation(rotations[i % len(rotations)])
    doc.save(path)
    doc.close()
    return path


def make_png(path: Path) -> Path:
    from PIL import Image

    im = Image.new("RGBA", (300, 150), (20, 80, 200, 255))
    im.save(path)
    return path


def expect_error(fn, *a, **kw) -> str:
    try:
        fn(*a, **kw)
    except pt.ToolError as e:
        return str(e)
    raise AssertionError(f"{fn.__name__} je trebalo da baci ToolError")


def lines_with(page, needle: str) -> list[dict]:
    out = []
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            text = "".join(s["text"] for s in ln["spans"])
            if needle in text:
                out.append({"text": text, "bbox": pymupdf.Rect(ln["bbox"]), "dir": ln["dir"]})
    return out


def visible(page, rect: pymupdf.Rect) -> pymupdf.Rect:
    """Pravougaonik iz get_text (nerotirane koordinate) u vidljive koordinate strane."""
    return rect * page.rotation_matrix


def visible_dir(page, d) -> tuple[float, float]:
    m = page.rotation_matrix
    return d[0] * m.a + d[1] * m.c, d[0] * m.b + d[1] * m.d


# ------------------------------------------------------------------ pdf_stamp

def test_text_watermark():
    src = make_pdf(TMP / "a.pdf")
    out = ps.add_text_watermark(src, TMP / "w_c.pdf", TEXT, position="centar", opacity=0.3, color="#C62F2F")
    with pymupdf.open(out) as doc:
        for page in doc:
            found = lines_with(page, TEXT)
            assert len(found) == 1, (page.number, page.get_text())
            vis = visible(page, found[0]["bbox"])
            c = pymupdf.Point(page.rect.width / 2, page.rect.height / 2)
            assert abs((vis.x0 + vis.x1) / 2 - c.x) < 0.05 * page.rect.width, (page.rotation, vis, c)
            assert abs((vis.y0 + vis.y1) / 2 - c.y) < 0.05 * page.rect.height, (page.rotation, vis, c)
            dx, dy = visible_dir(page, found[0]["dir"])
            assert dx > 0.99 and abs(dy) < 0.01, (page.rotation, dx, dy)  # vodoravno, s leva na desno
            assert vis.width > 0.5 * page.rect.width  # automatska veličina
            spans = [s for s in page.get_texttrace() if "č" in "".join(chr(c[0]) for c in s["chars"])]
            assert spans and abs(spans[0]["opacity"] - 0.3) < 0.01, spans[:1]
            assert spans[0]["color"] == (198 / 255, 47 / 255, 47 / 255) or \
                max(abs(a - b) for a, b in zip(spans[0]["color"], (0.776, 0.184, 0.184))) < 0.01
            fonts = page.get_fonts()
            assert any("Arial" in f[3] and f[1] == "ttf" for f in fonts), fonts  # ugrađen TrueType
        assert "Sadrzaj 3" in doc[2].get_text()

    out = ps.add_text_watermark(src, TMP / "w_d.pdf", "DIJAGONALA", position="dijagonalno", font_size=40)
    with pymupdf.open(out) as doc:
        for page in doc:
            (ln,) = lines_with(page, "DIJAGONALA")
            dx, dy = visible_dir(page, ln["dir"])
            want = -page.rect.height / page.rect.width  # raste od donjeg levog ka gornjem desnom uglu
            assert dx > 0 and dy < 0 and abs(dy / dx - want) < 0.02, (page.rotation, dx, dy, want)

    out = ps.add_text_watermark(src, TMP / "w_a.pdf", "UGAO", position="centar", angle=90, font_size=30)
    with pymupdf.open(out) as doc:
        dx, dy = visible_dir(doc[0], lines_with(doc[0], "UGAO")[0]["dir"])
        assert abs(dx) < 0.01 and dy < -0.99, (dx, dy)  # 90° = odozdo nagore

    out = ps.add_text_watermark(src, TMP / "w_p.pdf", "KOPIJA", position="ponovljeno", pages=[2, 4])
    with pymupdf.open(out) as doc:
        assert "KOPIJA" not in doc[0].get_text() and "KOPIJA" not in doc[2].get_text()
        assert doc[1].get_text().count("KOPIJA") >= 8, doc[1].get_text().count("KOPIJA")
        assert doc[3].get_text().count("KOPIJA") >= 8

    out = ps.add_text_watermark(src, TMP / "w_m.pdf", "Prvi red\nDrugi red", position="centar", behind=True)
    with pymupdf.open(out) as doc:
        assert len(lines_with(doc[0], "Prvi red")) == 1 and len(lines_with(doc[0], "Drugi red")) == 1

    expect_error(ps.add_text_watermark, src, TMP / "x.pdf", "   ")
    expect_error(ps.add_text_watermark, src, TMP / "x.pdf", "a", position="levo")
    expect_error(ps.add_text_watermark, src, TMP / "x.pdf", "a", pages=[9])
    expect_error(ps.parse_color, "#xyz")
    assert ps.parse_color("#FF0000") == (1.0, 0.0, 0.0) and ps.parse_color((255, 0, 0)) == (1.0, 0.0, 0.0)

    # ista putanja: menja sam fajl, bez privremenih ostataka
    inplace = TMP / "isti.pdf"
    shutil.copyfile(src, inplace)
    ps.add_text_watermark(inplace, inplace, "ISTI")
    with pymupdf.open(inplace) as doc:
        assert "ISTI" in doc[0].get_text()
    assert not list(TMP.glob("~kf*"))

    # veličina: font se ne ugrađuje ceo za svaku stranu
    big = make_pdf(TMP / "veliki.pdf", 40)
    out = ps.add_text_watermark(big, TMP / "veliki_zig.pdf", TEXT, progress=lambda d, n: calls.append((d, n)))
    added = out.stat().st_size - big.stat().st_size
    assert added < 200_000, added
    assert calls[-1] == (40, 40)
    print("tekstualni žig: OK, +", pt.human_size(added), "za 40 strana")


def test_image_watermark():
    src = make_pdf(TMP / "a.pdf")
    png = make_png(TMP / "logo.png")
    out = ps.add_image_watermark(src, TMP / "i.pdf", png, scale=0.25, opacity=0.5, position="gore-desno")
    with pymupdf.open(out) as doc:
        xrefs = {doc[i].get_images(full=True)[0][0] for i in range(doc.page_count)}
        assert len(xrefs) == 1, xrefs  # slika ugrađena jednom
        xref = xrefs.pop()
        assert doc[0].get_images(full=True)[0][1] > 0  # SMask (providnost)
        for page in doc:
            (r,) = page.get_image_rects(xref)
            vis = visible(page, r)
            W, H = page.rect.width, page.rect.height
            assert abs(vis.width - 0.25 * W) < 1 and abs(vis.height - vis.width / 2) < 1, (page.rotation, vis)
            assert abs(vis.x1 - (W - ps.MARGIN)) < 1 and abs(vis.y0 - ps.MARGIN) < 1, (page.rotation, vis)
            pix = page.get_pixmap(dpi=36)  # poluprovidna plava preko bele, u vidljivom uglu strane
            r, g, b = pix.pixel(int(vis.x0 + vis.width / 2) // 2, int(vis.y0 + vis.height / 2) // 2)
            assert 120 < r < 150 and 155 < g < 185 and b > 220, (page.rotation, r, g, b)
    out = ps.add_image_watermark(src, TMP / "i2.pdf", png.read_bytes(), scale=0.2, position="ponovljeno")
    with pymupdf.open(out) as doc:
        xref = doc[0].get_images()[0][0]
        assert len(doc[0].get_image_rects(xref)) >= 6
    expect_error(ps.add_image_watermark, src, TMP / "x.pdf", TMP / "nema.png")
    expect_error(ps.add_image_watermark, src, TMP / "x.pdf", png, position="dijagonalno")
    print("žig slikom: OK")


def test_page_numbers():
    assert ps.page_labels(3) == ["Strana 1 od 3", "Strana 2 od 3", "Strana 3 od 3"]
    assert ps.page_labels(4, "{n}/{N}", start=5, skip_first=True) == [None, "5/7", "6/7", "7/7"]
    assert ps.page_labels(1, "{n}", skip_first=True) == ["1"]  # jedina strana se ne preskače
    expect_error(ps.page_labels, 3, "Strana {x}")
    expect_error(ps.page_labels, 3, "{n}", start="a")

    src = make_pdf(TMP / "a.pdf")
    out = ps.add_page_numbers(src, TMP / "n.pdf", "Strana {n} od {N}", position="dole-desno")
    with pymupdf.open(out) as doc:
        for page in doc:
            label = f"Strana {page.number + 1} od 4"
            (ln,) = lines_with(page, label)
            vis = visible(page, ln["bbox"])
            W, H = page.rect.width, page.rect.height
            assert abs(vis.x1 - (W - ps.MARGIN)) < 2 and H - ps.MARGIN - 12 < vis.y1 < H - ps.MARGIN + 4, \
                (page.rotation, vis)
            dx, dy = visible_dir(page, ln["dir"])
            assert dx > 0.99, (page.rotation, dx, dy)

    out = ps.add_page_numbers(src, TMP / "n2.pdf", "– {n} –", position="gore-centar", start=3, skip_first=True,
                              font_size=14)
    with pymupdf.open(out) as doc:
        assert "–" not in doc[0].get_text()
        assert [lines_with(doc[i], "–")[0]["text"] for i in (1, 2, 3)] == ["– 3 –", "– 4 –", "– 5 –"]
        vis = visible(doc[1], lines_with(doc[1], "–")[0]["bbox"])
        assert vis.y0 >= ps.MARGIN - 1 and vis.y1 < ps.MARGIN + 20 and \
            abs((vis.x0 + vis.x1) / 2 - doc[1].rect.width / 2) < 2, vis
    expect_error(ps.add_page_numbers, src, TMP / "x.pdf", position="sredina")
    print("brojevi strana: OK")


def test_protection():
    src = make_pdf(TMP / "a.pdf")
    out = ps.protect(src, TMP / "z.pdf", user_pw="korisnik", owner_pw="vlasnik", allow_print=True,
                     allow_copy=False, allow_edit=False)
    with pymupdf.open(out) as doc:
        assert doc.needs_pass, "PDF mora da traži lozinku"
        assert "AES" in (doc.metadata or {}).get("encryption", "") or doc.is_encrypted
        assert doc.authenticate("pogresna") == 0
    with pymupdf.open(out) as doc:
        assert doc.authenticate("korisnik") == 2
        perm = doc.permissions
        assert perm & pymupdf.PDF_PERM_PRINT and not perm & pymupdf.PDF_PERM_COPY
        assert not perm & pymupdf.PDF_PERM_MODIFY and not perm & pymupdf.PDF_PERM_ANNOTATE
        assert "Sadrzaj 1" in doc[0].get_text()
    with pymupdf.open(out) as doc:
        assert doc.authenticate("vlasnik") & 4
        assert doc.permissions & pymupdf.PDF_PERM_COPY
    with pymupdf.open(out) as doc:  # vrsta šifrovanja direktno iz trailer-a
        kind, enc = doc.xref_get_key(-1, "Encrypt")
        if kind == "xref":
            enc = doc.xref_object(int(enc.split()[0]), compressed=True)
        assert "/V 5" in enc and "/R 6" in enc and "/AESV3" in enc, f"nije AES-256: {enc[:120]}"

    # samo lozinka vlasnika: otvara se slobodno, ali dozvole važe
    out2 = ps.protect(src, TMP / "z2.pdf", owner_pw="vlasnik", allow_print=False, allow_copy=True)
    with pymupdf.open(out2) as doc:
        assert not doc.needs_pass
        assert not doc.permissions & pymupdf.PDF_PERM_PRINT and doc.permissions & pymupdf.PDF_PERM_COPY
    info = ps.protection_info(out2)
    assert info["encrypted"] and not info["needs_pass"] and not info["print"] and info["copy"] and not info["edit"]
    assert ps.protection_info(out)["needs_pass"] and not ps.protection_info(src)["encrypted"]

    expect_error(ps.protect, src, TMP / "x.pdf", "a", None)
    expect_error(ps.protect, src, TMP / "x.pdf", "isto", "isto")
    assert "već zaštićen" in expect_error(ps.protect, out2, TMP / "x.pdf", None, "novi")
    assert "lozink" in expect_error(ps.protect, out, TMP / "x.pdf", None, "novi")
    # zaštićen fajl ne sme da se menja bez uklanjanja zaštite
    assert "izmene" in expect_error(ps.add_text_watermark, out2, TMP / "x.pdf", "a")
    assert "lozink" in expect_error(ps.add_page_numbers, out, TMP / "x.pdf")

    # uklanjanje
    assert "nije tačna" in expect_error(ps.unprotect, out, TMP / "x.pdf", "pogresna")
    assert "vlasnika" in expect_error(ps.unprotect, out, TMP / "x.pdf", "korisnik")
    assert "nije zaštićen" in expect_error(ps.unprotect, src, TMP / "x.pdf", "bilo")
    free = ps.unprotect(out, TMP / "free.pdf", "vlasnik")
    with pymupdf.open(free) as doc:
        assert not doc.needs_pass and not (doc.metadata or {}).get("encryption")
        assert "Sadrzaj 2" in doc[1].get_text()
    # lozinka za otvaranje je dovoljna kad nema ograničenja
    open_only = ps.protect(src, TMP / "z3.pdf", user_pw="k", owner_pw="v", allow_print=True, allow_copy=True,
                           allow_edit=True)
    with pymupdf.open(ps.unprotect(open_only, TMP / "free3.pdf", "k")) as doc:
        assert not doc.needs_pass
    print("zaštita: OK")


def test_after_convert_and_preview():
    sealed = ps.seal({"user": "", "owner": "tajna-ž"})
    assert "tajna" not in sealed and ps.unseal(sealed) == {"user": "", "owner": "tajna-ž"}
    assert ps.unseal("nije-base64!") is None and ps.unseal("") is None

    s = {"zig_posle_zig": True, "zig_posle_brojevi": True, "zig_posle_zastita": True, "zig_tekst": "NACRT đ",
         "zig_pozicija": "centar", "zig_brojevi_format": "{n}/{N}", "zig_posle_lozinke": sealed,
         "zig_zastita_stampa": False}
    assert ps.after_convert_steps(s) == ["brojevi", "zig", "zastita"]
    assert ps.after_convert_summary(s) == "brojevi strana, vodeni žig, zaštita lozinkom"
    assert ps.after_convert_steps({}) == [] and ps.after_convert_summary({}) == ""
    pdf = make_pdf(TMP / "posle.pdf", 3, (0,))
    assert ps.apply_after_convert(pdf, s) == ["brojevi", "zig", "zastita"]
    with pymupdf.open(pdf) as doc:
        assert not doc.needs_pass and not doc.permissions & pymupdf.PDF_PERM_PRINT
        assert doc.authenticate("tajna-ž") & 4
        text = doc[1].get_text()
        assert "NACRT đ" in text and "2/3" in text, text
    assert ps.apply_after_convert(pdf, {}) == []
    # zaštita bez sačuvane lozinke ne prolazi (fajl ostaje)
    pdf2 = make_pdf(TMP / "posle2.pdf", 1)
    expect_error(ps.apply_after_convert, pdf2, {"zig_posle_zastita": True})
    assert pdf2.exists()

    data, count = ps.preview_source(make_pdf(TMP / "a.pdf"))
    assert count == 4
    with pymupdf.open(stream=data) as small:
        assert small.page_count == 2
    for op, params in (("tekst", ps.text_params({})), ("brojevi", ps.number_params({"zig_brojevi_bez_prve": True})),
                       ("slika", {**ps.image_params({}), "image": (TMP / "logo.png").read_bytes()}), ("", {})):
        png = ps.preview_png(data, op, params, (120, 160), count)
        pix = pymupdf.Pixmap(png)
        assert pix.width <= 121 and pix.height <= 161 and max(pix.width, pix.height) >= 110, (op, pix.width,
                                                                                               pix.height)
    print("posle konverzije i pregled: OK")


# ------------------------------------------------------------------ kartice

def pump(root: tk.Tk, cond, timeout: float = 30.0):
    end = time.time() + timeout
    while not cond():
        if time.time() > end:
            raise AssertionError("isteklo vreme čekanja")
        root.update()
        time.sleep(0.01)
    root.update()


def test_ui():
    ui_common.SETTINGS_FILE = TMP / "podesavanja.json"  # ne diramo prava podešavanja
    ui_common.save_settings({"pdf_target": "docx", "out_mode": "same"})
    import stamp_ui
    import tools_window as tw

    root = tk.Tk()
    root.withdraw()
    ui_common.setup_display(root)
    stamp_ui.register()
    win = tw.open_tools(root)
    win.geometry("+-3000+-3000")  # van ekrana, ali sa stvarnom veličinom (pregled treba platno)
    assert list(win._tools)[-3:] == ["zig", "brojevi", "zastita"]
    idle = lambda: not win.busy() and win._events.empty()  # noqa: E731

    src = make_pdf(TMP / "ui.pdf", 3)
    # Vodeni žig
    win.add_files([src, TMP / "lazni.txt"], "zig")
    zig = win.frame("zig")
    assert win.current == "zig" and len(zig.files) == 1
    zig.text_var.set("UI žig ČĆ")
    zig.text_pos.select("ponovljeno")
    pump(root, lambda: zig.canvas.winfo_width() > 50, 5)
    zig.render_preview()
    assert zig._photo is not None and zig._photo.width() > 50
    zig._go()
    pump(root, idle)
    out = TMP / "ui_žig.pdf"
    assert out.exists(), list(TMP.iterdir())
    with pymupdf.open(out) as doc:
        assert doc[0].get_text().count("UI žig ČĆ") >= 4
    row = zig.tree.item(zig.tree.get_children()[0])
    assert row["values"][2].startswith("✓") and row["tags"] == ["done"], row
    st = ui_common.load_settings()
    assert st["zig_tekst"] == "UI žig ČĆ" and st["zig_pozicija"] == "ponovljeno" and st["pdf_target"] == "docx"
    # slika bez izabrane slike: greška i pregled bez žiga
    zig.kind_seg.select("slika")
    zig.render_preview()
    zig.after_var.set(True)
    zig._on_after()
    assert not zig.after_var.get() and "sliku" in win.status.cget("text")
    zig.set("zig_slika", str(TMP / "logo.png"))
    zig.size.scale.set(30)
    zig.size._changed()
    assert zig.s["zig_slika_velicina"] == 30
    zig.after_var.set(True)
    zig._on_after()
    assert ui_common.load_settings()["zig_posle_zig"] is True

    # Brojevi strana
    win.add_files([src], "brojevi")
    br = win.frame("brojevi")
    br.fmt_var.set("{n} / {N}")
    br.skip_var.set(True)
    br.set("zig_brojevi_bez_prve", True)
    pump(root, lambda: br.canvas.winfo_height() > 50, 5)
    br.render_preview()
    assert br._photo is not None
    br.start_var.set("x")
    expect = None
    try:
        br.params()
    except pt.ToolError as e:
        expect = str(e)
    assert expect and "ceo broj" in expect
    br._go()  # neispravan početni broj: posao se ne pokreće
    assert not win.busy() and win.status.cget("fg") == ui_common.C["err"]
    br.start_var.set("1")
    br._go()
    pump(root, idle)
    with pymupdf.open(TMP / "ui_numerisano.pdf") as doc:
        assert [lines_with(p, " / ")[0]["text"] if lines_with(p, " / ") else None for p in doc] == \
            [None, "1 / 2", "2 / 2"]

    # Zaštita i uklanjanje
    win.add_files([src], "zastita")
    zs = win.frame("zastita")
    zs.owner_var.set("vl")
    zs.user_var.set("ko")
    pump(root, lambda: zs.canvas.winfo_height() > 50, 5)
    zs.render_preview()
    assert zs._photo is not None
    zs._go()
    pump(root, idle)
    prot = TMP / "ui_zaštićeno.pdf"
    with pymupdf.open(prot) as doc:
        assert doc.needs_pass and doc.authenticate("ko") == 2
    zs.after_var.set(True)
    zs._on_after()
    st = ui_common.load_settings()
    assert st["zig_posle_zastita"] is True and ps.unseal(st["zig_posle_lozinke"]) == {"user": "ko", "owner": "vl"}
    assert "\"owner\"" not in ui_common.SETTINGS_FILE.read_text(encoding="utf-8")  # nije čitljivo
    zs.owner_var.set("novo")
    zs.flush()
    assert ps.unseal(ui_common.load_settings()["zig_posle_lozinke"])["owner"] == "novo"
    zs.after_var.set(False)
    zs._on_after()
    assert ui_common.load_settings()["zig_posle_lozinke"] == ""

    zs.mode_seg.select("ukloni")
    assert zs.btn_go.cget("text") == "Ukloni zaštitu"
    zs.tree.delete(*zs.tree.get_children())
    zs.files.clear()
    zs.add_files([prot])
    assert zs.tree.item(zs.tree.get_children()[0])["values"][1] == "🔒"
    zs.render_preview()  # zaključan: poruka umesto sličice
    zs.pw_var.set("ko")
    zs._go()
    pump(root, idle)
    row = zs.tree.item(zs.tree.get_children()[0])
    assert row["values"][2].startswith("✕") and "vlasnika" in row["values"][2], row
    zs.pw_var.set("novo-pogresno")
    zs._go()
    pump(root, idle)
    zs.pw_var.set("vl")
    zs._go()
    pump(root, idle)
    free = TMP / "ui_zaštićeno_otključano.pdf"
    with pymupdf.open(free) as doc:
        assert not doc.needs_pass and "Sadrzaj 1" in doc[0].get_text()

    badge = stamp_ui.AfterConvertBadge(root, lambda: None)
    assert badge.refresh() and "vodeni žig" in badge.label.cget("text")
    win._on_close()
    root.update()
    root.destroy()
    print("kartice: OK")


if __name__ == "__main__":
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        test_text_watermark()
        test_image_watermark()
        test_page_numbers()
        test_protection()
        test_after_convert_and_preview()
        test_ui()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    print("OK")
