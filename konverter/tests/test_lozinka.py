"""Test za fajlove sa lozinkom: py -I -X utf8 konverter\\tests\\test_lozinka.py [--bez-office]

Pravi šifrovane PDF-ove (PyMuPDF) i Office fajlove (Word/Excel/PowerPoint preko
COM-a) u %TEMP%\\kf_lozinka, proverava prepoznavanje, otključavanje, otvaranje sa
lozinkom, tok sa pitanjem i dijalog, pa sve briše.
"""

from __future__ import annotations

import ctypes
import os
import queue
import re
import shutil
import sys
import threading
import time
import tkinter as tk
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import converter as cv  # noqa: E402
import pdf_password as pp  # noqa: E402
import password_dialog as pd  # noqa: E402
import ui_common as ui  # noqa: E402

D = Path(os.environ["TEMP"]) / "kf_lozinka"
PW = "Tajna123"


def expect(exc, fn, text=None):
    try:
        fn()
    except exc as e:
        assert text is None or text in str(e), f"poruka: {e}"
        return e
    raise AssertionError(f"očekivan {exc.__name__}")


# ---------------------------------------------------------------- PDF

def make_pdfs():
    import pymupdf

    def doc():
        d = pymupdf.open()
        d.new_page().insert_text((72, 72), "Tajni PDF 1234,56")
        return d

    with doc() as d:
        d.save(D / "obican.pdf")
    with doc() as d:
        d.save(D / "korisnik.pdf", encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw=PW, owner_pw="vlasnik")
    with doc() as d:
        d.save(D / "vlasnik.pdf", encryption=pymupdf.PDF_ENCRYPT_AES_128, owner_pw="vlasnik",
               permissions=pymupdf.PDF_PERM_ACCESSIBILITY)


def test_pdf():
    import pymupdf

    make_pdfs()
    assert not pp.is_encrypted(D / "obican.pdf")
    assert pp.is_encrypted(D / "korisnik.pdf")
    assert not pp.is_encrypted(D / "vlasnik.pdf")
    assert pp.is_encrypted(D / "vlasnik.pdf", include_restricted=True)
    assert not pp.is_encrypted(D / "nema.pdf")  # nepostojeći fajl ne ruši proveru

    out = pp.unlock_pdf(D / "korisnik.pdf", PW, D / "out" / "a.pdf")
    with pymupdf.open(out) as d:
        assert not d.is_encrypted and "Tajni PDF" in d[0].get_text()
    pp.unlock_pdf(D / "korisnik.pdf", "vlasnik", D / "out" / "b.pdf")  # i vlasnička lozinka otključava
    expect(pp.PasswordError, lambda: pp.unlock_pdf(D / "korisnik.pdf", "pogresna", D / "out" / "c.pdf"),
           "Lozinka nije tačna.")
    expect(pp.PasswordError, lambda: pp.unlock_pdf(D / "korisnik.pdf", None, D / "out" / "c.pdf"),
           "PDF je zaštićen lozinkom.")
    assert not (D / "out" / "c.pdf").exists()
    out = pp.unlock_pdf(D / "vlasnik.pdf", None, D / "out" / "d.pdf")  # prazna lozinka se proba sama
    with pymupdf.open(out) as d:
        assert not d.is_encrypted
    assert issubclass(pp.PasswordError, cv.ConversionError)

    with pp.unlocked_pdf(D / "korisnik.pdf", PW) as tmp:
        assert tmp.name == "korisnik.pdf" and tmp.exists() and tmp.parent != D
        work = tmp.parent
    assert not work.exists()


def test_flow():
    tries = []

    def attempt(password):
        tries.append(password)
        if password != PW:
            raise pp.PasswordError("loša")
        return "ok"

    def asker(answers):
        asked = []

        def ask(error):
            asked.append(error)
            return answers.pop(0)
        return ask, asked

    ask, asked = asker([])
    assert pp.with_password(attempt, ask, known=PW) == ("ok", PW) and not asked
    tries.clear()
    ask, asked = asker(["x", PW])
    assert pp.with_password(attempt, ask) == ("ok", PW)
    assert tries == [None, "x", PW] and asked[0] is None and "Preostalo pokušaja: 2" in asked[1]
    ask, asked = asker([PW])
    pp.with_password(attempt, ask, known="stara")
    assert "Zapamćena lozinka" in asked[0]
    ask, asked = asker(["a", "b", "c"])
    e = expect(pp.PasswordError, lambda: pp.with_password(attempt, ask), "3 pokušaja")
    assert not isinstance(e, pp.PasswordCancelled) and len(asked) == 3
    ask, asked = asker(["a", None])
    expect(pp.PasswordCancelled, lambda: pp.with_password(attempt, ask), "Preskočeno")

    # convert_protected nad pravim PDF -> Excel (bez Office-a)
    with cv.OfficeSession() as s:
        dst, used = pp.convert_protected(s, D / "korisnik.pdf", cv.EXCEL, ask=lambda e: PW)
        assert dst == D / "korisnik.xlsx" and dst.exists() and used == PW
        dst, used = pp.convert_protected(s, D / "vlasnik.pdf", cv.EXCEL, D / "izlaz",
                                         ask=lambda e: (_ for _ in ()).throw(AssertionError("ne sme da pita")))
        assert dst == D / "izlaz" / "vlasnik.xlsx" and used is None
        dst, used = pp.convert_protected(s, D / "obican.pdf", cv.EXCEL, D / "izlaz")
        assert dst.name == "obican.xlsx" and used is None
        expect(pp.PasswordCancelled, lambda: pp.convert_protected(s, D / "korisnik.pdf", cv.EXCEL, D / "izlaz"))
        assert not (D / "izlaz" / "korisnik.xlsx").exists()


# ---------------------------------------------------------------- Office

class Guard:
    """Ako skrivena instanca ipak otvori dijalog („Password“, „Printer Setup“), zatvori
    ga (WM_CLOSE) da test ne visi; Office tada sam baci grešku. Procese ne gasi:
    PowerPoint je jedna instanca za sve, pa može da je koristi i neko drugi."""

    def __init__(self, session):
        self.session, self.found = session, []
        self.stop = threading.Event()

    def __enter__(self):
        import win32con
        import win32gui
        import win32process

        def visit(hwnd, owned):
            if (win32gui.IsWindowVisible(hwnd) and win32process.GetWindowThreadProcessId(hwnd)[1] in owned
                    and re.search(r"password|lozink|printer|štampa", win32gui.GetWindowText(hwnd), re.I)):
                self.found.append(win32gui.GetWindowText(hwnd))
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            return True

        def run():
            while not self.stop.wait(1):
                owned = {pid for pids in list(self.session._pids.values()) for pid in pids}
                win32gui.EnumWindows(visit, owned)
        threading.Thread(target=run, daemon=True).start()
        return self

    def __exit__(self, *exc):
        self.stop.set()
        assert not self.found, f"Office je otvorio prozor: {self.found}"


def make_office(s):
    word = s.app("Word")
    for name, fmt, pw in (("w.docx", 16, PW), ("w.doc", 0, PW), ("obican.docx", 16, None), ("obican.doc", 0, None)):
        doc = word.Documents.Add()
        doc.Content.Text = "Tajni tekst"
        if pw:
            doc.Password = pw  # SaveAs2(Password=...) Word preko kasnog povezivanja ignoriše
        doc.SaveAs2(str(D / name), FileFormat=fmt)
        doc.Close(0)
    excel = s.app("Excel")
    for name, fmt, pw in (("x.xlsx", 51, PW), ("x.xls", 56, PW), ("obican.xlsx", 51, None)):
        wb = excel.Workbooks.Add()
        wb.Worksheets(1).Range("A1").Value = "Tajno"
        wb.SaveAs(str(D / name), fmt, pw) if pw else wb.SaveAs(str(D / name), fmt)
        wb.Close(False)
    wb = excel.Workbooks.Add()  # zaštićena struktura: .xls je šifrovan podrazumevanom lozinkom
    wb.Worksheets(1).Range("A1").Value = "Struktura"
    wb.Protect("abc", True)
    wb.SaveAs(str(D / "struktura.xls"), 56)
    wb.Close(False)
    ppt = s.app("PowerPoint")
    for name, fmt, pw in (("p.pptx", 24, PW), ("p.ppt", 1, PW), ("obican.ppt", 1, None)):
        pr = ppt.Presentations.Add(WithWindow=False)
        pr.Slides.Add(1, 2).Shapes(1).TextFrame.TextRange.Text = "Tajni slajd"
        if pw:
            pr.Password = pw
        pr.SaveAs(str(D / name), fmt)
        pr.Close()


def office_to_pdf(session, src, target, out_dir=None, password=None):
    """Kao converter.word_to_pdf / excel_to_pdf / ppt_to_pdf posle izmena iz beleške 02."""
    src = Path(src)
    dst = Path(out_dir or src.parent) / f"{src.stem}.pdf"
    dst.parent.mkdir(exist_ok=True)
    kind = cv.kind_of(src)
    if kind == cv.WORD:
        doc = pp.open_word(session.app("Word"), src, password)
        cv.retry(lambda: doc.ExportAsFixedFormat(OutputFileName=str(dst), ExportFormat=17))
        doc.Close(SaveChanges=0)
    elif kind == cv.EXCEL:
        excel = session.app("Excel")
        wb = pp.open_excel(excel, src, password)
        cv._with_pdf_printer(excel, lambda: cv.retry(lambda: wb.ExportAsFixedFormat(0, str(dst))))
        wb.Close(SaveChanges=False)
    else:
        pres = pp.open_powerpoint(session.app("PowerPoint"), src, password)
        cv.retry(lambda: pres.SaveAs(str(dst), 32))
        pres.Close()
    return dst


def test_office():
    enc = ["w.docx", "w.doc", "x.xlsx", "x.xls", "p.pptx", "p.ppt"]
    plain = ["obican.docx", "obican.doc", "obican.xlsx", "obican.ppt"]
    with cv.OfficeSession() as s:
        with Guard(s):
            make_office(s)
    for name in enc:
        assert pp.is_encrypted(D / name), name
    for name in plain:
        assert not pp.is_encrypted(D / name), name
    assert pp.is_encrypted(D / "struktura.xls")  # FILEPASS postoji, ali Excel ga otvara bez pitanja

    opener = {cv.WORD: ("Word", pp.open_word), cv.EXCEL: ("Excel", pp.open_excel),
              cv.PPT: ("PowerPoint", pp.open_powerpoint)}
    with cv.OfficeSession() as s:
        with Guard(s):
            for name in enc + plain + ["struktura.xls"]:
                app, fn = opener[cv.kind_of(name)]
                is_plain = name not in enc
                for password in (None, "pogresna", PW):
                    try:
                        obj = fn(s.app(app), D / name, password)
                    except pp.PasswordError as e:
                        assert not is_plain and password != PW, (name, password, e)
                        assert str(e) == ("Lozinka nije tačna." if password else "Fajl je zaštićen lozinkom.")
                        continue
                    assert is_plain or password == PW, (name, password)
                    obj.Close(0) if app == "Word" else obj.Close() if app == "PowerPoint" else obj.Close(False)

            # ceo tok: prvo bez lozinke, pa pogrešna, pa tačna
            for name in enc:
                answers = ["pogresna", PW]
                errors = []

                def ask(error):
                    errors.append(error)
                    return answers.pop(0)
                dst, used = pp.convert_protected(s, D / name, cv.PDF, D / "pdf", ask=ask, convert=office_to_pdf)
                assert used == PW and dst.exists() and dst.stat().st_size > 0, name
                assert errors[0] is None and "Preostalo" in errors[1], errors
                import pymupdf
                with pymupdf.open(dst) as d:
                    assert "Tajn" in d[0].get_text(), name
            # zapamćena lozinka („Primeni na sve“): bez pitanja
            dst, used = pp.convert_protected(s, D / "x.xls", cv.PDF, D / "pdf2", known=PW, convert=office_to_pdf,
                                             ask=lambda e: (_ for _ in ()).throw(AssertionError("pitao")))
            assert dst.exists() and used == PW
            # zaštićena struktura i nešifrovani: bez pitanja
            for name in ("struktura.xls", "obican.docx"):
                dst, used = pp.convert_protected(s, D / name, cv.PDF, D / "pdf2", convert=office_to_pdf)
                assert dst.exists() and used is None, name


# ---------------------------------------------------------------- dijalog

def dialogs(root):
    return [w for w in root.winfo_children() if isinstance(w, pd.PasswordDialog)]


def test_dialog():
    root = tk.Tk()
    root.withdraw()
    ui.setup_display(root)

    def later(fn, ms=150):
        root.after(ms, fn)

    def key(dlg, keysym, fallback):
        # Tastatura stiže samo prozoru u fokusu, a Windows ne da fokus prozoru iz pozadine
        assert dlg.bind(f"<{keysym}>")
        dlg.entry.focus_force()
        dlg.entry.event_generate(f"<{keysym}>")
        later(lambda: dlg.winfo_exists() and fallback(), 1000)

    # tačan unos + „Primeni na sve“
    def fill():
        dlg = dialogs(root)[0]
        assert dlg.error.cget("text") == "" and dlg.entry.cget("show") == "•"
        dlg.var.set(PW)
        dlg.show_var.set(True)
        dlg._toggle_show()
        assert dlg.entry.cget("show") == ""
        dlg.all_var.set(True)
        dlg.btn_ok.event_generate("<Button-1>")
    later(fill)
    assert pd.ask_password(root, "ugovor.pdf") == (PW, True)

    # prazan unos ne zatvara dijalog; poruka o grešci se vidi; Escape = odustajanje
    def empty():
        dlg = dialogs(root)[0]
        assert dlg.error.cget("text") == "Lozinka nije tačna."
        assert dlg.all_var.get() is True
        dlg._ok()
        assert dlg.winfo_exists() and "Upiši lozinku" in dlg.error.cget("text")
        key(dlg, "Escape", dlg._cancel)
    later(empty)
    assert pd.ask_password(root, "x" * 120 + ".pdf", "Lozinka nije tačna.", apply_all=True) == (None, True)

    # Enter potvrđuje
    def enter():
        dlg = dialogs(root)[0]
        dlg.var.set("abc")
        key(dlg, "Return", dlg._ok)
    later(enter)
    assert pd.ask_password(root, "a.docx") == ("abc", False)

    # pozadinski thread traži lozinku, glavni thread odgovara iz petlje kao App._poll
    events: queue.Queue = queue.Queue()
    result = {}
    worker = threading.Thread(target=lambda: result.update(r=pd.ask_from_thread(events.put, "b.xlsx", None, False)))
    stop = {"poll": True}

    def poll():
        try:
            while True:
                ev = events.get_nowait()
                if ev[0] == "password":
                    later(lambda: (dialogs(root)[0].var.set("iz-threada"), dialogs(root)[0]._ok()))
                    ev[1].show(root)
        except queue.Empty:
            pass
        if stop["poll"]:
            root.after(50, poll)
    root.after(50, poll)
    worker.start()
    t0 = time.time()
    while worker.is_alive() and time.time() - t0 < 10:
        root.update()
        time.sleep(0.02)
    stop["poll"] = False
    assert result.get("r") == ("iz-threada", False), result

    # otkazivanje dok pozadinski thread čeka
    req = pd.PasswordRequest("c.pdf")
    assert req.wait(cancelled=lambda: True, step=0.01) == (None, False)
    root.destroy()


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    shutil.rmtree(D, ignore_errors=True)
    D.mkdir(parents=True)
    try:
        test_pdf()
        print("pdf OK")
        test_flow()
        print("tok OK")
        test_dialog()
        print("dijalog OK")
        if "--bez-office" not in sys.argv:
            test_office()
            print("office OK")
    finally:
        shutil.rmtree(D, ignore_errors=True)
    print("OK")


if __name__ == "__main__":
    main()
