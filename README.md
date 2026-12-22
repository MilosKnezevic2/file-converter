# File Converter

A Windows 11 desktop app (ARM64 and x64) that converts documents **locally**: nothing is uploaded
anywhere.

- **PDF → Word, PowerPoint (editable or as images), Excel (tables), images (PNG/JPG)**
- **Word, PowerPoint, Excel, images → PDF** (quality presets, PDF/A, many images into one PDF)
- **Arrange images on paper**: exact sizes in mm (business card, passport photo, 10×15 or your own),
  several images and copies per page, A4 or Letter, portrait or landscape, dragged on a live preview
- **Any supported file into any other format**: pick Word, PowerPoint, Excel, PDF or images once for the
  whole list (e.g. Word → PowerPoint goes through PDF); reorder and remove files before converting
- **Scanned PDFs (OCR)** with the page structure kept: real tables in Word, Excel and PowerPoint
  (also borderless tables and merged cells), formulas as real Word equations, headings, lists and
  pictures in place. Latin and Cyrillic script, bold and italic; Windows OCR as a fallback.
- **Faithful PDF → PowerPoint/Word**: the PDF's own fonts embedded, charts rebuilt as real
  PowerPoint charts, positions checked against an Office export
- Automatic **quality check** after each conversion (missing text, misplaced text, visual
  difference, numbers in Excel)
- PDF tools (merge, split, compress, rotate, reorder pages), watermark, page numbers, password
  protection; page ranges; password-protected PDF and Office files
- Before/after preview, conversion history, watched folders, Explorer right-click menu, dark mode,
  interface in English (default), Serbian, Spanish and German, automatic updates, error log

Office conversions use the installed Microsoft Word, Excel and PowerPoint (hidden instances through
COM); everything else runs in Python (PyMuPDF, pypdfium2, python-pptx, openpyxl, Pillow,
onnxruntime).

The official installer asks for a name and e-mail address once (the author's user list — see the
[privacy notice](PRIVACY.md)); running from source does not.

**Download and install:** see [INSTALL.md](INSTALL.md) or the
[latest release](https://github.com/MilosKnezevic2/file-converter/releases/latest).

> The source code (identifiers, comments, tests) is written in Serbian; the user interface is
> English by default, with Serbian, Spanish and German available in Settings → Language.

## How scanned pages are handled

1. Text: PaddleOCR PP-OCRv6/v5 through onnxruntime (no OpenCV, so it also runs on Windows ARM64);
   per-line script choice (Latin/Cyrillic), word boxes, skew correction, bold/italic detection.
2. Page structure: PP-DocLayoutV3 finds titles, paragraphs, tables, formulas, figures and the
   reading order.
3. Tables: SLANet-plus gives rows, columns and merged cells; cell borders come from the lines on the
   scan (bordered tables) or from the gaps between words (borderless tables).
4. Formulas: PP-FormulaNet-plus S reads them as LaTeX, which becomes a native Word equation
   (LaTeX → MathML → OMML).
5. Word is built from this structure (headings, paragraphs, lists, tables, equations, pictures);
   PowerPoint and Excel get real tables from a vector grid.

All models are Apache 2.0 and run on the CPU; see [THIRD-PARTY-NOTICES](installer/THIRD-PARTY-NOTICES.txt).

## Running from source

Python 3.13 for Windows (ARM64 or x64) and Microsoft Office (for Word/PowerPoint/Excel
conversions).

```powershell
py -m pip install -r konverter\requirements.txt
py -I -X utf8 konverter\ocr_models.py      # OCR and page-structure models (~300 MB, once)
py konverter\app.pyw
```

Without the models, OCR falls back to Windows OCR. The formula model (~330 MB) has no official ONNX
release; `tools\formule_onnx.py` converts it from the official Paddle weights (instructions at the
top of the file). Without it, formulas stay as pictures.

Command-line arguments are described in `konverter\cli.py` (`--u docx --odmah file.pdf`,
`--alati`, `--istorija`, `--pozadina`, `--samotest …`).

## Tests

Every feature has a stand-alone script that prints `OK` at the end:

```powershell
py -I -X utf8 konverter\tests\test_integracija.py
py -I -X utf8 konverter\tests\test_struktura.py   # tables and formulas from scans
py -I -X utf8 tools\i18n_check.py                 # every UI text has an English translation
```

Tests that drive Word, Excel or PowerPoint run only with `KF_WORD=1` / `KF_OFFICE=1` or `--office`.

## Building the installer

```powershell
py -m pip install pyinstaller
py -I -X utf8 installer\build.py      # a few minutes; works in %TEMP%\kf_build
```

The installer's architecture is that of the Python running the build (ARM64 or x64). The build
downloads the models (SHA-256 checked) and signs the files when `KF_SIGN_PFX` or `KF_SIGN_THUMB` is
set. The result is `dist\FileConverter-Setup-<version>-<arm64|x64>.exe`: a per-user install
without administrator rights, with shortcuts, an entry in "Installed apps" and the right-click
menu. Details (setup.exe arguments, uninstalling, what the build packs) are in
`installer\README.md`; `konverter\tests\test_instaler.py` tests the installer under a test name.

## Layout

- `konverter\` — the app (`app.pyw` is the entry point, `converter.py` the conversion core,
  `ocr*.py` / `doc_structure.py` / `scan_docx.py` the scan pipeline), `konverter\tests\` tests,
  `konverter\integration\` feature notes
- `installer\` — build and installer, Windows 11 menu extension (`installer\shellext\`)
- `tools\` — translation check, formula-model conversion

## License

GNU Affero General Public License v3 — see [LICENSE](LICENSE). File Converter uses PyMuPDF, which
is AGPL; third-party licenses are listed in [THIRD-PARTY-NOTICES](installer/THIRD-PARTY-NOTICES.txt).
