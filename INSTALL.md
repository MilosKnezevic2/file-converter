# Installing File Converter

*(Srpsko uputstvo je [ispod](#uputstvo-za-instalaciju-srpski).)*

## 1. Requirements

| | |
|---|---|
| Windows | Windows 11, 64-bit (ARM64 or x64). Windows 10 64-bit may work but is not tested. |
| Microsoft Office | Word, Excel and PowerPoint (desktop, e.g. Microsoft 365) for conversions **to and from** Office files. PDF → Excel, PDF → PowerPoint, images and the PDF tools work without Office. |
| Disk space | about 1.5 GB |
| Memory | 8 GB RAM recommended (scanned documents use the recognition models) |
| Rights | a normal user account — no administrator rights needed |

## 2. Pick the right installer

Open **Settings → System → About** and look at **System type**:

- **ARM-based processor** (Snapdragon, Copilot+ PCs) → `FileConverter-Setup-<version>-arm64.exe`
- **x64-based processor** (Intel, AMD) → `FileConverter-Setup-<version>-x64.exe`

The x64 installer also runs on ARM PCs (through emulation), just slower.

## 3. Download

Download the installer from the
[latest release](https://github.com/MilosKnezevic2/file-converter/releases/latest) (about 560–590 MB;
most of it is the recognition models for scanned documents).

Optionally, check that the download is intact: open PowerShell in the download folder and compare
the result with the SHA-256 listed in the release notes:

```powershell
Get-FileHash .\FileConverter-Setup-1.4.0-arm64.exe -Algorithm SHA256
```

## 4. Install

1. Double-click the installer.
2. The installer is not code-signed, so **Microsoft Defender SmartScreen** may say
   *"Windows protected your PC"*. Click **More info → Run anyway**. (Signing needs a paid
   certificate; the full source code is in this repository.)
3. Choose whether you want a desktop shortcut and click **Install**.

The app is installed for the current user in `%LOCALAPPDATA%\Programs\File Converter`, with a
Start menu shortcut, an entry in **Settings → Apps → Installed apps** and a **Convert** item in the
Explorer right-click menu (on Windows 11 under *Show more options*).

### Silent install (IT / scripts)

```powershell
.\FileConverter-Setup-1.4.0-arm64.exe --tiho --pokreni
```

| Argument | Meaning |
|---|---|
| `--tiho` | no window; exit code 0 = success, 1 = error |
| `--putanja <folder>` | install somewhere else |
| `--bez-desktop-precice` | no desktop shortcut |
| `--pokreni` | start the app after installing |
| `--dnevnik <file>` | append `OK <version> <folder>` or the error to a log file |

## 5. First start

- **Sign in once with your name and e-mail address** (an internet connection is needed for this step). The
  address is kept in the author's user list only to know who uses the app — see the
  [privacy notice](PRIVACY.md). You can delete it any time in **Settings → Account → Delete my data**.
- The interface is in **English**. Serbian, Spanish and German are in **Settings → Language**.
- Drag files into the window (or use the right-click menu in Explorer), pick the target format and
  click **Convert**.
- Scanned PDFs are recognized automatically (OCR). The first scanned page takes a little longer
  while the models load; a dense page takes roughly 10–30 seconds on a laptop CPU.

## 6. Updating

Run the newer installer — your settings, history and watched folders are kept. The app can also
check for updates itself (Settings → Update). Installations of the older Serbian-named version
(*Konverter fajlova*) are upgraded in place: the shortcuts get the new name and "start with
Windows" keeps working.

## 7. Uninstalling

**Settings → Apps → Installed apps → File Converter → Uninstall** (or run `Deinstaliraj.exe` in the
install folder). Your settings in `%APPDATA%\Konverter` are kept unless you tick the option to
delete them.

## 8. Troubleshooting

| Problem | What to do |
|---|---|
| "Word/Excel/PowerPoint is not installed" | Install Microsoft Office desktop apps; PDF → Excel/PowerPoint and the PDF tools work without them. |
| A conversion failed | Click the failed row for details. The log is in `%APPDATA%\Konverter\logs\konverter.log` — attach it to a [GitHub issue](https://github.com/MilosKnezevic2/file-converter/issues). |
| Scans are slow | Plug in the laptop: on battery Windows slows the CPU down a lot. |
| The right-click menu item is missing on Windows 11 | It is under **Show more options** (classic menu). The new Windows 11 menu needs a signed package or Developer Mode. |

## Building from source

See [README.md](README.md#running-from-source).

---

## Uputstvo za instalaciju (srpski)

1. **Uslovi:** Windows 11 64-bit (ARM64 ili x64), Microsoft Office (Word, Excel, PowerPoint) za
   konverzije u Office fajlove i iz njih, oko 1,5 GB prostora; administratorska prava nisu potrebna.
2. **Koji instaler:** Podešavanja → Sistem → Osnovni podaci (About) → *Tip sistema*.
   ARM procesor (Snapdragon) → `…-arm64.exe`; x64 (Intel, AMD) → `…-x64.exe`.
3. **Preuzimanje:** [poslednje izdanje](https://github.com/MilosKnezevic2/file-converter/releases/latest)
   na GitHub-u (oko 560–590 MB).
4. **Instalacija:** dvoklik na instaler. Ako se pojavi *„Windows je zaštitio vaš računar“*
   (SmartScreen), klikni **Više informacija → Ipak pokreni** — instaler nije potpisan sertifikatom.
   Aplikacija se instalira za trenutnog korisnika u `%LOCALAPPDATA%\Programs\File Converter`.
5. **Prijava:** pri prvom pokretanju upiši svoje ime i e-mail (potreban je internet). Čuva se samo u
   autorovoj listi korisnika ([obaveštenje o privatnosti](PRIVACY.md)); briše se u
   **Settings → Account → Delete my data**.
6. **Jezik:** interfejs je na engleskom; srpski, španski i nemački se biraju u **Settings → Language**.
7. **Nadogradnja:** pokreni noviji instaler; podešavanja i istorija ostaju. Stara verzija pod imenom
   „Konverter fajlova“ se sama nadograđuje (prečice dobijaju novo ime).
8. **Deinstalacija:** Podešavanja → Aplikacije → Instalirane aplikacije → File Converter →
   Deinstaliraj.
9. **Problemi:** dnevnik je u `%APPDATA%\Konverter\logs\konverter.log`.
