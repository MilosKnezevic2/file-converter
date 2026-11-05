# 13 — Tamni režim i prečice na tastaturi

Novi moduli: `konverter/theme.py`, `konverter/shortcuts.py`. Test: `py -I -X utf8 konverter\tests\test_tema.py`
(`$env:KF_KEEP='1'` ostavlja snimke prozora u `%TEMP%\kf_tema`). Nema novih zavisnosti, nema CLI argumenata.

## theme.py — šta nudi

| | |
|---|---|
| `LIGHT`, `DARK`, `PALETTES` | Palete. `LIGHT` = postojeća `ui_common.C` (11 ključeva, iste vrednosti) + ključevi za boje koje su do sada bile upisane u kod (vidi tabelu ispod). |
| `apply_theme(root, 'sistem'\|'svetla'\|'tamna') -> 'svetla'\|'tamna'` | Menja `ui_common.C` **na mestu**, ttk stilove, podrazumevane boje novih tk widget-a (`option_add`), prebojava sve postojeće widget-e root-a i svih Toplevel-a, tamna/svetla naslovna traka (DWM atribut 20, na starom Win10 19), poziva slušaoce. Za `'sistem'` na svakih 2,5 s čita registar i sam prebacuje kad se Windows tema promeni. |
| `add_listener(fn)` / `remove_listener(fn)` | `fn(efektivna_tema)` posle svake promene — za Canvas-e koje crtaju same. |
| `load_mode()` / `save_mode(mode)` | Ključ podešavanja **`tema_rezim`** (`sistem` je podrazumevano). `save_mode` čita ceo JSON i dopisuje samo svoj ključ. |
| `theme_chooser(master, on_change=None)` | Gotov `Segmented` „Kao sistem / Svetla / Tamna“ za prozor podešavanja: odmah primenjuje i pamti. |
| `refresh_window(win)` | Prebojava jedan prozor + naslovna traka. Ne mora se zvati ručno: svaki `Toplevel` se automatski osveži na `<Map>` (bind_class). |
| `current_system_theme()`, `current_mode()`, `effective_theme()`, `is_dark()` | |
| `check_contrast(palette)`, `contrast_ratio(a, b)` | WCAG provera; tamna paleta: svi parovi ≥ 4,5:1 (najslabiji 4,94). |
| `configure_styles(style)` | Boje za `K.*` i `Pv.*` stilove (Treeview, Heading, Scrollbar, Progressbar) i osnovne clam stilove. |

Kako prebojavanje radi: svaka boja widget-a (bg, fg, activebackground, highlightbackground, selectcolor, insertbackground…)
koja je jednaka nekoj boji iz LIGHT ili DARK zamenjuje se bojom **istog ključa** iz nove palete. Zato rade i
upisane svetle boje u drugim modulima (`#F0F2F7`, `#E3E7F0`, `#B8C2D8`, `#E8EBF1`…), Treeview tagovi (svi, ne samo
done/error), Canvas stavke (osim čisto bele/crne — strane PDF-a i ikone ostaju) i widget-i bez zadate boje
(`SystemButtonFace`, `SystemWindow`… u tamnoj temi). Widget sa metodom `on_theme_change()` dobija i taj poziv.

Novi ključevi u `C` (posle `apply_theme` postoje u obe teme):
`on_accent` (tekst na accent podlozi; u tamnoj je taman jer je accent svetao), `heading`, `heading_active`, `trough`,
`dash`, `disabled_bg`, `disabled_fg`, `disabled_on`, `canvas`, `shadow`, `outline`, `control`, `head_soft`, `tile`.

**FlatButton i Segmented**: u `ui_common` imaju upisano `#FFFFFF`/`#C9CFDB`/`#A8AFBD`. `theme.install_widget_patches()`
(poziva je `apply_theme`) zamenjuje njihove `_paint` metode verzijama koje čitaju ključeve palete; u svetloj temi
crtaju piksel-isto kao pre. Čistije rešenje (opciono) je da se to prebaci u `ui_common.py` — vidi kraj beleške.

## app.pyw

1. Uvoz (pored ostalih):

```python
import shortcuts  # noqa: E402
import theme  # noqa: E402
```

2. `main()` — odmah posle `app = App(root)`:

```python
    theme.apply_theme(root, theme.load_mode())
    theme.add_listener(lambda eff: app._draw_drop(False))
    shortcuts.bind_shortcuts(root, app.shortcut_actions())
```

3. `_draw_drop` — jedina boja koju listener ne bi popravio (crta se iznova sa upisanom svetlom):

```python
        self._round_rect(cnv, b, b, w - b, h - b, px(14), fill=fill,
                         outline=C["accent"] if active else C.get("dash", "#B8C2D8"), dash=(6, 4), width=b)
```

   (Ostale upisane boje u `_build` — `#F0F2F7`, `#E6E9F1`, `#E3E7F0` — `apply_theme` ionako pregazi preko
   `configure_styles`; poželjno ih je zameniti sa `C.get("heading", "#F0F2F7")`, `C.get("heading_active", "#E6E9F1")`,
   `C.get("trough", "#E3E7F0")`, ali nije neophodno.)

4. `_save` mora da **dopisuje**, a ne da prepisuje ceo JSON (inače briše `tema_rezim` i ključeve drugih funkcija):

```python
    def _save(self):
        s = load_settings()
        s.update({"pdf_target": self.pdf_target, "ppt_mode": self.ppt_mode,
                  "out_mode": self.out_mode.get(), "out_dir": self.out_dir})
        save_settings(s)
```

5. Akcije za prečice — nova metoda u `App` (akcije čiji prozori još ne postoje samo izostavi; F1 radi sam;
   `_pick_folder` koristi `t`, pa ako app.pyw još nema `from i18n import t`, dodati ga):

```python
    def shortcut_actions(self) -> dict:
        def target(key):
            return lambda: None if self._busy() else self.segment.select(key)

        acts = {
            "add_files": self._pick_files,
            "add_folder": self._pick_folder,
            "convert": lambda: None if self._busy() else self._start_or_cancel(),
            "cancel": lambda: self._start_or_cancel() if self._busy() else None,
            "remove": self._remove_selected,
            "select_all": lambda: self.tree.selection_set(self.tree.get_children()),
            "target_word": target(cv.WORD),
            "target_ppt": target(cv.PPT),
            "target_excel": target(cv.EXCEL),
        }
        if hasattr(cv, "IMAGES"):                 # posle integracije #08 (Slike)
            acts["target_images"] = target(cv.IMAGES)
        for name, meth in (("preview", "_preview_selected"), ("history", "_open_history"),
                           ("tools", "_open_tools"), ("settings", "_open_settings")):
            if hasattr(self, meth):               # imena metoda prilagodi onome što su druge funkcije dodale
                acts[name] = getattr(self, meth)
        return acts

    def _pick_folder(self):
        if self._busy():
            return
        d = filedialog.askdirectory(title=t("Izaberi fasciklu sa fajlovima"))
        if d:
            self._add_paths([d])
```

6. Ukloniti `self.tree.bind("<Delete>", lambda e: self._remove_selected())` — Delete sada ide kroz prečice
   (da ostane, ne bi bilo štete: drugi poziv nema šta da ukloni).

7. Prozor podešavanja (funkcija koja ga pravi): red „Tema:“ sa `theme.theme_chooser(frame)`.

## Prečice (shortcuts.py)

`bind_shortcuts(root, actions) -> funcid` vezuje jedan `<KeyPress>` na root (važe samo u glavnom prozoru, ne u
Toplevel-ima; tuđe `<KeyPress>` veze ostaju). `unbind_shortcuts(root, funcid)`. `show_shortcuts(parent, available)`
otvara prozor sa spiskom (F1; jedan primerak, Esc/F1 zatvara). `SHORTCUTS` je tabela (akcija, prikaz, tekst, grupa).

| Prečica | Akcija |
|---|---|
| Ctrl+O / Ctrl+Shift+O | `add_files` / `add_folder` |
| Ctrl+Enter / Esc | `convert` / `cancel` |
| Delete / Ctrl+A / Razmak | `remove` / `select_all` / `preview` |
| Ctrl+1/2/3/4 (i numerička tastatura) | `target_word` / `target_ppt` / `target_excel` / `target_images` |
| Ctrl+H / Ctrl+T / Ctrl+, | `history` / `tools` / `settings` |
| F1 | `help` (podrazumevano: `show_shortcuts`) |

- Prepoznaju se po keysym-u **ili** po Windows kodu tastera, pa rade sa Caps Lock-om i na ćiriličnom rasporedu.
- AltGr (Ctrl+Alt) se ignoriše — na nekim rasporedima tako se kucaju znakovi.
- Kad je fokus u `Entry/Text/Spinbox/TEntry/TCombobox/TSpinbox`, radi samo F1 (Ctrl+A, Delete, razmak, Esc, Ctrl+H
  — koji u Tk polju briše unazad — ostaju polju). Polje za opseg strana (#page_range_ui) i dalje dobija svoj Esc.

## Ostali moduli (opciono, ne kvari ništa ako se ne uradi)

- `tools_window._styles()` i `preview.py` postavljaju `K.*`/`Pv.*` stilove upisanim svetlim bojama pri otvaranju;
  `theme` ih odmah posle mapiranja prozora vraća na boje teme (`<Map>`), ali je čistije zameniti `#F0F2F7` →
  `C.get("heading", "#F0F2F7")`, `#E6E9F1` → `C.get("heading_active", …)`, `#E3E7F0` → `C.get("trough", …)`,
  `#B8C2D8` → `C.get("dash", …)`, `CANVAS_BG = "#E8EBF1"` → čitati `C.get("canvas", "#E8EBF1")` pri crtanju.
- Canvas-i koji se iznova iscrtavaju upisanim bojama treba da se prijave: `theme.add_listener(lambda e: self._redraw())`
  (i `theme.remove_listener` pri zatvaranju prozora) ili da imaju metodu `on_theme_change()`.

## ui_common.py (opciono, umesto zakrpe)

Ako se `_paint` prebaci u ui_common, `theme` to prepozna po `THEMED = True` i ne dira klase:

```python
class FlatButton(tk.Label):
    THEMED = True
    ...
    def _paint(self, hover):
        if not self.enabled:
            self.configure(bg=C.get("disabled_bg", "#C9CFDB") if self.primary else C["card"],
                           fg=C.get("disabled_on", "#FFFFFF") if self.primary else C.get("disabled_fg", "#A8AFBD"),
                           highlightthickness=0 if self.primary else 1, highlightbackground=C["border"])
        elif self.primary:
            self.configure(bg=C["accent_hover"] if hover else C["accent"], fg=C.get("on_accent", "#FFFFFF"),
                           highlightthickness=0)
        else:
            self.configure(bg=C["accent_soft"] if hover else C["card"], fg=C["text"],
                           highlightthickness=1, highlightbackground=C["border"])


class Segmented(tk.Frame):
    THEMED = True
    ...
    def _paint(self):
        self.configure(bg=C["border"])
        for key, lbl in self.labels.items():
            on = key == self.value
            lbl.configure(bg=C["accent"] if on else C["card"], fg=C.get("on_accent", "#FFFFFF") if on else C["text"],
                          font=(FONT, 10, "bold" if on else "normal"))
```

Kontrast postojeće svetle palete (nije menjana): ispod 4,5:1 su `muted` na `bg` (4,40), `heading` (4,25) i
`accent_soft` (4,17), i `ok` na `bg` (3,86), `card` (4,17), `accent_soft` (3,66). Predlog ako se želi WCAG AA:
`muted` → `#646C7E`, `ok` → `#187A43` (u `ui_common.C` **i** `theme.LIGHT`; test proverava da su iste).

## Build

PyInstaller sam nalazi `theme` i `shortcuts` (običan uvoz). `winreg`, `ctypes` su iz standardne biblioteke.

## Provera u gotovoj aplikaciji

1. Windows Podešavanja → Personalizacija → Boje → „Režim aplikacija: Tamno“: otvorena aplikacija (tema „sistem“)
   za ~3 s prelazi u tamno, uključujući naslovnu traku; vrati na Svetlo → vraća se.
2. U podešavanjima izaberi „Tamna“, zatvori i otvori aplikaciju → ostaje tamna (`tema_rezim` u
   `%APPDATA%\Konverter\podesavanja.json`).
3. Otvori PDF alate / pregled / istoriju u tamnoj temi → tamni, sa tamnom naslovnom trakom.
4. F1 → prozor sa spiskom prečica; Ctrl+O, Ctrl+Shift+O, Ctrl+1…4 (menja izbor cilja), Ctrl+A pa Delete,
   Ctrl+Enter (počinje), Esc (otkazuje). Klikni u polje za opseg strana i kucaj razmak/Ctrl+A/Delete — idu u polje.

## Ograničenja

- Sistemski dijalozi (`messagebox`, `filedialog`) i meniji na Windows-u su izvorni i prate Windows temu, ne izbor u aplikaciji.
- `tk.Entry`/`tk.Radiobutton` u tamnoj temi zadržavaju Tk-ov 3D okvir (svetlija ivica); izgleda prihvatljivo.
- Praćenje sistemske teme je proverom na 2,5 s (Tk ne prima `WM_SETTINGCHANGE`).
