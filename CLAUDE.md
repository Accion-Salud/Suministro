# Suministro de Artículos — Hoja de Administración de Medicamentos

Project memory: scope, decisions, stack, domain facts. Keep it current when a decision changes.

## Purpose
Batch-generate the "Suministro de Articulos / HOJA DE ADMINISTRACION DE MEDICAMENTOS" PDF (one per patient)
for ACCION SALUD PARA TODOS IPS (Nit 900966241-9), from the monthly patient Excel list (e.g. "EGRESOS ... PARA RIPS").
Users: 2 workers, fully local, each on their own PC. One branch per run; the worker splits the list into groups, each group sharing one medicine template.

## Stack (decided)
- Python 3 + stdlib `sqlite3` + `tkinter`/`ttk` (desktop window, no web UI — user decision 2026-12-09),
  `openpyxl` (read Excel), `reportlab` (draw PDF). `requirements.txt`.
- `suministro.py` = core (DB schema + seeds, Excel reading, rules, PDF, `generar_paciente`, `guardar_plantilla`).
  `python suministro.py` runs the self-test.
- `app.py` = the window. Start: `.venv/bin/python app.py` (system `python3` lacks the libraries → ModuleNotFoundError). DB `suministro.db` is created and seeded on first run.
- Local venv: `.venv/` (`python3 -m venv .venv && .venv/bin/pip install -r requirements.txt`).
  Tk: python.org installers (Windows/Mac) include it; Homebrew Python needs `brew install python-tk@3.15`.
- `pymupdf` was only used to study the sample PDFs and pull the images out. The app doesn't need it.

## Workflow (app.py, 3 tabs)
- **Generar**: choose Excel (file dialog opens in `entrada/`), Sede (fills Convenio), Mes AAAA-MM, No. Ingreso (100),
  Hora (08:00:00) → "Cargar pacientes". All patients with days in the month start checked ☑; click a row to uncheck
  the ones on a different medicine record. Pick a Plantilla → "Generar marcados" (confirms; warns before overwriting).
  Generated rows show "generado: <plantilla>"; the remaining pending ones get re-checked for the next round with
  another template. No. Ingreso field advances, so numbering continues across rounds.
  No. Ingreso per patient (user, 2026-12-09): click the row's "No. Ingreso" cell to type it (not in the Excel).
  Empty = automatic from the counter; manual numbers don't consume the counter. Table `paciente` keeps the last number
  used per documento and fills it in again next time the Excel is loaded (user: few patients, "just to keep track").
  Assumes the number stays the same month to month — edit the cell if not.
  Fecha Ingreso = the patient's Excel FECHA INGRESO (today if empty). Patients with no days in the month show "sin días".
- Period (user, 2026-12-09): "Del día __ al __" next to Mes (default 1 → empty = end of month). Rows only for those days
  (still cut by FECHA INGRESO/EGRESO). The period is fixed at "Cargar pacientes"; changing the fields afterwards needs a reload.
- PDFs → `salida/<SEDE>/<AAAA-MM>/<documento>.pdf` for the full month, `<documento>_DD-DD.pdf` for a partial period
  (so two periods of one month don't overwrite each other). Historial "Mes" shows e.g. `2026-11 01-15`. Every PDF is logged in table `generacion`.
- **Plantillas**: list + contents of saved templates; form to build a new one (article from catalog,
  cant, dosis, medida, vía, hora, observation texts — left empty they are auto-filled). "Artículo nuevo…" opens one
  modal form (código, nombre, dosis, medida, vía; Enter saves, Esc cancels) that adds to the catalog and selects it.
- **Historial**: last 300 generations (latest per PDF); double-click opens the PDF.

## UI look (user, 2026-12-09)
- Institutional colors (colores-institucionales.jpeg): teal #3bbfc1, gray #606060, black #2e2e2e.
  Structure from `../merged/DESIGN.md` (white canvas, one accent only on the primary action, hairlines #ddd).
- All in `tema()` at the top of app.py (ttk 'clam' theme: the only one that takes custom colors on Mac and Windows).
  Teal only on the selected tab and primary buttons (Generar marcados, Guardar plantilla, Guardar artículo); dark text
  on teal (white on #3bbfc1 fails contrast). Header band + window icon = `assets/apple-touch-icon.png`.
- Tk limits: no rounded corners; selected tab sits slightly lower. Only checked on Mac.

## Data model (SQLite)
- `sede`: branch header (address 2 lines, tel, email, logo file, responsible nurse, signature file, default convenio). Seeded: MONTERIA, SAHAGUN, LORICA.
- `articulo`: medicine catalog (codigo PK, nombre, dosis, medida, via). Seeded from the sample PDFs; new codes get added while creating a template.
- `plantilla` + `plantilla_linea`: reusable medicine record = lines of (articulo, cant, dosis, medida, via, hora, obs weekday, obs at home).
- `paciente`: last No. Ingreso per documento (saved on each generation, prefilled on load).
- `generacion`: history of each generated PDF (lote timestamp, excel, sede, mes, documento, nombre, plantilla, no_ingreso, filas, pdf).
- No UI for editing sedes or articles: edit with any SQLite browser.
- 2026-12-09: test data wiped at the user's request (generacion, plantilla + lineas, salida PDFs). Sedes, articles kept.

## Rules / decisions (from the user, 2026-12-09)
- Rows: every day of the chosen month, limited by the patient's Excel FECHA INGRESO / FECHA EGRESO. A patient with no days in the month is skipped and reported.
- Every day is included (user tried skipping Sundays/holidays like most samples, then reverted to this).
  On Sat/Sun and Colombian holidays the line's `obs_casa` text is used ("PACIENTE SE ADMINISTRA DESDE SU CASA ...").
- Why samples have fewer rows (analysis 2026-12-09): fewer medicines per template, Sundays/holidays left out,
  single missed days (absences), partial months. Missed days are not handled (no per-day unchecking built).
  Holidays are computed (Easter + Ley Emiliani), not stored. Self-test checks the 2026 list.
- Row order: by article name, then hour, then date (same as the samples). Time = the template's fixed hour (no random times).
- Header: typed per batch with defaults, except Fecha Ingreso which comes from the Excel (user, 2026-12-09). No. Ingreso increments per patient (my choice; user said "default 100").
- FIRMA: the branch nurse's signature image is always stamped on every row (user decision). RESPONSABLE = branch nurse.
- Excel highlight colours are ignored (user, 2026-12-09): the worker chooses each template's patients from the checklist.
- Regimen = Excel REGIMEN, title case. Name = 1 NOMBRE + 2 NOMBRE + 1 APELLIDO + 2 APELLIDO. Excel columns are found by header name.

## Format facts (from docs/format samples)
- Letter landscape, created by MS Reporting Services. Header block only on page 1; table continues on next pages. Column widths in `ANCHOS` match the sample.
- Branch differences: logo (CREAS for Montería/Lorica, Acción Salud for Sahagún), address, email, nurse + signature, convenio.
- Sahagún samples (analysis 2026-12-09): the HORA column is unreliable. Evening doses show 08:00 (or 12-hour 07:00/06:00/02:00
  without PM) while the observation text says the real time ("HORA: 8:00 PM", "EN CASA 8PM"). When reading a sample to build a
  template, trust the observation's time. Lorica samples didn't show this. The app writes the same time in both, so its output is consistent.
- Article codes seen in samples but not in the seed catalog: 3381 / 2624 LEVETIRACETAM 1000 / 500 MG, 630000768 QUETIAPINA 200MG
  TAB (TIQUEPIN), 545 LAMOTRIGINA TABLETA DISPERSABLE 50 MG (workers add them with "Artículo nuevo…").
- Assets in `assets/` were extracted from the sample PDFs (signatures downscaled).
- docs/format/medicamentos = Sahagún sample outputs, docs/format/HOJA DE ADMINISTRACION DE MEDICAMENTOS = Lorica, InfSuministroArticulos.pdf = Montería.

## Git (user rule, 2026-12-09)
- **The user pushes. Claude never pushes** (no `git push`, ever). Claude asks before committing.
- Repo: `Accion-Salud/Suministro` on GitHub — a separate GitHub *user* account, not an org. It was **public** on 2026-12-09.
- SSH: key `~/.ssh/id_ed25519_accionsalud`, host alias `github-accionsalud` in `~/.ssh/config`
  → remote `git@github-accionsalud:Accion-Salud/Suministro.git`. (`github.com` = personal Nikolas-debug key, `github-usf` = Unidad San Felipe.)
- `.gitignore` keeps out patient data (entrada/, salida/, docs/, *.db, *.xlsx, *.pdf), venv/build output, and the nurses'
  real signatures `assets/*_firma.png` (because the repo is public). The Windows build PC gets the signatures by USB;
  drop that ignore line only if the repo becomes private.

## Privacy
- `entrada/`, `salida/`, `suministro.db` and `docs/` hold patient data (names, documents, medication = health data).
  Never commit or upload them. Never put real patient data in examples or tests.

## Open / not done
- Article names "CLONAZEPAM COQUAN" and "TRAZODONA ... BUSSIÉ" were decoded from broken font text in the samples. Check against the real catalog.
- Not done: a launcher (double-click icon / .bat) for the workers, or packaging with PyInstaller.
- Template editing/deleting: not built (make a new template; old ones stay for history).

## Visual check (done 2026-12-09)
- Screenshots of all 3 tabs taken on a scratch copy (Sahagún Excel, 2026-11). Fixed: patient table was invisible
  (Treeview hidden behind its later-created container frame), cut-off "Carpeta de salida" button, cut-off hint in Plantillas.
- Screenshot recipe: `screencapture -x -R<x>,<y>,<w>,<h> gui.png` with coords from `winfo_rootx/rooty/width/height` after `update()`.
- Not checked visually: Plantillas/Historial with real data (scratch DB had none), Windows rendering.
- Delete the screenshots afterwards (they show patient names). Don't test the modal form with the root window
  withdrawn: `wait_visibility()` hangs.

## Build status (2026-12-09): steps 0–3 DONE on the build PC
- Build PC = Windows 11, 64-bit, Python 3.14.0 (`py`; there's no `python` on PATH), Tk 8.6. Repo at `C:\Users\NRMac\Desktop\Suministro`.
  Signatures present. `.venv` created, self-test OK, `dist\Suministro.exe` built (~22 MB, 64-bit → workers need 64-bit Windows 10+).
- Smoke test from a scratch folder: exe starts, creates `suministro.db` (3 sedes, 23 articles) + `entrada\` + `salida\` next to itself,
  Segoe UI rendering OK (nothing cut off), icon shows. NOT tested yet: generating a PDF from the exe (signatures bundled?).
- Decision (user): each worker keeps their own DB (same structure, created by the exe on first start). Don't copy a DB.
- Next session (user): send `dist\Suministro.exe` to the 2 workers' PCs over the local network, then steps 4–6 below.
  Rebuild first if the code changed: step 3 command (+ `--noconfirm`).

## Install plan: the 2 workers' PCs — Windows, as a .exe (user)
Plan (user): the build PC is the user's OLD Windows PC; the code gets there through the GitHub repo
(public → "Download ZIP" works without logging in). Build `Suministro.exe` there with PyInstaller (it can't be built
from the Mac), then copy the .exe to the 2 workers' PCs.
0. First check on the old PC: Windows version + 32/64-bit (Settings → System → About, or `winver`).
   Python 3.13+ needs Windows 10+; Windows 8.1 → Python 3.12 max; Windows 7 → Python 3.8 max. 32-bit Windows → 32-bit
   Python → 32-bit .exe (runs on 64-bit PCs too; a 64-bit .exe does NOT run on 32-bit). An .exe built with an old Python
   runs on newer Windows, not the other way round, so check the workers' Windows versions too.
   Code syntax is checked OK down to Python 3.8 (2026-12-09); pip picks library versions that fit the Python.
Workers don't need Python. `suministro.py` already handles the frozen case: when `sys.frozen`, BASE = folder of the .exe
(DB, entrada/, salida/ live next to it) and ASSETS = `sys._MEIPASS/assets` (bundled). Not tested as an .exe yet.
1. Build PC: Python from python.org (tick "Add python.exe to PATH"). Get the code from the repo (clone or download ZIP)
   into e.g. `C:\build\`, then copy the 3 signatures `assets\*_firma.png` by USB (they are not in git).
   Never copy `docs/`, `salida/`, `entrada/` (patient data).
2. `py -m venv .venv` → `.venv\Scripts\pip install -r requirements.txt pyinstaller pillow` → `.venv\Scripts\python suministro.py` (self-test).
3. `.venv\Scripts\pyinstaller --onefile --windowed --name Suministro --icon assets\apple-touch-icon.png --add-data "assets;assets" app.py`
   (pillow converts the PNG icon to .ico; `--windowed` = no console). Result: `dist\Suministro.exe`.
4. On each PC: a folder like `C:\Suministro\` (or Documents — a folder the user can write to, NOT Program Files) with
   `Suministro.exe`; desktop shortcut to it. First start creates `suministro.db`, `entrada\`, `salida\` there.
   Don't copy a DB (user: each PC starts its own).
5. Check: window looks right with Windows fonts (Segoe UI: cut-off buttons/columns?), icon shows, one test PDF
   generates and opens (Historial double-click), then delete the test PDF and run a wipe of generacion/paciente.
6. Watch for: Windows Defender / SmartScreen may flag an unsigned PyInstaller .exe ("More info → Run anyway");
   onefile start takes a few seconds (it unpacks each time). If either is a problem: `--onedir` instead (folder + exe).
7. Each PC has its own DB: templates, new articles and No. Ingreso tracking are NOT shared between the 2 workers.
   User confirmed this is OK (2026-12-09).
8. Updates: rebuild the .exe and replace it; the DB and folders next to it stay.
