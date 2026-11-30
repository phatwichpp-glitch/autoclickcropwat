# CropWat Auto-runner

Automates running [CropWat 8.0](https://www.fao.org/land-water/databases-and-software/cropwat/en/)
(a Windows desktop application) through many years × many candidate planting
dates, and merges the results into a single Excel workbook — replacing what
would otherwise be thousands of manual clicks.

See `cropwat_autorunner_spec.md` for the full design spec and background.
For non-developer end users, see [`docs/user-guide.md`](docs/user-guide.md)
(Thai) for a download-to-first-run walkthrough — this README is dev-focused.

## Why this has to run locally

CropWat is a desktop application. The backend controls it directly via
Windows UI Automation (`pywinauto`) — clicking menus, typing into fields,
reading dialogs. This only works when the backend runs **on the same
Windows machine where CropWat is open**. There is no way to host this as a
remote/cloud service; every user runs their own local copy against their own
CropWat installation and their own data.

## How it works

1. **Automation engine** (`backend/automation/`) drives CropWat: opens the
   climate/rain files for a year, sets a candidate planting date, runs
   `Crop Water Requirements` → `Irrigation Scheduling`, and prints the result
   to a `.txt` file. One year can involve dozens of candidate planting dates
   (each a separate "what if I planted on this day" run).
2. **File engine** (`backend/file_engine/`) scans the input data folder
   (handles the real-world messy folder structure — decade-range
   sub-folders, inconsistent nesting — by parsing year/month straight out of
   filenames), resolves the correct climate/rain file per the shift-year
   rule, parses the `.txt` output, and builds/rebuilds `Result.xlsx` (sheets "Result", "สรุป" = per-planting-date
   stats across years, "หมายเหตุ" = metadata + per-year missing dates/errors)
   from whatever `.txt` files exist.
3. **Dashboard** (`frontend/`) — a local web UI for configuring the input/
   output folders, picking which planting dates to test via a calendar, and
   watching progress in real time over WebSocket.

These two phases are decoupled on purpose: Phase 1 (run CropWat → produce
`.txt` files) and Phase 2 (`.txt` → Excel) can be re-run independently, so a
partial or failed Phase 1 run never blocks rebuilding the Excel from
whatever data already exists.

## Project structure

```
backend/
  app.py                    FastAPI: REST API + WebSocket + serves frontend
  runner.py                 Background-thread orchestrator (year × candidate loop; hidden-desktop mode can run N CropWat windows in parallel, one year per window)
  state.py                  In-memory run state + pub/sub for WebSocket
  config.py                 Settings model (single input/output folder, planting calendar)
  app_paths.py              Installed vs single-file build: where settings/logs live (installed = %LOCALAPPDATA%\CropWatAutoRunner)
  updater.py                Update check + self-update (installer from v1.5.0; single-file copies move to the installer)
  build.bat                 Builds dist\CropWatAutoRunner-Setup.exe (Inno Setup 6) + the single-file dist\CropWatAutoRunner.exe
  cropwat_controls.py       All CropWat control identifiers (see note below)
  cropwat_options.py        Read/write CropWat Settings → Options (%ProgramData%\CROPWAT\Cropwat.ini); option codes verified against CropWat 8.0
  automation/
    cropwat_engine.py       pywinauto steps: open files, set date, calculate, print, screenshot
  file_engine/
    discovery.py            Input discovery: any folder layout, reads CropWat file headers + file/folder names
    paths.py                Shift-year file resolution (StationIndex)
    txt_parser.py           Parses CropWat's printed .txt output
    excel_writer.py         Builds Result / สรุป / หมายเหตุ sheets from parsed .txt files
  tests/                     Unit tests for the pure-logic pieces (no CropWat needed)
installer/
  CropWatAutoRunner.iss     Inno Setup script (per-user install, no admin; Thai wizard)
frontend/
  index.html / app.js / style.css   Dashboard + Setup UI
inspect_cropwat.py / inspect_menu.py   Scripts used to reverse-engineer CropWat's UI structure
```

## Running it (dev)

```bash
cd backend
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\uvicorn app:app --host 127.0.0.1 --port 8000
```

Open `http://127.0.0.1:8000`. Before starting a run:
1. **Open CropWat 8.0** (just the program — no need to open any files in it;
   the engine opens crop/soil/climate/rain files itself, creating a blank
   module form via `File → New` first when a module window doesn't exist yet,
   then loading the real file over it and answering CropWat's
   "Save changes?" prompt with No automatically)
2. In the **ตั้งค่า** (Setup) tab, point "โฟลเดอร์ข้อมูลต้นทาง" at the folder
   containing your climate/rain/crop/soil files, and scan. Since v1.4.0 any
   folder layout works (`file_engine/discovery.py` walks every subfolder):
   - climate = `.PED`, rain = `.CRD`, crop = `.CRO`, soil = `.SOI`
   - station and year are read from the CropWat file header, the file name, or
     the folder names; the **month** must be in the file or folder name
     (`Apr`, `April`, `เม.ย.`, `1981-04`, ... — e.g. `425201clim_1981apr.PED` or
     `01_Rain381017Jan/01/Rain_381017_1981.CRD`)
   - files that cannot be identified are never guessed: the scan lists them
     with a reason; multiple stations / crop files must be chosen in Setup
3. In the **Dashboard** tab, adjust the planting-date calendar and year range,
   then start the run — or just press **Ctrl+Alt+F9** (start) /
   **Ctrl+Alt+F10** (stop) from anywhere once configured; a small always-on-top
   overlay shows live progress with ▶ / ⏹ / ⚙ buttons even while CropWat
   covers the screen

**Don't use `--reload`** — the automation runs in a background thread tied to
the process; a reload orphans it.

## Building a release

```bash
cd backend
build.bat
```

Needs Inno Setup 6 (`winget install JRSoftware.InnoSetup`). Attach **both** files to the GitHub
Release: `dist\CropWatAutoRunner-Setup.exe` (the main download; installed copies update through it)
and `dist\CropWatAutoRunner.exe` (v1.4.x updaters look for this name — single-file copies then
offer to switch to the installed version and take their settings with them).

## Running tests

```bash
cd backend
.venv\Scripts\pip install -r requirements-dev.txt
.venv\Scripts\python -m pytest tests/ -v
```

These cover the pure-logic pieces that don't need a live CropWat instance:
shift-year file resolution (`file_engine/paths.py`), `.txt` output parsing
(`file_engine/txt_parser.py`), the Excel workbook layout
(`file_engine/excel_writer.py`), error-screenshot composition, and the ETA
estimation math (`state.py`). They
do **not** cover the pywinauto automation steps themselves (`automation/`) —
those can only be verified against a real running CropWat 8.0 installation,
by hand.

## Known unverified pieces

- `cropwat_controls.py` was built by inspecting one real CropWat 8.0
  installation. It should work identically for anyone running the same
  installation/build, but hasn't been tested against other versions.
- The `ERROR_DIALOG` message text can't be read from a dedicated control
  (CropWat draws it directly on the dialog) — errors are detected and
  dismissed, but the specific message text isn't always captured — since
  v0.11.0 a screenshot of the dialog is saved to `output/_error_dialogs/`
  instead, and since v0.12.0 it is listed in the "หมายเหตุ" sheet.
- `_reveal_stuck_windows()` (v0.5.25, in `start_background_watcher()`) is a
  safety net for background-mode's window-hiding watcher: if a dialog that
  automation doesn't recognize gets hidden off-screen and never dismissed
  within 8s, it's brought back on-screen so the user can handle it manually.
  Reasoned from the reported symptom (CropWat becoming completely unresponsive
  during a background run, requiring Task Manager to close) but not yet
  reproduced/confirmed live — the `POST /api/run/force-close-cropwat`
  endpoint (the "CropWat ค้าง? ปิดฉุกเฉิน" button) is the reliable fallback
  regardless of whether this specific mechanism catches the case.
