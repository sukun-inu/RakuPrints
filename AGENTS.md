# AGENTS.md

This file provides guidance to WARP (warp.dev) when working with code in this repository.

## Project Overview

**らーく印刷 (RakuPrints)** is a Windows desktop application for batch printing multiple document formats (PDF, Excel, Word, PowerPoint). Built with Python and PySide6 (Qt), it uses pywin32/COM automation for Office documents and PyMuPDF for PDFs.

## Build & Run Commands

```powershell
# Create and activate virtual environment
python -m venv .venv
.venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt

# Run the application
python -m app.main

# Build executable with PyInstaller
python -m PyInstaller RakuPrint.spec --noconfirm

# Build with installer (requires Inno Setup 7)
.\scripts\build.ps1
```

The built executable outputs to `dist/RakuPrint/`.

## Checks

```powershell
pip install -r requirements.txt -r tools/requirements.txt

python -m unittest discover -s tests -t .   # every test (no window, no printing, no Office, no internet)
python -m black .                           # format
python -m ruff check .                      # lint
python -m tools.mutate.run rules_engine     # break one module on purpose; the tests must notice
```

- Tests use `unittest` only. A fix comes with a test that fails when the fix is broken, and with an entry in
  `tools/mutate/lists/` that breaks it.
- CI (`.github/workflows/ci.yml`) runs all of this, builds the installer, installs it, prints and updates with it.
  `Merge gate` is the one result that counts. See `docs/CI.ja.md`.
- **Leave the heavy checks to CI**: push the branch, open a pull request and read the results there (about 10 minutes).
  On the owner's PC, run only black, ruff and the test module you are changing. No installer builds, no whole mutation
  lists, nothing that opens windows, prints or changes Windows settings, unless the owner asks for it.
- After changing `requirements.txt`, run `python tools/lock.py`.
- Every file inside the packaged app must belong to a part in `licenses/parts.toml` (licence, copyright, source). The build
  stops at anything else, also at what a new version of a dependency brings along. The app as a whole is AGPL-3.0 because of
  PyMuPDF; our own code stays MIT (`LICENSE`). The small parts inside MuPDF and Qt (FreeType and so on) are in
  `licenses/MuPDF.txt` and `licenses/Qt.txt`; a test asks for a new look when the minor version of one goes up.

## Versions and releases

- The version is written in `app/version.py` only. Only a branch `release/vX.Y.Z` may change it
  (`python -m tools.release prepare X.Y.Z`), together with `RELEASE_NOTES/vX.Y.Z.md`.
- Merging a release branch into `main` publishes that version after the owner approved it. Nothing is built or uploaded
  by hand. See `docs/RELEASE.ja.md`.
- Versions up to v0.3.3 are installed at companies and cannot be changed. `tools/old_apps.py` holds how they read a
  release; do not break that.

## Architecture

### Entry Points
- `app/main.py` - Main entry point. Also handles `--pdf-worker` (subprocess that prints a PDF), `--self-check` (does the packaged exe work on this PC) and `--check-update` (can this PC reach the updates; for the IT staff of a company).

### Core Layers

**Model (`app/model/`)**
- `print_job.py` - `PrintJob` dataclass representing a print task with status, printer settings, and file metadata. Uses `FileType`, `JobStatus`, `DuplexMode` enums.

**Controller (`app/controller/`)**
- `job_manager.py` - `JobManager` manages the job queue (add/remove/reorder), applies printer rules, and emits Qt signals on changes.
- `job_executor.py` - `JobExecutor` (QThread) iterates through enabled jobs and dispatches to appropriate backend. Emits progress/status signals.
- `rules_engine.py` - Resolves which printer to use based on file extension rules defined in `app/config/rules.json`.
- `excel_orientation_analyzer.py` - For "Ask first": finds the sheets that printing would turn to landscape, before the user is asked.
- `update_manager.py` - When to look for updates, what to ask, and when to install.

**Updates (`app/updates.py`, `app/update_*.py`, `app/net/`)**
- `updates.py` - Finds an update, checks its signature, downloads and checks the installer. No UI.
- `update_setup.py` - Starts the installer and says when the app may close. The names it shares with `installer.iss` are compared by a test.
- `net/client.py` - HTTPS through company proxies (Windows settings, PAC, WPAD, environment, login), on top of `net/winhttp.py`.
- Never ask "continue anyway?" when something cannot be verified, and never ask for administrator rights in the app itself (Windows does that).

**Backend (`app/backend/`)**
- `pdf_backend.py` - Spawns a subprocess (`--pdf-worker`) to render PDF pages via PyMuPDF and send to printer via GDI.
- `excel_backend.py` - Uses COM automation (`win32com.client`) to open Excel and call `PrintOut()`. Handles sheet selection and orientation. A sheet keeps the orientation saved in the file, unless portrait splits a wide table: `turn_sideways_if_better()`, shared by printing, the question and the page counts in the list.
- `word_backend.py` - COM automation for Word documents.
- `ppt_backend.py` - COM automation for PowerPoint files.
- `office_utils.py` - How Excel and Word are ended. A document the user opens meanwhile lands in our hidden Excel or Word; then it is handed over instead (Excel refuses every call while a cell is being typed into, so it is asked again). Never call `Quit()` on them directly.
- `pdf_worker.py` - The subprocess: places each page on the paper. "Auto" prints at 100 % and shrinks only a page whose lines or text would land in the printer's margins (`_auto_factor()`); forms that must not be scaled depend on it.
- `pdf_draw.py` - How a PDF page is drawn, where its ink is, and how a damaged PDF is recognised. Used by the worker and the preview.
- `printer_utils.py` - Windows printer enumeration and management via `win32print`. Anything that changes the Windows default printer (choosing a printer in Word does) belongs inside `default_printer_lent_to()`; it puts the printer back and makes two open windows take turns. Excel only takes a printer in its own spelling (`excel_printer_names()`).

**UI (`app/ui/`)**
- `main_window.py` - Main application window with file list, settings panel, and menu bar.
- `file_list_view.py` - Table view showing print jobs with drag-drop support.
- `settings_panel.py` - Right panel for printer settings, rules, theme, and language.
- `theme.py` - Colours, fonts and shapes (light/dark, Windows accent colour), all in one Qt stylesheet. Its pictures are in `icons/`.
- `widgets.py` - Parts the windows share (lists, tables, choice boxes, tick boxes, name labels, button rows). Use these instead of the bare Qt ones: they shorten long names with "…", show the full text in a tooltip and frame the row the keyboard is on.

**Application State (`app/app_context.py`)**
- `AppContext` - Singleton holding `UserSettings` and extension-to-printer rules. Persists to `app/config/user_settings.json` and `app/config/rules.json`. Emits signals when settings change.

**Licences (`app/licenses.py`, `licenses/`, `tools/licenses.py`)**
- `licenses/parts.toml` lists the parts inside the app. The Licenses window, the part list (SBOM), the text of a release and
  the daily watch are all made from it. The texts beside it are shipped with the app.

**Internationalization (`app/i18n.py`)**
- `t(key, **kwargs)` function for translations. Supports Japanese (default), English, Korean, and Chinese. Language detection from Windows UI language or locale.

### Data Flow
1. User adds files → `JobManager.add_files()` creates `PrintJob` objects
2. User clicks "Start Printing" → `MainWindow` creates `JobExecutor` thread
3. `JobExecutor.run()` iterates jobs, calls `backend.print(job)` for each
4. Backend uses COM/subprocess to print, signals success/failure
5. `MainWindow` updates UI via Qt signals

### Key Patterns
- **Qt Signals**: Cross-thread and component communication via `jobs_changed`, `job_updated`, `settings_changed`, etc.
- **COM Initialization**: Office backends call `pythoncom.CoInitialize()` before COM calls and clean up with `CoUninitialize()`.
- **Subprocess for PDF**: PDF printing runs in a separate process to isolate PyMuPDF memory usage.

## Configuration Files

- `app/config/user_settings.json` - User preferences (printer, copies, duplex, theme, language)
- `app/config/rules.json` - Per-extension printer rules (e.g., `.pdf` → specific printer)
- `app/logging/app.log` - Application log file

In the packaged app these live under `%LOCALAPPDATA%\RakuPrint\` (`config\`, `logging\`).

## Language Support

All UI strings use `t("key")` from `app/i18n.py`. Show a caught exception to the user with `error_text(exc)` (`app/error_text.py`), never with `str(exc)`. When adding new UI text:
1. Add the key to all language dictionaries in `TRANSLATIONS`
2. Use `t("key")` or `t("key", param=value)` for interpolation

The texts Qt brings itself (Yes, No, Cancel) follow through `app/ui/qt_texts.py`.

## Writing

Comments, docstrings and documents are in short, plain Japanese and say *why*. Texts in CI logs are English.
