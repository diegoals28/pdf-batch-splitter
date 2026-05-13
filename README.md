# pdf-batch-splitter

A desktop app that **takes a multi-booking ticket PDF and splits it into one PDF per booking**, matching each ticket page to the right customer by name. Built for a tour operator that buys Colosseum tickets in bulk and needs to hand each customer their own voucher.

The interesting bits aren't the splitting — it's the name matching (typo-tolerant), the data sourcing (booking API or Excel), and the deployment shape (single-file Windows `.exe` with no Python dependency on the target machine, via PyInstaller + a hybrid Flask/PySide6 architecture).

## What it does

The venue emits one PDF that bundles N ticket pages — each page a separate ticket with `Nome Cognome` and a category (`Intero`, `Gratuito`, `Pass Guida`). The operator's job is to break it apart so each customer only gets their own tickets.

For each booking in the source list (Excel or API), the splitter:

1. Reads the master PDF page by page (`pypdf`) and extracts the name + ticket category.
2. Loads the participant list from either an XLSX (`openpyxl`) or the upstream Bookings API (with pagination + start-time filter).
3. Cross-matches PDF pages to bookings by `Nome + Cognome`, with `difflib.SequenceMatcher` at threshold 0.85 to tolerate typos (real example: PDF says `Legnami`, XLSX says `Legnani` — same person).
4. Writes one PDF per booking, named `FIRST LASTNAME N INT [+ M GRAT].pdf`.
5. Falls out unmatched pages: guide passes go to `<NAME> GUIA.pdf`; everything else to `<NAME> SIN MATCH.pdf` for manual review.

## Stack

- **Python 3.14**, single-file core logic (`split_vouchers.py`, ~740 LOC)
- **pypdf** for parsing + writing
- **openpyxl** for the Excel sidecar
- **Flask** as the local backend (the UI talks HTTP to itself)
- **PySide6 + QtWebEngine** as the desktop shell (`launcher.py`)
- **PyInstaller** to ship a single `.exe` (~237 MB, no Python required on the target)
- **`requests`** for the Bookings API; falls back gracefully if the key is missing

## Why Flask + PySide6 instead of just Tkinter or pywebview

`pywebview` was the obvious choice but its current `pythonnet` dependency has no Python 3.14 wheel. Tkinter would have worked but the operator already had a web UI prototype. So:

- **Flask** serves the HTML/JS UI on a random localhost port.
- **PySide6** opens a native window via `QtWebEngineView` pointing at that port — looks like a normal desktop app, no browser tab.
- A **`QWebChannel` bridge** exposes `pickFile` / `pickFolder` Slots so the JS UI can pop **native** Windows file dialogs instead of the limited HTML `<input type="file">`.
- **Drag-and-drop of `.pdf`** files onto the window is captured by a `QObject` event filter and injected into the form via `runJavaScript` (the inner widgets that `QWebEngineView` creates eat the drop event before the subclass sees it — the filter routes it back).

## Project layout

```
split_vouchers.py    # CLI + library: parsing, matching, writing
                     # Exposes process_files(), process_with_bookings(),
                     # fetch_bookings_from_api(), detect_pdf_metadata()
app.py               # Flask app: HTTP endpoints that call into split_vouchers
launcher.py          # .exe entry: Flask in a thread + Qt window + drop bridge
templates/index.html # The UI
build_exe.bat        # PyInstaller wrapper
VoucherSplitter.spec # PyInstaller spec
requirements.txt
```

## Run modes

### As a script (dev)

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

py launcher.py            # native window with drag-and-drop and file dialogs
py app.py                 # plain Flask, http://127.0.0.1:5000
py split_vouchers.py <pdf> <xlsx> [--out FOLDER] [--ora HH:MM]   # CLI only
```

### As a single-file `.exe` (target machines without Python)

```powershell
.\build_exe.bat
# or
py -m PyInstaller --noconfirm --onefile --windowed `
    --add-data "templates;templates" `
    --name "VoucherSplitter" launcher.py
```

Output is `dist\VoucherSplitter.exe` (~237 MB, self-contained).

Distribution notes:
- Windows 10/11 64-bit + VC++ Redistributable 2015–2022 x64 (usually pre-installed).
- First run may trigger SmartScreen — the binary is unsigned.
- Some antivirus products false-positive on PyInstaller binaries; whitelist if needed.

## Edge cases handled

- **Free child tickets issued under a parent's name** — matched against the parent booking, counted as `GRAT` rather than orphaned.
- **Bookings from a different time slot** mixed into the same PDF — split correctly; the filename gets the `HH.MM` suffix to disambiguate.
- **Guide passes** (`Pass Guide`/`Pass Guida`) — never appear in the customer list, so they're routed to a separate `<NAME> GUIA.pdf`.
- **Manual reassignment** — the UI shows pages that didn't auto-match and lets the user assign them to a booking or mark them as canceled, then re-run with a `confirm` step.

## Notes

- The Bookings API integration is optional. With no API key, the app reads from the XLSX path the user picks. With a key (`VOUCHER_API_KEY` env var or `%APPDATA%\VoucherSplitter\settings.json`), it can additionally pull canceled bookings to flag them.
- All matching is case-insensitive and accent-insensitive (`unicodedata.normalize` + `NFKD`).
- A token of `Nome` **and** a token of `Cognome` must match before a candidate is accepted, so two unrelated people sharing a first name don't get merged.

## License

MIT — see [LICENSE](LICENSE).
