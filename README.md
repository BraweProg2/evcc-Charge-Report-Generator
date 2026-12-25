# evcc Charge Report

Two implementations of the same tool:

| File | Runs on |
|---|---|
| `evcc-ladebericht-11.py` | Python 3 / tkinter, desktop (Windows, macOS, Linux) |
| `evcc-ladebericht-11.exe` | Runs on Windows, basing on the Python program |
| `evcc-ladebericht.html` | Single file web application, any browser including Android |

Both read an evcc charging-session export (xlsx, csv or json) and produce the same A4 PDF statement.

Each program is self-contained: the Python version needs only the standard library (tkinter included), the HTML version needs only a browser. Neither uses third-party packages, a server or an internet connection. All data is processed locally; nothing is uploaded.

**Filenames used throughout this document**

- `evcc-ladebericht-11.py` - the Python program
- `evcc-ladebericht-11.exe` - evcc-ladebericht-11.pyw converted with PyInstaller
- `evcc-ladebericht.html` - the HTML program
- `evcc_ladebericht_daten.json` - the data file (see [Data storage](#6-data-storage))

---

## Contents

1. [Requirements and how to start](#1-requirements-and-how-to-start)
2. [Quick start](#2-quick-start-both-versions)
3. [Input formats](#3-input-formats-both-versions)
4. [Form fields](#4-form-fields-both-versions)
5. [Buttons](#5-buttons)
6. [Data storage](#6-data-storage)
7. [The PDF report](#7-the-pdf-report-identical-in-both-versions)
8. [PDF protection and integrity](#8-pdf-protection-and-integrity-both-versions)
9. [Notes for Android](#9-notes-for-android)
10. [Differences at a glance](#10-differences-at-a-glance)
11. [Known limitations](#11-known-limitations-both-versions)
12. [Troubleshooting](#12-troubleshooting)
13. [Version history](#13-version-history)

---

## 1. Requirements and how to start

### 1.1 Python version (`evcc-ladebericht-11.py`)

Python 3.9 or newer, with tkinter (included in the python.org installers for Windows and macOS; on Linux install `python3-tk`).

```bash
python evcc-ladebericht-11.py
# or
py evcc-ladebericht-11.py
```

On Windows a console window opens while the program runs. To avoid it, rename the file to `.pyw` (Windows then starts it with `pythonw.exe`), or use a launcher:

```bat
@echo off
start "" pythonw "%~dp0evcc-ladebericht-11.py"
```

A `.vbs` launcher (`WScript.Shell.Run` with window style `0`) does the same without any flashing window.

### 1.2 HTML version (`evcc-ladebericht.html`)

Any current Chrome, Edge or Firefox, on desktop or on Android.

**Desktop** - double-click the file.

**Android** - Chrome can open local files, Firefox for Android cannot. Type the full address in Chrome's address bar, with all three slashes:

```
file:///storage/emulated/0/Documents/evcc-ladebericht.html
```

`file:///sdcard/Documents/evcc-ladebericht.html` is equivalent; the file may also be placed in `Download`. Typing only `file://...` makes Chrome treat the input as a search. Opening the file from the file manager with *Open with -> Chrome* also works on many devices but is less reliable.

> **Firefox for Android** is registered only for `http`/`https` and PDF, so it is not offered for `.html` files and does not render `file://` pages. Workaround: serve the folder locally (see [Notes for Android](#9-notes-for-android)).

Reading `.xlsx` in the browser uses `DecompressionStream` (Chrome/Edge 80+, Firefox 113+). CSV and JSON work even without it; if it is missing, the program says so instead of failing silently.

---

## 2. Quick start (both versions)

1. Load the evcc export (`.xlsx`, `.csv` or `.json`).
   - **Python:** a file dialog opens at start and on *Datei laden*.
   - **HTML:** *Datei auswaehlen*.
2. The form fills itself from the file: the billing month and the three drop-downs (charging point, identifier, vehicle) list the values present in the data. Enter the driver's name and the price per kWh.
3. Optionally keep PDF protection enabled.
4. Create the PDF. It is written next to the input file (Python) or saved through the browser's download mechanism (HTML).

A status line shows how many sessions the file contains, how many match the current selection, and the resulting energy, charging time and cost.

---

## 3. Input formats (both versions)

### 3.1 Column detection (xlsx and csv)

Headers are matched case-insensitively, ignoring spaces, underscores and anything in brackets.

| Purpose | Accepted header names |
|---|---|
| Start of session **(required)** | `Startzeit`, `Start` ... |
| End of session | `Endzeit`, `End` ... |
| Charging point | `Ladepunkt` |
| Identifier | `Kennung` |
| Vehicle | `Fahrzeug` |
| Energy | `Energie` |
| Charging duration | `Ladedauer` |

- **xlsx** - dates are recognised through the cell's number format and converted from the Excel serial value; numbers are read as-is. Only the first sheet is used.
- **csv** - the delimiter (comma, semicolon, tab) is detected from the first line; German decimal commas are accepted.
- **json** - the evcc session fields are used: `created`, `finished`, `loadpoint`, `identifier`, `vehicle`, `chargedEnergy`, `chargeDuration` (the duration in nanoseconds).

### 3.2 Charging duration - the effective duration

The **effective charging duration** is taken from the export's own duration column (`Ladedauer` / `chargeDuration`). Only if that column is empty does the program fall back to `end - start`.

The end time shown in the report is therefore **start + effective duration**, not the export's end time. The evcc end time is the moment the vehicle was unplugged and can be much later than the last current actually drawn, so it would not match the duration.

---

## 4. Form fields (both versions)

| Field | Kind | Source / behaviour |
|---|---|---|
| **Abrechnungsmonat** | drop-down | Months present in the file, newest first. Determines which sessions are reported. |
| **Name des Fahrers** | text | Free text, printed in the report. |
| **Ladepunkt** | drop-down | Distinct values from the column, sorted. |
| **Kennung** | drop-down | Distinct values from the column, sorted. |
| **Fahrzeug / Kennzeichen** | drop-down | Distinct values from the column, sorted. Also filters the sessions in the report. |
| **Preis pro kWh** | text | Accepts `0,39` or `0.39`; a trailing currency symbol is ignored. |
| **PDF schuetzen** | checkbox | Writes the PDF with restricted permissions ([section 8](#8-pdf-protection-and-integrity-both-versions)). |

The three drop-downs hold only values that actually occur in the loaded file; free entry is not intended. If a column contains no values, the drop-down is disabled and shows "- keine Daten -".

When a file is loaded, the previous selection is restored if those values still exist in the new file; otherwise the first entry of each list is used.

---

## 5. Buttons

### Python

| Button | Function |
|---|---|
| **Datei laden** | Pick a new export; rebuilds the drop-downs and the month list, keeps the previous selection where possible. |
| **PDF erstellen** | Validate the input, build the report, write the PDF. |
| **PDF pruefen ...** | Ask for a PDF and compare its SHA-256 with the stored checksum. |

The protection checkbox toggles the PDF permissions; the setting is stored with the data file.

### HTML

| Button | Function |
|---|---|
| **Datei auswaehlen** | Same as *Datei laden*; the file comes from the browser picker (Android also offers Google Drive). |
| **PDF erstellen** | As above; the PDF is downloaded by the browser. |
| **Auswahl speichern** | Store the current selection in local storage at once. |
| **PDF pruefen ...** | As above. |
| **Daten sichern (JSON)** | Download the stored settings and checksums as `evcc_ladebericht_daten.json`. |
| **Daten laden ...** | Read such a JSON file back, merging it into the stored settings. |

---

## 6. Data storage

Both versions store the same information with the same JSON keys:

```json
{
  "werte": {
    "monat": "2026-12",
    "fahrer": "Max Mustermann",
    "ladepunkt": "Carport",
    "kennung": "ABC-123",
    "fahrzeug": "ID.4",
    "preis": "0,39"
  },
  "schutz": true,
  "berichte": {
    "Ladebericht-ID.4-Dezember-2026-20261224-101500.pdf": {
      "sha256": "...64 hex characters...",
      "erstellt": "2026-12-24 10:15:00"
    }
  }
}
```

| Key | Meaning |
|---|---|
| `werte` | The form selection; `monat` is stored as `YYYY-MM`. |
| `schutz` | Whether PDF protection was enabled. |
| `berichte` | SHA-256 fingerprint and creation time of every generated PDF. |

**Python** - the file `evcc_ladebericht_daten.json` is created and updated in the folder of the loaded export. If it does not exist it is created. In addition the window size of the program window is stored there and restored at the next start.

**HTML** - a web page cannot write next to the input file, so the same structure is kept in the browser's local storage under the key `evcc_ladebericht_daten`. Use *Daten sichern* / *Daten laden* to move it to another browser or to keep a backup; the exported file is compatible with the Python data file. There is no window geometry in the HTML version.

Because the HTML storage is tied to one browser profile, and the Python file to one folder, the JSON export is the common way to transfer settings.

---

## 7. The PDF report (identical in both versions)

**Header** - report date (right), title *Ladebericht*, subtitle `<Month Year> - Auswertung der Ladedaten (evcc)`, horizontal rule.

**Two-column block**

| Fahrer | Ladestation Details |
|---|---|
| Name | Ladepunkt |
| Abrechnungsmonat | Kennung |

**Fahrzeugdaten** - Fahrzeug / Kennzeichen.

**Abrechnungsinformationen** - Abrechnungszeitraum, Festpreis (EUR/kWh), Berichtsdatum, number of sessions.

**Table "Ladevorgaenge"** - LFD. NR., Fahrzeug, Startdatum & Uhrzeit, Enddatum & Uhrzeit, Dauer, Energie (kWh), EUR (kWh), Kosten (EUR). Date and time are printed on two lines. The table continues on a new page when it fills up.

**Zusammenfassung** - four KPI boxes at the end:

1. Ladevorgaenge gesamt
2. Gesamtenergie (kWh)
3. Gesamtladezeit (hh:mm:ss)
4. Gesamtkosten (EUR)

**Footnotes** - billing period, the definition of the effective charging duration and the reason the export end time is not used for it, and the note that EUR/kWh is the price selected in the form.

**File name** - `Ladebericht-<Fahrzeug>-<Monat-Jahr>-<YYYYMMDD-HHMMSS>.pdf`, with non-alphanumeric characters in the vehicle part replaced by hyphens.

**Calculation rules** - total cost = sum of energy x price; total time = sum of the effective durations; total energy = sum of the energy column.

**Layout** - A4 (595.28 x 841.89 pt) with a 48 pt margin, set in Helvetica regular and bold with WinAnsi encoding, so the euro sign, en dash, ellipsis and quotes are printed correctly.

---

## 8. PDF protection and integrity (both versions)

### 8.1 Permission flags

With PDF protection enabled, the PDF is written with an `/Encrypt` object (`/Filter /Standard`, `/V 4`, `/R 4`, 128-bit RC4) and the permission value `/P -1340`. That allows viewing, printing and high-resolution printing; it blocks modifying, copying text and images, annotations, form filling and page assembly.

- Only an **owner password** is set (`evcc-ladebericht`, constant `OWNER_PASSWORD`), no user password - the file opens without any prompt.
- These permissions are a **viewer convention**, not cryptography against editing. Programs such as qpdf, pdftk or Ghostscript can strip them. Only a user password would really protect the content, at the cost of a prompt on opening.

The RC4 key derivation, MD5 and RC4 are implemented from scratch in each program (Python: `hashlib` plus RC4; JavaScript: own MD5, RC4 and key derivation).

### 8.2 Integrity check

For every generated PDF the SHA-256 is computed and stored with the file name in `berichte`. *PDF pruefen ...* recomputes the hash of a chosen PDF and compares it. This detects later modification even if someone stripped the permission flags. For PDFs not created by the programs, only the hash is shown.

In the HTML version `crypto.subtle` exists only in secure contexts. When the page is opened via `file://` or a `content://` share, some browsers do not offer it; the program then reports "Pruefsumme nicht verfuegbar" and skips the checksum. Report generation itself is unaffected (it only needs `crypto.getRandomValues`).

### 8.3 Read-only attribute

**Python only** - after writing, the PDF is set to read-only (`FILE_ATTRIBUTE_READONLY` via `ctypes` on Windows, `chmod 444` on Linux/macOS). It protects against accidental overwriting, not against intent: the flag can be cleared in a file manager. A browser cannot set a file attribute, so the HTML version has no equivalent.

---

## 9. Notes for Android

- Use **Chrome** and open the file by its `file:///storage/emulated/0/...` address ([section 1.2](#12-html-version-evcc-ladeberichthtml)).
- The Android picker offers local storage and cloud providers such as Google Drive. A file kept only in Drive is downloaded when selected; if the picker greys it out, make it available offline in the Drive app first.
- The generated PDF lands in the `Download` folder, announced by a notification. If nothing appears, check Chrome's download permission.
- Local storage belongs to the Chrome profile on that device; settings do not travel automatically - use *Daten sichern* / *Daten laden*.
- To run the page in Firefox on Android (which cannot open `file://` pages), serve the folder with a local server, e.g. Termux:

  ```bash
  pkg install python
  cd /storage/emulated/0/Documents
  python -m http.server 8000
  ```

  Then open `http://localhost:8000/evcc-ladebericht.html`. `http://localhost` is a secure context, so SHA-256 checking works there as well.
- The Python/tkinter version is **not** available on Android: tkinter does not exist there and the tkinter program cannot be packaged into an APK without rewriting the user interface. For mobile use, use the HTML version.

---

## 10. Differences at a glance

| Topic | Python (`evcc-ladebericht-11.py`) | HTML (`evcc-ladebericht.html`) |
|---|---|---|
| User interface | tkinter window | web form in the browser |
| Platform | Windows, macOS, Linux | any browser, also Android |
| Installation | Python 3.9+ and tkinter | a browser |
| xlsx reading | `zipfile` plus own XML reader | own ZIP reader plus `DecompressionStream` |
| PDF writing | own writer, Helvetica/WinAnsi | same design, own writer in JavaScript |
| Settings storage | `evcc_ladebericht_daten.json` next to the export | `localStorage` plus export/import of the same JSON |
| Window geometry | saved and restored | not applicable |
| Read-only attribute | set on the PDF | not possible |
| Console window | yes, on Windows ([section 1.1](#11-python-version-evcc-ladebericht-11py)) | not applicable |
| PDF protection | RC4-128, `/P -1340` | identical |
| SHA-256 check | always | where WebCrypto is available |
| PDF destination | next to the export, opened with the system viewer | browser download folder |

---

## 11. Known limitations (both versions)

- Only the first header row is used; header names must match [section 3.1](#31-column-detection-xlsx-and-csv).
- Only the first sheet of an xlsx workbook is read.
- Very large exports are held in memory; a few thousand sessions are unproblematic.
- The PDF permission flags are advisory ([section 8.1](#81-permission-flags)).
- No digital signature and no QR verification - deliberately.
- The duration logic depends on the export containing a `Ladedauer` / `chargeDuration` column; without it, `end - start` is used, which includes any standing time after charging finished.

---

## 12. Troubleshooting

| Symptom | Cause / remedy |
|---|---|
| Python: a console window opens | Use `.pyw`, `pythonw` or a launcher ([section 1.1](#11-python-version-evcc-ladebericht-11py)). |
| Python: nothing happens after double-click, no error shown (`.pyw`) | No window, because an error occurred before the dialog. Run from a console once to see the traceback. |
| HTML: page stays blank after opening | On Android, Firefox cannot open `file://`; use Chrome or a local server ([section 1.2](#12-html-version-evcc-ladeberichthtml), [section 9](#9-notes-for-android)). |
| "Die Datei konnte nicht gelesen werden: ..." | The file is not one of the supported formats, or the required `Startzeit` column is missing. |
| "Spalte 'Startzeit' nicht gefunden." | Wrong sheet, or a header naming that differs from [section 3.1](#31-column-detection-xlsx-and-csv). |
| HTML: "Dieser Browser unterstuetzt kein Entpacken." | Use an up-to-date Chrome, Edge or Firefox for xlsx; CSV/JSON work anyway. |
| "Bitte einen gueltigen Preis pro kWh eingeben" | Price field empty or not numeric. |
| "Fuer die gewaehlte Auswahl ... keine Ladevorgaenge" | Month and vehicle combination has no sessions in the file. |
| HTML: "Pruefsumme nicht verfuegbar" | Not a secure context (`file://`); checksum only, everything else works. |
| HTML: PDF does not appear | Check the browser's download permission and the notification area. |
| Data file not found / not updated | Python: it lives in the folder of the loaded export. HTML: the settings are in local storage; use *Daten sichern/laden*. |

---

## 13. Version history

### Python

| Version | Changes |
|---|---|
| **1.0** | First complete version: reading xlsx/csv/json, tkinter form, A4 PDF, data file with selection and window geometry. |
| **1.1** | PDF protection (RC4-128, `/P -1340`, owner password `evcc-ladebericht`), read-only file attribute, SHA-256 record and *PDF pruefen*. |

### HTML

| Version | Changes |
|---|---|
| **1.0** | Port of the Python version 1.1: same report layout and duration logic, PDF protection with `/P -1340`, SHA-256 record and check, month and drop-downs filled from the loaded file, settings in local storage with JSON export/import. |
