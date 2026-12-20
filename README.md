# evcc Charge Report Generator (`evcc_ladebericht.py`)

Version 1.1 · 20 December 2026

A small desktop utility that reads an **evcc** charge-session export (`.xlsx`, `.csv` or `.json`), lets you pick the billing month, driver, charge point, identifier, vehicle and electricity price, and writes a one- or multi-page **A4 PDF** report with the charge sessions, costs and the four headline figures:

- Number of charge sessions
- Total energy (kWh)
- Total charging time (hh:mm:ss)
- Total costs (€)

The tool is a **single Python file** and uses **only the Python standard library** – no `pip install` is required. The GUI is built with `tkinter`, the PDF is produced by a built-in minimal PDF writer.

---

## 1. Requirements and how to start

| Item | Detail |
|------|--------|
| Python | 3.9 or newer, with `tkinter` included (default in the python.org Windows installer) |
| Operating system | Windows 11 (tested target); also runs on Linux and macOS with minor restrictions, see §8 |
| Third-party packages | none |
| Start | `python evcc_ladebericht.py` or double-click the file |

On start a file dialog appears asking for the evcc export file. All three formats are accepted; the format is detected from the file extension.

---

## 2. Supported input files

| Format | Notes |
|--------|-------|
| `.xlsx` | Read directly from the ZIP/XML structure (first worksheet only). Shared strings, inline strings and Excel date-formatted numeric cells are handled. |
| `.csv` | Delimiter is detected automatically (`,` `;` or tab); UTF-8 with or without BOM. |
| `.json` | evcc charge-sessions list with the fields `created`, `finished`, `loadpoint`, `identifier`, `vehicle`, `chargedEnergy`, `chargeDuration`. |

For `.xlsx`/`.csv` the first row must contain the column headers. Header names are matched case-insensitively and ignoring spaces/underscores and bracketed units:

`Startzeit`, `Endzeit`, `Ladepunkt`, `Kennung`, `Fahrzeug`, `Energie`, `Ladedauer`.

Only `Startzeit` is mandatory; missing optional columns simply leave the corresponding fields empty.

### How the charging time is calculated

The **duration comes from the export column `Ladedauer`** (`chargeDuration` in JSON), i.e. the effective charging time. Only if that column is empty does the program fall back to `Endzeit − Startzeit`.

The report prints **Start** from the export and **End = Start + effective duration** ("effective end"). The exported `Endzeit` is the time the vehicle was unplugged and may include a long period after charging stopped; it is therefore deliberately *not* used for the duration or the displayed end time. The PDF footnotes state this.

---

## 3. The program window

After loading a file the form is pre-filled from the data file (see §4) or, on first use, with the first values found in the export:

| Field | Source / behaviour |
|-------|--------------------|
| **Abrechnungsmonat** (billing month) | Drop-down, built from the months present in the data (Column B / start time) |
| **Name des Fahrers** (driver) | Free text; the driver name is not part of the evcc export and is typed once and remembered |
| **Ladepunkt** (charge point) | Editable drop-down, values from Column C |
| **Kennung** (identifier) | Editable drop-down, values from Column D |
| **Fahrzeug** (vehicle) | Editable drop-down, values from Column E |
| **Preis pro kWh (€)** | Free text, decimal comma or point (default `0,39`) |
| **PDF schützen** (protect PDF) | Checkbox, see §6 |

Buttons:

- **PDF erstellen** – builds the report and asks where to save it.
- **Auswahl speichern** – stores the current selection immediately (it is also stored automatically when generating a PDF and when closing the window).
- **PDF prüfen …** – verifies a PDF against its stored SHA-256 checksum (§6).
- **Andere Datei wählen …** – loads another export file; the data file is then read from/kept next to that new file.

A status line shows how many sessions the file contains and how many match the current month/vehicle selection.

---

## 4. The data file

Next to the imported export file the program keeps **`evcc_ladebericht_daten.json`**. It is created if it does not exist. Structure:

```json
{
  "fenster": "700x420+320+180",
  "schutz": true,
  "werte": {
    "monat": "2026-12",
    "fahrer": "Max Mustermann",
    "ladepunkt": "Carport",
    "kennung": "ABC123",
    "fahrzeug": "Oldtimer",
    "preis": "0,39"
  },
  "berichte": {
    "C:\\Users\\...\\Ladebericht-Dezember-2026-20261220-115853.pdf": {
      "sha256": "…64 hex characters…",
      "erstellt": "2026-12-20 11:58:53"
    }
  }
}
```

- **Fenstergröße** (window geometry) is saved on every save/close and restored at the next start.
- **werte** holds the last selection; values that no longer exist in a newly imported file are ignored and replaced by the first available value.
- **schutz** remembers the checkbox state.
- **berichte** maps absolute PDF paths to their SHA-256 and creation time (see §6).

The file is plain UTF-8 JSON and can be edited or deleted at any time.

---

## 5. The PDF report

Layout follows the MeruX report template (without the digital signature and QR verification):

1. **Header** – "Ladebericht", `<Month Year> – Auswertung der Ladedaten (evcc)`, report date (top right, the day the PDF is generated).
2. **Fahrer** – driver name, billing month.
3. **Ladestation Details** – charge point, identifier.
4. **Fahrzeugdaten** – vehicle / registration.
5. **Abrechnungsinformationen** – billing period (1st to last day of the month), fixed price €/kWh, report date, number of sessions.
6. **Ladevorgänge** – table, one row per session, continuing on further pages with repeated header:
   `No. | Vehicle | Start date & time | End date & time | Duration | Energy (kWh) | EUR/kWh | Costs (€)`
7. **Zusammenfassung** – four KPI boxes: number of charge sessions, total energy (kWh), total charging time (hh:mm:ss), total costs (€).
8. **Footnotes** – billing period, duration definition, note about the export end time, price note.
9. **Footer on every page** – report title and page number.

Calculation rules:

- Sessions are selected by **start month = selected billing month** and **vehicle = selected vehicle**.
- Energy per row from the export (`Energie` / `chargedEnergy`), costs per row = energy × price, totals are the sums of the rows.
- Duration per row from the export column as described in §2; total duration is the sum of row durations.
- Numbers use German formatting (comma decimal separator, dot thousands separator).

Default file name: `Ladebericht-<Vehicle>-<Month>-<YYYYMMDD-HHMMSS>.pdf` in the folder of the data file. After saving you are asked whether to open the PDF (Windows: default viewer).

---

## 6. Protection features

### PDF permissions (optional, on by default)

The PDF is written with a standard security handler (RC4-128, `/V 4 /R 4`) and the permission flags `/P -1340`:

- allowed: viewing, printing, printing in high resolution, accessibility extraction
- blocked: modifying content, copying text/images, annotations, form filling, page assembly

Only an **owner password** is set (constant `OWNER_PASSWORD = "evcc-ladebericht"` in the source); there is **no user password**, so the file opens, prints and displays without any prompt. To remove the restrictions with a compliant tool you need the owner password.

Please note: these flags are a convention honoured by compliant viewers (Acrobat Reader etc.). Tools such as `qpdf`, `pdftk` or Ghostscript can remove them easily; this is not tamper-proof cryptography.

### Read-only file attribute

When protection is active the finished file gets the read-only attribute (`FILE_ATTRIBUTE_READONLY` on Windows via `ctypes`, `chmod 444` elsewhere). This guards against accidental overwriting; the attribute can be cleared deliberately at any time.

### Integrity check (SHA-256)

For each generated PDF the SHA-256 hash and creation timestamp are stored in the data file. **PDF prüfen …** recomputes the hash of a chosen PDF and reports:

- *unchanged* – hash matches the stored one,
- *modified after creation* – hash differs (warning),
- *no checksum on record* – the PDF was not created by this program; the current hash is shown.

This replaces the signature/QR verification of the original template with a local, certificate-free check.

---

## 7. Technical notes

- **PDF writer**: custom, ~200 lines; Type 1 base fonts Helvetica / Helvetica-Bold with WinAnsi encoding; real Helvetica glyph widths are used for text placement, so right-aligned columns and label spacing are exact; characters are mapped to WinAnsi bytes (€, –, …, • etc.).
- **Encryption**: MD5 via `hashlib`, RC4 implemented in pure Python; the PDF is constructed in memory and written in one pass with a correct xref table.
- **Input parsing**: xlsx via `zipfile` + `xml.etree.ElementTree`; Excel serial dates are converted using the date formats declared in `styles.xml`.
- **Not included**: no network access, no telemetry, no external programs; everything happens locally.
- Source layout: helper functions → file readers → PDF writer → encryption → report layout → data persistence → GUI → `main()`.

---

## 8. Known limitations

- Only the **first worksheet** of an `.xlsx` file is read.
- Text in the PDF is limited to characters available in **WinAnsi** (Western European). Characters outside this set are replaced; no font embedding.
- The PDF uses the standard 14 fonts, so it is not PDF/A.
- The report has **no digital signature and no QR verification** by design (per requirements); integrity relies on the SHA-256 record.
- Encryption flags are respected by compliant viewers only (see §6).
- `tkinter` is not available on Android; for a phone the script would need a different GUI toolkit (Kivy/BeeWare) or Termux with Termux:X11, where it runs nearly unchanged apart from `os.startfile`.
- Dates are treated as naive local time; time zones in ISO timestamps are parsed but not converted.
- The driver name is not part of the evcc export and must be entered manually.

---

## 9. Version history

| Version | Date | Changes |
|---------|------|---------|
| 1.0 | 2026-12-20 | Initial version: xlsx/csv/json import, form with drop-downs, data file with window geometry, A4 PDF report with KPIs. |
| 1.0a | 2026-12-20 | WinAnsi mapping (€, –), exact Helvetica widths, spacing after labels. |
| 1.0b | 2026-12-20 | Duration taken from the `Ladedauer` column; displayed end = start + effective duration. |
| 1.1 | 2026-12-20 | PDF permissions `/P -1340` (RC4-128, owner password), read-only attribute, SHA-256 record and "PDF prüfen" check, protection checkbox. |
