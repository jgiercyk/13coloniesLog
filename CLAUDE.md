# 13 Colonies Special Event — Annual Logsheet Generator

## Purpose

This project generates a completed, printable 13 Colonies Special Event logsheet
from the HRD Logbook each year using the official PDF template.

The finished PDF must be **visibly filled** — contact data and applicant information
must be readable when opened in any standard PDF viewer and when printed.
Populating hidden form fields is not sufficient.

---

## How to Run

```powershell
cd C:\13ColoniesLogsheet
python generate_logsheet.py
```

The script queries the HRD Logbook live on every normal run — contacts are never
read from prior-year files.  The annual contacts files (`.md`, `.json`) written
to `runs\<YEAR>\` are generated artifacts saved for human review and the
`--regen` debug mode; they are not source data.

**Debug / regeneration mode** — rebuilds the PDF from a previously saved JSON
without touching the database:

```powershell
python generate_logsheet.py --regen
```

---

## Annual Reconfiguration

**Only edit `YEAR_CONFIG` at the top of `generate_logsheet.py`.** Nothing else
needs to change between years.

```python
YEAR_CONFIG = {
    "year":       2027,                    # ← change each year
    "event_name": "13 Colonies Special Event",
    "utc_start":  "2027-07-01 13:00:00",  # ← update event window
    "utc_end":    "2027-07-08 04:00:00",
    "stations": [
        "K2A", "K2B", "K2C", "K2D", "K2E", "K2F", "K2G", "K2H",
        "K2I", "K2J", "K2K", "K2L", "K2M", "WM3PEN", "GB13COL", "TM13COL",
    ],
}
```

The station list — including the 13 colonial stations (K2A–K2M), the domestic
bonus station (WM3PEN), and the international bonus stations (GB13COL, TM13COL)
— is configurable here.  It stays the same every year unless the event
organisers change it.

---

## Applicant Information

Stored in `APPLICANT` near the top of `generate_logsheet.py`.
Update only if the address changes.

```python
APPLICANT = {
    "name":     "Jim Giercyk",
    "callsign": "N2SUB",
    "address":  "124 Birkhall Cir",
    "city":     "Greenville",
    "state":    "SC",
    "zip":      "29605",
}
```

---

## Project Structure

```
C:\13ColoniesLogsheet\
├── generate_logsheet.py                    ← the script; edit YEAR_CONFIG each year
├── CLAUDE.md                               ← this file
├── inputs\
│   └── LogSheetTemplate.pdf                ← official template — DO NOT OVERWRITE
├── 13ColoniesLogsheet_N2SUB_<YEAR>.pdf     ← completed logsheet output (project root)
├── runs\                                   ← per-year subdirectories
│   └── <YEAR>\                             ← e.g. runs\2026\
│       ├── contacts_found_<YEAR>.md        ← generated artifact: human-readable results
│       └── contacts_found_<YEAR>.json      ← generated artifact: debug / --regen source
└── logs\
    └── run_<YEAR>_<YYYYMMDD_HHMMSS>.log
```

---

## Fixed Paths

| Resource | Path |
|----------|------|
| Project root | `C:\13ColoniesLogsheet` |
| Template | `C:\13ColoniesLogsheet\inputs\LogSheetTemplate.pdf` |
| Script | `C:\13ColoniesLogsheet\generate_logsheet.py` |
| HRD logbook | `C:\Users\jim\AppData\Roaming\HRDLLC\HRD Logbook\HRD My Logbook.mdb` |
| Output PDF | `C:\13ColoniesLogsheet\13ColoniesLogsheet_N2SUB_<YEAR>.pdf` |
| Run folder | `C:\13ColoniesLogsheet\runs\<YEAR>\` |
| Log folder | `C:\13ColoniesLogsheet\logs\` |

---

## HRD Logbook Details

| Item | Value |
|------|-------|
| File | `HRD My Logbook.mdb` (Microsoft Access / MDB) |
| Driver | `Microsoft Access Driver (*.mdb, *.accdb)` via pyodbc |
| Table | `TABLE_HRD_CONTACTS_V01` |
| Open mode | **Read-only** — never modify the logbook |

Key columns used:

| Column | Type | Notes |
|--------|------|-------|
| `COL_CALL` | VARCHAR | Contacted station callsign |
| `COL_TIME_ON` | DATETIME | QSO start (UTC) |
| `COL_FREQ` | INTEGER | Frequency in Hz — divide by 1,000,000 for MHz |
| `COL_MODE` | VARCHAR | FT8, CW, MFSK, SSB, etc. |
| `COL_RST_SENT` | VARCHAR | Signal report sent |
| `COL_BAND` | VARCHAR | 40m, 20m, etc. |
| `COL_STATION_CALLSIGN` | VARCHAR | Operator callsign (N2SUB) |

---

## PDF Template — Technical Details

The template is an Adobe LiveCycle **hybrid XFA + AcroForm PDF**.

### Field name mapping (stable — same template every year)

```
Table data cells  →  form1[0].#subform[0].Table1[0].<Row>.<Col>
  Rows:
    Row1[0]/[1]   K2A  contact 1 / contact 2
    Row2[0]/[1]   K2B
    Row3[0]/[1]   K2C
    Row4[0]/[1]   K2D
    Row5[0]/[1]   K2E
    Row6[0]/[1]   K2F
    Row7[0]/[1]   K2G
    Row8[0]/[1]   K2H
    Row9[0]/[1]   K2I
    Row10[0]/[1]  K2J
    Row11[0]/[1]  K2K
    Row12[0]/[1]  K2L
    Row13[0]/[1]  K2M
    Row13[2]/[3]  WM3PEN
    Row13[4]/[5]  GB13COL
    Row13[6]/[7]  TM13COL

  Columns within each row:
    TextField1[0]  DATE          MM/DD/YYYY
    TextField1[1]  UTC           HHMM
    TextField1[2]  FREQ          MHz with 3 decimal places
    TextField1[3]  Signal Report RST sent
    TextField1[4]  MODE

Applicant fields  →  form1[0].#subform[0]
    TextField2[0]  NAME
    TextField3[0]  CALL SIGN
    TextField4[0]  ADDRESS
    TextField5[0]  CITY
    TextField6[0]  STATE/PROVINCE/COUNTRY
    TextField7[0]  ZIP/MAIL CODE
```

Widget rects (PyMuPDF top-left-origin coordinates):

```
Data cells   ~10 pt tall, ~80 pt wide each    (font 7 pt)
Applicant    ~21 pt tall, ~150-250 pt wide    (font 9 pt)
```

### Why the PDF approach uses insert_text() not insert_textbox()

`insert_textbox()` requires the rect height to exceed ~1.2× the font size.
The data cells are only ~10 pt tall with 7 pt font — `insert_textbox()` returns
a negative value and draws **nothing**. `insert_text()` uses an explicit baseline
point and always draws, so it is used for all cells.

### Why XFA is neutralised

Adobe Reader and Acrobat honour the XFA layer in a hybrid form and render it
on top of the AcroForm / content-stream layer.  The script removes the `/XFA`
key from the AcroForm dict (object xref 732 in the current template) so all
PDF viewers treat the file as a plain AcroForm.  Combined with widget deletion,
the output is a completely flat, non-interactive PDF.

---

## PDF Generation — Step-by-Step

1. Open template with PyMuPDF (`fitz.open()`).
2. Collect all widget field names and their rects (`page.widgets()`).
3. For each field with a value, call `page.insert_text(point, value, ...)` to
   write text into the page content stream.
4. Neutralise XFA: `doc.xref_set_key(af_xref, "XFA", "null")`.
5. Delete all widget annotations: `page.delete_widget(w)` for every widget.
6. Save: `doc.save(..., deflate=True, garbage=4, clean=True)`.

---

## Verification

Before reporting success the script:

1. Confirms the output PDF exists.
2. Checks the file size is > 100 KB.
3. Confirms the original template is unchanged.
4. Opens the output PDF with PyMuPDF and calls `page.get_text()`.
5. Checks that at least 8 of the first 10 filled values appear in the extracted
   text.  If they do not appear, the text is not in the content stream and the
   PDF will look blank — this is a hard failure.
6. Opens the PDF with the system default viewer via PowerShell `Start-Process`.

**Do not declare success merely because the file exists or because form fields
were populated.**  The `get_text()` check is the definitive test.

---

## Opening the PDF

**Always open PDFs with Adobe Reader or a PDF-capable browser (Edge, Chrome).
Never open a PDF with Notepad — it cannot render a PDF.**

The script tries known Adobe Reader / Acrobat executable paths first, then falls
back to PowerShell `Start-Process` (which uses the Windows `.pdf` file association):

```powershell
Start-Process "C:\13ColoniesLogsheet\13ColoniesLogsheet_N2SUB_2026.pdf"
```

Do **not** use `os.startfile()` from Python — it can invoke Notepad if the
Windows file association for `.pdf` is misconfigured.

---

## Required Log Content

Every run writes to `C:\13ColoniesLogsheet\logs\run_<YEAR>_<YYYYMMDD_HHMMSS>.log`.

The log must include all of:

- Run start date/time
- Event year, UTC start, UTC end
- Template path
- HRD database path
- Output PDF path, contacts MD path, contacts JSON path
- SQL query used
- Per-station: contacts found, contacts selected, extras not selected
- Stations with zero contacts
- PDF generation method
- Whether XFA was neutralised
- Verification result (pass/fail + how many values confirmed in content stream)
- Run end date/time
- Any errors or warnings

Use prefix tags `[INFO]`, `[WARNING]`, `[ERROR]` on every line.

---

## Installed Dependencies

```
Python   3.14.6
pymupdf  1.28.0   PDF text insertion, XFA neutralisation, widget management
pyodbc   5.3.0    MDB read-only access via Microsoft Access ODBC driver
reportlab 5.0.0   (installed, not used in current approach but available)
pypdf    6.14.2   (installed, not used in current approach but available)
pillow   12.3.0   image support
```

Install from scratch:

```powershell
pip install pymupdf pyodbc reportlab pypdf pillow
```

---

## Known Good Tests

- **2026** — generation completed successfully.  All 16 stations matched;
  total 26 contacts selected.  PDF verified visibly filled.
- **2025** — generation completed successfully as a reuse test (YEAR_CONFIG set
  to 2025, querying the real HRD Logbook).  This confirms that contacts are not
  hard-coded to 2026 and that the script works for any configured year.

Per-station contact counts are recorded in the annual `runs\<YEAR>\contacts_found_<YEAR>.md`
files.  Do not paste those details here.

---

## Scope Limits

- Do **not** build a dashboard or GUI (unless explicitly requested).
- Do **not** modify the HRD Logbook.
- Do **not** redesign the form or change the template.
- Do **not** open PDFs with Notepad or any text editor.
- Do **not** hard-code annual contacts — always query the HRD Logbook at runtime.
- Do **not** treat a prior year's JSON as current-year truth (it is debug data only).
- Do **not** expand scope beyond the logsheet PDF.
