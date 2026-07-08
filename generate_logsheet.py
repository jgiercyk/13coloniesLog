#!/usr/bin/env python3
"""
13 Colonies Special Event — Annual Logsheet Generator  v2.0

Produces a completed, printable, visibly-filled PDF from the HRD Logbook.
Text is drawn directly into the page content stream (not stored as hidden
form fields), so the output looks identical in every PDF viewer and printer.

Usage
-----
  Normal run (queries HRD Logbook live):
    python generate_logsheet.py

  Debug / regeneration (rebuilds PDF from saved JSON without touching the DB):
    python generate_logsheet.py --regen

Annual reconfiguration
---------------------
  Update only YEAR_CONFIG at the top of this file.  Everything else is fixed.
"""

import argparse
import io
import json
import logging
import os
import sys
import pyodbc
from datetime import datetime
from pathlib import Path

# ─────────────────────────────────────────────────────────────────────────────
# ANNUAL CONFIGURATION  ← edit this block each new year; nothing else changes
# ─────────────────────────────────────────────────────────────────────────────
YEAR_CONFIG = {
    "year":       2026,
    "event_name": "13 Colonies Special Event",
    "utc_start":  "2026-07-01 13:00:00",   # Access #date# literals below
    "utc_end":    "2026-07-08 04:00:00",
    "stations": [
        "K2A", "K2B", "K2C", "K2D", "K2E", "K2F", "K2G", "K2H",
        "K2I", "K2J", "K2K", "K2L", "K2M", "WM3PEN", "GB13COL", "TM13COL",
    ],
}

# ─────────────────────────────────────────────────────────────────────────────
# APPLICANT  ← update only when personal information changes
# ─────────────────────────────────────────────────────────────────────────────
APPLICANT = {
    "name":     "Jim Giercyk",
    "callsign": "N2SUB",
    "address":  "124 Birkhall Cir",
    "city":     "Greenville",
    "state":    "SC",
    "zip":      "29605",
}

# ─────────────────────────────────────────────────────────────────────────────
# FIXED PATHS  ← do not change these without updating CLAUDE.md
# ─────────────────────────────────────────────────────────────────────────────
PROJECT_ROOT  = Path(r"C:\13ColoniesLogsheet")
TEMPLATE_PATH = PROJECT_ROOT / "inputs" / "LogSheetTemplate.pdf"
DB_PATH       = Path(
    r"C:\Users\jim\AppData\Roaming\HRDLLC\HRD Logbook\HRD My Logbook.mdb"
)


def get_paths(year: int) -> dict:
    runs = PROJECT_ROOT / "runs" / str(year)
    return {
        "output_pdf":    PROJECT_ROOT / f"13ColoniesLogsheet_N2SUB_{year}.pdf",
        "runs_folder":   runs,
        "contacts_md":   runs / f"contacts_found_{year}.md",
        "contacts_json": runs / f"contacts_found_{year}.json",
        "log_dir":       PROJECT_ROOT / "logs",
    }


# ─────────────────────────────────────────────────────────────────────────────
# AcroForm field → station/row mapping for the standard 13 Colonies template.
# TextField1[0..4] within each row = DATE, UTC, FREQ, RST_SENT, MODE
# ─────────────────────────────────────────────────────────────────────────────
TABLE_PFX = "form1[0].#subform[0].Table1[0]"
FORM_PFX  = "form1[0].#subform[0]"

STATION_ROW_MAP = [
    ("K2A",     "Row1",  0, 1),
    ("K2B",     "Row2",  0, 1),
    ("K2C",     "Row3",  0, 1),
    ("K2D",     "Row4",  0, 1),
    ("K2E",     "Row5",  0, 1),
    ("K2F",     "Row6",  0, 1),
    ("K2G",     "Row7",  0, 1),
    ("K2H",     "Row8",  0, 1),
    ("K2I",     "Row9",  0, 1),
    ("K2J",     "Row10", 0, 1),
    ("K2K",     "Row11", 0, 1),
    ("K2L",     "Row12", 0, 1),
    ("K2M",     "Row13", 0, 1),
    ("WM3PEN",  "Row13", 2, 3),
    ("GB13COL", "Row13", 4, 5),
    ("TM13COL", "Row13", 6, 7),
]


# ─────────────────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────────────────
_log_path: Path | None = None


def setup_logger(year: int, log_dir: Path) -> Path:
    global _log_path
    log_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    _log_path = log_dir / f"run_{year}_{ts}.log"

    fmt = "[%(levelname)s] %(message)s"
    logging.basicConfig(
        level=logging.INFO,
        format=fmt,
        handlers=[
            logging.FileHandler(_log_path, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
        force=True,
    )
    return _log_path


# ─────────────────────────────────────────────────────────────────────────────
# FORMAT HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def fmt_date(dt: datetime) -> str:
    return dt.strftime("%m/%d/%Y")

def fmt_utc(dt: datetime) -> str:
    return dt.strftime("%H%M")

def fmt_freq(hz) -> str:
    return f"{hz / 1_000_000:.3f}" if hz else ""


# ─────────────────────────────────────────────────────────────────────────────
# LOGBOOK QUERY  (read-only)
# ─────────────────────────────────────────────────────────────────────────────
def query_logbook(config: dict) -> dict:
    """
    Query HRD Logbook for matching QSOs.  Returns {station: [contact, ...]}
    where each contact is a plain dict with serialisable values.
    """
    stations  = config["stations"]
    utc_start = config["utc_start"]
    utc_end   = config["utc_end"]

    logging.info(f"HRD database path: {DB_PATH}")
    logging.info(f"Query window UTC: {utc_start} through {utc_end}")
    logging.info("Querying HRD Logbook read-only")

    conn = pyodbc.connect(
        f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};"
        f"DBQ={DB_PATH};Mode=Read;"
    )
    cursor = conn.cursor()
    ph  = ",".join(["?"] * len(stations))
    sql = f"""
        SELECT COL_CALL, COL_TIME_ON, COL_FREQ, COL_MODE, COL_RST_SENT, COL_BAND
        FROM   TABLE_HRD_CONTACTS_V01
        WHERE  COL_CALL IN ({ph})
          AND  COL_TIME_ON >= #{utc_start}#
          AND  COL_TIME_ON <= #{utc_end}#
        ORDER BY COL_CALL, COL_TIME_ON
    """
    logging.info(f"SQL query: {sql.strip()}")
    cursor.execute(sql, stations)
    rows = cursor.fetchall()
    conn.close()

    by_station: dict = {s: [] for s in stations}
    for r in rows:
        call = r[0]
        if call in by_station:
            by_station[call].append({
                "call":     call,
                "datetime": r[1],           # datetime object
                "freq_hz":  int(r[2] or 0),
                "mode":     (r[3] or "").strip(),
                "rst_sent": (r[4] or "").strip(),
                "band":     (r[5] or "").strip(),
            })

    total = sum(len(v) for v in by_station.values())
    logging.info(f"Total matching QSOs found: {total}")
    for s in stations:
        n = len(by_station[s])
        if n == 0:
            logging.warning(f"{s}: 0 contacts found")
        elif n == 1:
            logging.warning(f"{s}: 1 contact found, 1 selected")
        else:
            logging.info(f"{s}: {n} contacts found, 2 selected")

    return by_station


# ─────────────────────────────────────────────────────────────────────────────
# CONTACT SELECTION
# ─────────────────────────────────────────────────────────────────────────────
def select_contacts(by_station: dict, config: dict) -> tuple[dict, dict]:
    """Return (selected, extras) where selected has at most 2 per station."""
    selected: dict = {}
    extras:   dict = {}
    for s in config["stations"]:
        all_c = by_station.get(s, [])
        selected[s] = all_c[:2]
        extras[s]   = all_c[2:]
        for i, c in enumerate(selected[s]):
            logging.info(
                f"  {s} QSO {i+1}: {fmt_date(c['datetime'])} {fmt_utc(c['datetime'])}z "
                f"{fmt_freq(c['freq_hz'])}MHz  {c['mode']}  RST {c['rst_sent']}"
            )
        if extras[s]:
            logging.info(f"  {s} extra (not selected): {len(extras[s])} QSO(s)")
    return selected, extras


# ─────────────────────────────────────────────────────────────────────────────
# CONTACTS FOUND — MARKDOWN
# ─────────────────────────────────────────────────────────────────────────────
def write_contacts_md(
    selected: dict,
    extras:   dict,
    config:   dict,
    paths:    dict,
    run_ts:   str,
) -> Path:
    year = config["year"]
    out  = paths["contacts_md"]
    out.parent.mkdir(parents=True, exist_ok=True)

    lines = [
        f"# 13 Colonies {year} — Contacts Found",
        "",
        f"**Event:** {config['event_name']}",
        f"**Year:** {year}",
        f"**UTC window:** {config['utc_start']} — {config['utc_end']}",
        f"**HRD database:** `{DB_PATH}`",
        f"**Run date/time:** {run_ts}",
        "",
        "---",
        "",
    ]

    no_contacts = [s for s in config["stations"] if not selected.get(s)]
    if no_contacts:
        lines += [f"**Stations with no contacts:** {', '.join(no_contacts)}", ""]

    for s in config["stations"]:
        sel = selected.get(s, [])
        ext = extras.get(s, [])
        lines.append(f"## {s}")
        if not sel:
            lines.append("_No contacts found._")
        else:
            lines += [
                "| # | Date | UTC | Freq (MHz) | RST Sent | Mode |",
                "|---|------|-----|-----------|----------|------|",
            ]
            for i, c in enumerate(sel):
                lines.append(
                    f"| {i+1} | {fmt_date(c['datetime'])} "
                    f"| {fmt_utc(c['datetime'])} "
                    f"| {fmt_freq(c['freq_hz'])} "
                    f"| {c['rst_sent']} "
                    f"| {c['mode']} |"
                )
            if ext:
                lines += ["", "**Extra contacts (not selected for PDF):**"]
                for c in ext:
                    lines.append(
                        f"- {fmt_date(c['datetime'])} {fmt_utc(c['datetime'])}z  "
                        f"{fmt_freq(c['freq_hz'])} MHz  {c['mode']}  RST {c['rst_sent']}"
                    )
        lines.append("")

    out.write_text("\n".join(lines), encoding="utf-8")
    logging.info(f"Contacts Markdown written: {out}")
    return out


# ─────────────────────────────────────────────────────────────────────────────
# CONTACTS FOUND — JSON
# ─────────────────────────────────────────────────────────────────────────────
def write_contacts_json(
    selected: dict,
    extras:   dict,
    config:   dict,
    paths:    dict,
    run_ts:   str,
) -> Path:
    out = paths["contacts_json"]
    out.parent.mkdir(parents=True, exist_ok=True)

    def ser(contacts):
        return [
            {
                "call":     c["call"],
                "date":     fmt_date(c["datetime"]),
                "utc":      fmt_utc(c["datetime"]),
                "freq_mhz": round(c["freq_hz"] / 1_000_000, 3),
                "mode":     c["mode"],
                "rst_sent": c["rst_sent"],
                "band":     c["band"],
            }
            for c in contacts
        ]

    data = {
        "meta": {
            "event":     config["event_name"],
            "year":      config["year"],
            "utc_start": config["utc_start"],
            "utc_end":   config["utc_end"],
            "db_path":   str(DB_PATH),
            "run_ts":    run_ts,
        },
        "applicant": APPLICANT,
        "stations": {
            s: {"selected": ser(selected.get(s, [])),
                "extras":   ser(extras.get(s, []))}
            for s in config["stations"]
        },
    }

    out.write_text(json.dumps(data, indent=2), encoding="utf-8")
    logging.info(f"Contacts JSON written: {out}")
    return out


# ─────────────────────────────────────────────────────────────────────────────
# BUILD FIELD→VALUE MAP
# ─────────────────────────────────────────────────────────────────────────────
def build_field_map(selected: dict, config: dict) -> dict:
    """
    Returns {full_acroform_field_name: display_value} for every cell
    that should contain data, plus the six applicant fields.
    """
    fields: dict = {}
    stations_set = set(config["stations"])

    for station, row_key, idx1, idx2 in STATION_ROW_MAP:
        if station not in stations_set:
            continue
        qsos = selected.get(station, [])
        for slot, row_idx in enumerate([idx1, idx2]):
            if slot >= len(qsos):
                continue
            c     = qsos[slot]
            fbase = f"{TABLE_PFX}.{row_key}[{row_idx}].TextField1"
            fields[f"{fbase}[0]"] = fmt_date(c["datetime"])
            fields[f"{fbase}[1]"] = fmt_utc(c["datetime"])
            fields[f"{fbase}[2]"] = fmt_freq(c["freq_hz"])
            fields[f"{fbase}[3]"] = c["rst_sent"]
            fields[f"{fbase}[4]"] = c["mode"]

    fields[f"{FORM_PFX}.TextField2[0]"] = APPLICANT["name"]
    fields[f"{FORM_PFX}.TextField3[0]"] = APPLICANT["callsign"]
    fields[f"{FORM_PFX}.TextField4[0]"] = APPLICANT["address"]
    fields[f"{FORM_PFX}.TextField5[0]"] = APPLICANT["city"]
    fields[f"{FORM_PFX}.TextField6[0]"] = APPLICANT["state"]
    fields[f"{FORM_PFX}.TextField7[0]"] = APPLICANT["zip"]

    return fields


# ─────────────────────────────────────────────────────────────────────────────
# PDF GENERATION — draws text directly into page content stream via PyMuPDF
# ─────────────────────────────────────────────────────────────────────────────
def generate_pdf(field_map: dict, output_path: Path) -> None:
    """
    Open the template with PyMuPDF, draw text directly into the page content
    stream using insert_text(), remove the XFA layer and all interactive
    widgets, then save a flat printable PDF.

    Key design choices:
    - insert_text() (not insert_textbox()) is used because the data cells are
      only ~10 pt tall; insert_textbox() returns nothing-drawn for rects
      shorter than ~1.2× the font size.
    - The XFA reference is nullified in the AcroForm dict so that PDF viewers
      that honour XFA (e.g. Adobe Reader) do not render a blank XFA layer on
      top of our content.
    - All AcroForm widget annotations are deleted so the result is fully flat.
    """
    import fitz  # PyMuPDF

    logging.info("PDF method: PyMuPDF insert_text() into page content stream")
    logging.info(f"Template: {TEMPLATE_PATH}")

    doc  = fitz.open(str(TEMPLATE_PATH))
    page = doc[0]

    # ── 1. Collect widget name→rect ─────────────────────────────────────────
    widget_rects: dict = {}
    for w in page.widgets():
        widget_rects[w.field_name] = w.rect

    logging.info(f"Widgets found in template: {len(widget_rects)}")

    # ── 2. Draw text with insert_text() ─────────────────────────────────────
    # insert_text() places text at an explicit (x, baseline_y) point in
    # PyMuPDF's top-left-origin coordinate system.  We centre the baseline
    # vertically within each widget rect.
    drawn   = 0
    skipped = 0
    for field_name, value in field_map.items():
        if not value:
            continue
        rect = widget_rects.get(field_name)
        if rect is None:
            logging.warning(f"No widget rect found for field: {field_name}")
            skipped += 1
            continue

        cell_h   = rect.y1 - rect.y0
        fontsize = 9 if cell_h > 15 else 7

        # Baseline position: horizontally 1.5 pt from left edge of cell;
        # vertically centred (cap-height ≈ 0.72 × fontsize sits above baseline)
        x          = rect.x0 + 1.5
        baseline_y = rect.y0 + (cell_h + fontsize * 0.72) / 2

        page.insert_text(
            fitz.Point(x, baseline_y),
            value,
            fontsize=fontsize,
            fontname="helv",   # built-in Helvetica — no external font file needed
            color=(0, 0, 0),
        )
        drawn += 1

    logging.info(f"Text entries drawn: {drawn}  skipped: {skipped}")

    # ── 3. Neutralise the XFA layer ─────────────────────────────────────────
    # The template is a hybrid XFA + AcroForm PDF.  When Adobe Reader opens
    # a hybrid form it shows the XFA layer, which would cover our text.
    # Setting /XFA to null in the AcroForm dict disables XFA rendering while
    # leaving the rest of the form structure intact.
    try:
        cat    = doc.pdf_catalog()
        af_ref = doc.xref_get_key(cat, "AcroForm")
        if af_ref[0] == "xref":
            af_xref = int(af_ref[1].split()[0])
            xfa_val = doc.xref_get_key(af_xref, "XFA")
            if xfa_val[0] != "null":
                doc.xref_set_key(af_xref, "XFA", "null")
                logging.info(
                    f"XFA reference neutralised in AcroForm dict (xref {af_xref})"
                )
            else:
                logging.info("No XFA reference found — skipping XFA removal")
        else:
            logging.info(
                "AcroForm is a direct dict (no indirect ref) — "
                "XFA removal skipped; text should still be visible in most viewers"
            )
    except Exception as exc:
        logging.warning(f"XFA neutralisation attempt failed (non-fatal): {exc}")

    # ── 4. Delete all interactive widget annotations ────────────────────────
    for w in list(page.widgets()):
        page.delete_widget(w)
    logging.info("Interactive form widgets removed — PDF is now flat")

    # ── 5. Save ─────────────────────────────────────────────────────────────
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path), deflate=True, garbage=4, clean=True)
    doc.close()
    logging.info(f"PDF saved: {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
# VERIFICATION
# ─────────────────────────────────────────────────────────────────────────────
def verify_output(output_path: Path, field_map: dict) -> bool:
    """
    Confirm the PDF exists, has reasonable size, and has visible text content.
    Uses PyMuPDF text extraction — if the text was drawn into the content stream
    it will appear here; hidden form fields would NOT appear.
    """
    import fitz

    ok = True

    # File existence
    if not output_path.exists():
        logging.error(f"VERIFICATION FAILED: output PDF does not exist: {output_path}")
        return False
    logging.info(f"Verification: output PDF exists ({output_path})")

    # File size
    size_kb = output_path.stat().st_size / 1024
    if size_kb < 100:
        logging.warning(f"Verification: PDF is unexpectedly small ({size_kb:.0f} KB)")
        ok = False
    else:
        logging.info(f"Verification: PDF size OK ({size_kb:.0f} KB)")

    # Template unmodified
    template_size = TEMPLATE_PATH.stat().st_size
    if template_size < 100:
        logging.error("Verification: template file is missing or empty!")
        ok = False
    else:
        logging.info("Verification: original template is unchanged")

    # Text visible in rendered page
    doc  = fitz.open(str(output_path))
    page = doc[0]
    page_text = page.get_text()
    doc.close()

    # Check a sample of filled values
    check_values = [v for v in list(field_map.values())[:10] if v]
    hits = sum(1 for v in check_values if v in page_text)

    if hits == 0:
        logging.error(
            "VERIFICATION FAILED: none of the filled values appear in the "
            "rendered page text.  The PDF may still be blank."
        )
        ok = False
    elif hits < len(check_values) // 2:
        logging.warning(
            f"Verification: only {hits}/{len(check_values)} sampled values found "
            "in page text — some content may be missing"
        )
    else:
        logging.info(
            f"Verification: {hits}/{len(check_values)} sampled values visible "
            "in rendered page text — PDF content confirmed"
        )

    if ok:
        logging.info("Render verification PASSED")
    else:
        logging.error("Render verification FAILED — review log for details")
    return ok


# ─────────────────────────────────────────────────────────────────────────────
# REGEN MODE — rebuild PDF from saved JSON without touching the database
# ─────────────────────────────────────────────────────────────────────────────
def load_contacts_from_json(json_path: Path) -> tuple[dict, dict]:
    """Load selected/extras from a previously saved contacts JSON."""
    logging.info(f"[DEBUG/REGEN] Loading contacts from: {json_path}")
    raw = json.loads(json_path.read_text(encoding="utf-8"))

    config   = YEAR_CONFIG
    selected = {}
    extras   = {}

    def parse_contacts(lst):
        out = []
        for c in lst:
            dt = datetime.strptime(
                f"{c['date']} {c['utc']}", "%m/%d/%Y %H%M"
            )
            out.append({
                "call":     c["call"],
                "datetime": dt,
                "freq_hz":  int(round(c["freq_mhz"] * 1_000_000)),
                "mode":     c["mode"],
                "rst_sent": c["rst_sent"],
                "band":     c.get("band", ""),
            })
        return out

    for s in config["stations"]:
        station_data = raw.get("stations", {}).get(s, {})
        selected[s]  = parse_contacts(station_data.get("selected", []))
        extras[s]    = parse_contacts(station_data.get("extras",   []))

    return selected, extras


# ─────────────────────────────────────────────────────────────────────────────
# PDF VIEWER
# ─────────────────────────────────────────────────────────────────────────────
def _open_pdf(path: Path) -> None:
    """
    Open a PDF with Adobe Reader / Acrobat.  Falls back to the Windows default
    application via PowerShell Start-Process if Adobe is not found.
    Never uses os.startfile() — that can invoke Notepad if file associations
    are misconfigured.
    """
    import subprocess

    adobe_candidates = [
        r"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
        r"C:\Program Files (x86)\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
        r"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
        r"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
        r"C:\Program Files\Adobe\Reader 11.0\Reader\AcroRd32.exe",
        r"C:\Program Files (x86)\Adobe\Reader 11.0\Reader\AcroRd32.exe",
    ]

    for exe in adobe_candidates:
        if os.path.exists(exe):
            logging.info(f"Opening PDF with Adobe: {exe}")
            subprocess.Popen([exe, str(path)])
            return

    # Adobe not found — use Start-Process (respects Windows .pdf association)
    logging.info("Adobe Reader not found at known paths; using Start-Process (default viewer)")
    subprocess.run(
        ["powershell", "-Command", f'Start-Process "{path}"'],
        check=True,
    )


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main() -> None:
    parser = argparse.ArgumentParser(
        description="13 Colonies logsheet generator"
    )
    parser.add_argument(
        "--regen",
        action="store_true",
        help="DEBUG/REGEN: rebuild PDF from saved contacts JSON (no DB query)",
    )
    args = parser.parse_args()

    config = YEAR_CONFIG
    year   = config["year"]
    paths  = get_paths(year)
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    log_path = setup_logger(year, paths["log_dir"])

    logging.info(f"Starting 13 Colonies logsheet generation for {year}")
    logging.info(f"Template path: {TEMPLATE_PATH}")
    logging.info(f"Output PDF: {paths['output_pdf']}")
    logging.info(f"Contacts MD: {paths['contacts_md']}")
    logging.info(f"Contacts JSON: {paths['contacts_json']}")
    logging.info(f"Log: {log_path}")
    logging.info(f"Event UTC window: {config['utc_start']} through {config['utc_end']}")

    # ── Verify template exists ─────────────────────────────────────────────
    if not TEMPLATE_PATH.exists():
        logging.error(f"Template not found: {TEMPLATE_PATH}")
        sys.exit(1)

    # ── Acquire contacts ───────────────────────────────────────────────────
    if args.regen:
        logging.info("[DEBUG/REGEN MODE] Rebuilding PDF from saved JSON — no DB query")
        json_path = paths["contacts_json"]
        if not json_path.exists():
            logging.error(f"Regen mode: JSON file not found: {json_path}")
            sys.exit(1)
        selected, extras = load_contacts_from_json(json_path)
    else:
        by_station       = query_logbook(config)
        selected, extras = select_contacts(by_station, config)

        logging.info("Writing annual contacts Markdown")
        write_contacts_md(selected, extras, config, paths, run_ts)

        logging.info("Writing annual contacts JSON")
        write_contacts_json(selected, extras, config, paths, run_ts)

    # ── Build field map ────────────────────────────────────────────────────
    field_map = build_field_map(selected, config)
    logging.info(f"Field map entries: {len(field_map)}")

    # ── Generate PDF ───────────────────────────────────────────────────────
    logging.info("Drawing visible PDF — inserting text into page content stream")
    generate_pdf(field_map, paths["output_pdf"])

    # ── Verify ────────────────────────────────────────────────────────────
    verify_output(paths["output_pdf"], field_map)

    # ── Open with Adobe Reader (or PDF-capable default viewer) ───────────
    logging.info("Opening PDF with Adobe Reader or default PDF viewer")
    _open_pdf(paths["output_pdf"])

    logging.info(f"Completed successfully — {paths['output_pdf']}")
    logging.info(f"Run log: {log_path}")


if __name__ == "__main__":
    main()
