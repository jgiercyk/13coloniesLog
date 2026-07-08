# 13 Colonies Logsheet — Quick Start

## Every year: change three things in `generate_logsheet.py`

```python
YEAR_CONFIG = {
    "year":      2027,                   # ← new year
    "utc_start": "2027-07-01 13:00:00",  # ← event opens (check 13colonies.com)
    "utc_end":   "2027-07-08 04:00:00",  # ← event closes
    "stations":  [ ... ],                # ← leave unchanged unless organisers change it
}
```

Nothing else needs editing.

## Run it

```powershell
cd C:\13ColoniesLogsheet
python generate_logsheet.py
```

The script queries your HRD Logbook, fills the PDF, verifies it looks right,
and opens it automatically.

Output: `13ColoniesLogsheet_N2SUB_<YEAR>.pdf` in this folder.

## If the PDF looks blank

The XFA neutralisation may have failed.  Check the log in `logs\` and see
CLAUDE.md → Verification for what to look for.

## Rebuild without hitting the database

```powershell
python generate_logsheet.py --regen
```

Uses the saved `runs\<YEAR>\contacts_found_<YEAR>.json` instead of querying HRD.
Useful if the DB is unavailable or you just want to re-render.
