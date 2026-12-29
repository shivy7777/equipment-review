# Validation

December 28, 2026: **50 tests passed, zero skipped** on Windows with Python 3.12.10, pandas 3.1.2, Streamlit 1.68.0, openpyxl 3.1.5, and pytest 9.2.0.

Coverage includes unit conversions and prefix case, tolerances, duplicate/missing tags, malformed CSV and headers, source row references, worksheet selection, Excel formula/error rejection, literal formula-like text in exports, empty reports, source snapshots, saved reviews, SQLite comparison isolation, randomized unit symmetry, and a 10,000-equipment comparison with 100 planted changes.

Streamlit AppTest exercises the demo, editing review notes/statuses, filtering findings, preparing an Excel export, saving/reopening, and clearing old review/export state when a new comparison runs.

The expanded tests exposed three issues fixed before publication: uncached formulas and Excel errors being interpreted as blank values, and case folding that conflated mW with MW.

Run `python -m pytest -q` after installing requirements. GitHub Actions is configured for Python 3.12 on Linux and Windows; local results do not imply those remote jobs have already passed. No manual browser visual inspection of the app was performed.
