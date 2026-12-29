# Equipment Review

A local app for comparing engineering equipment schedules across revisions. Upload CSV or Excel files, map columns, and review additions, removals, and specification changes with source row references.

## Features

- CSV and XLSX uploads with worksheet selection and column mapping
- Unit conversion and configurable numeric tolerances
- Missing/duplicate tag validation; ambiguous equipment is excluded
- Review decisions, notes, filters, and saved SQLite comparisons
- Excel reports with source snapshots, settings, and review notes
- No API keys or external data processing

## Run

Requires Python 3.11+.

```bash
python -m venv .venv
# Activate: .venv\Scripts\activate (Windows), or source .venv/bin/activate (macOS/Linux)
python -m pip install -r requirements.txt
python -m streamlit run app.py --server.address 127.0.0.1
```

Windows also includes `run.ps1`. Try **Sample project -> Compare revisions**: expect one addition, one removal, and two modified fields.

## Test

```bash
python -m pytest -q
```

Tests cover comparisons, units, malformed data, Excel import/export, persistence, review workflows, and a 10,000-equipment case. GitHub Actions runs the suite on Linux and Windows.

## Rules and limits

Tags are trimmed and case-normalized; punctuation and leading zeros are preserved. Matching is exact. Only mapped attributes are compared. Duplicate tags are excluded on both sides. Text attributes are case-sensitive after trimming.

Supported quantities: W, kW, MW, mW; Pa, kPa, bar; m3/h, m³/h, L/s; m, mm, cm. **mW and MW are distinct.** Explicit cell units override defaults for bare numeric values. Absolute tolerances use W, Pa, m3/h, or m. Unsupported units compare literally.

Use UTF-8 CSV or XLSX with unique headings in the first row. Formula and Excel error cells are rejected: provide calculated values or a values-only CSV. Store equipment identifiers as text in Excel; numeric display formatting is not preserved. The app supports 20 MB uploads and 100,000 rows per schedule. CSV source references use logical table rows, including blank rows.

Saved comparisons include source snapshots in `data/reviews.sqlite3`; keep that database private. Apply review decisions before saving/exporting. This is a local review tool, not a multi-user audit system or an engineering safety certification. PDF extraction and cross-document contradiction detection are future work.

## Inspiration

Inspired by [Operon](https://www.operonsolutions.com/en)'s work on industrial engineering documents, Equipment Review focuses on comparing equipment schedules across revisions.
