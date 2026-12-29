"""Local persistence; each saved comparison owns its own review decisions."""
import json
from pathlib import Path
import sqlite3
from datetime import datetime, timezone
import uuid

DEFAULT_DB = Path(__file__).parent / 'data' / 'reviews.sqlite3'


def connect(path=DEFAULT_DB):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(path)
    con.execute('CREATE TABLE IF NOT EXISTS comparisons (id TEXT PRIMARY KEY, name TEXT NOT NULL, created TEXT NOT NULL, payload TEXT NOT NULL, reviews TEXT NOT NULL)')
    return con


def save(name, result, reviews, comparison_id=None, path=DEFAULT_DB):
    ident = comparison_id or uuid.uuid4().hex
    with connect(path) as con:
        con.execute('INSERT INTO comparisons VALUES (?, ?, ?, ?, ?) ON CONFLICT(id) DO UPDATE SET name=excluded.name, payload=excluded.payload, reviews=excluded.reviews',
                    (ident, name, datetime.now(timezone.utc).isoformat(), json.dumps(result), json.dumps(reviews)))
    return ident


def history(path=DEFAULT_DB):
    with connect(path) as con:
        return con.execute('SELECT id, name, created FROM comparisons ORDER BY created DESC').fetchall()


def load(ident, path=DEFAULT_DB):
    with connect(path) as con:
        row = con.execute('SELECT name, payload, reviews FROM comparisons WHERE id=?', (ident,)).fetchone()
    if row is None:
        raise ValueError('Saved comparison no longer exists.')
    return row[0], json.loads(row[1]), json.loads(row[2])
