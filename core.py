"""Deterministic schedule comparisons; source values are never replaced by guesses."""
from __future__ import annotations

from dataclasses import dataclass, asdict
from decimal import Decimal, InvalidOperation
from io import BytesIO
import math
import re

import pandas as pd


UNITS = {
    'W': ('power', '1'), 'kW': ('power', '1000'), 'MW': ('power', '1000000'),
    'mW': ('power', '.001'),
    'Pa': ('pressure', '1'), 'kPa': ('pressure', '1000'), 'bar': ('pressure', '100000'),
    'm3/h': ('flow', '1'), 'm³/h': ('flow', '1'), 'l/s': ('flow', '3.6'),
    'm': ('length', '1'), 'mm': ('length', '.001'), 'cm': ('length', '.01'),
}


def normalize_unit(unit):
    unit = unit.strip()
    if unit in UNITS:
        return unit
    # mW (milli) and MW (mega) cannot safely be case-folded.
    if unit.lower() == 'mw':
        return unit
    return next((known for known in UNITS if known.lower() == unit.lower()), unit)


NUMBER = re.compile(r'^([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(.*?)$')
CHANGE_COLUMNS = ['id', 'kind', 'tag', 'attribute', 'old_value', 'new_value',
                  'old_source', 'new_source', 'old_row', 'new_row', 'note']
ISSUE_COLUMNS = ['side', 'row', 'tag', 'issue']


def clean(value):
    if value is None or pd.isna(value):
        return ''
    return str(value).strip()


def normalize_tag(value):
    return clean(value).upper()


def column_key(value):
    return re.sub(r'[^a-z0-9]', '', str(value).lower())


def read_table(data: bytes, filename: str, sheet=0) -> pd.DataFrame:
    """Preserve literal strings such as NA; reject ambiguous duplicate headings."""
    if filename.lower().endswith('.csv'):
        import csv
        import io
        text = data.decode('utf-8-sig')
        records = list(csv.reader(io.StringIO(text), strict=True))
        header = records[0] if records else []
        rows = []
        for number, row in enumerate(records[1:], start=2):
            if row and len(row) != len(header):
                raise ValueError(f'Table row {number} has {len(row)} cells; expected {len(header)}.')
            rows.append(row or [''] * len(header))
        frame = pd.DataFrame(rows, columns=header)
    elif filename.lower().endswith('.xlsx'):
        from openpyxl import load_workbook
        workbook = load_workbook(BytesIO(data), read_only=True, data_only=False)
        try:
            worksheet = workbook.worksheets[sheet] if isinstance(sheet, int) else workbook[sheet]
            if worksheet.max_row > 100_001:
                raise ValueError('This local version supports at most 100,000 rows per schedule.')
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.data_type == 'f':
                        raise ValueError(f'Formula at {cell.coordinate}: convert formulas to calculated values or export a values-only CSV before importing.')
                    if cell.data_type == 'e':
                        raise ValueError(f'Excel error at {cell.coordinate}: fix the error before importing.')
        finally:
            workbook.close()
        raw = pd.read_excel(BytesIO(data), sheet_name=sheet, header=None, dtype=str, keep_default_na=False)
        if raw.empty:
            raise ValueError('The worksheet is empty.')
        header = raw.iloc[0].tolist()
        frame = raw.iloc[1:].reset_index(drop=True)
        frame.columns = header
    else:
        raise ValueError('Use a UTF-8 CSV or an .xlsx workbook.')
    names = [clean(x) for x in header]
    if not names or any(not x for x in names) or len(set(names)) != len(names):
        raise ValueError('Column headings must be nonempty and unique after trimming spaces.')
    if len(frame.columns) != len(names):
        raise ValueError('The header does not match the data columns.')
    frame.columns = names
    if frame.empty:
        raise ValueError('The schedule has no equipment rows.')
    if len(frame) > 100_000:
        raise ValueError('This local version supports at most 100,000 rows per schedule.')
    return frame


def tag_guess(columns):
    for col in columns:
        if column_key(col) in {'tag', 'equipmenttag', 'assettag', 'equipmentid', 'assetid'}:
            return col
    return columns[0]


def mapping_guess(old_columns, new_columns):
    aliases = {'equipmenttype': 'type', 'motorpower': 'power', 'designflow': 'flow', 'area': 'location'}
    def key(col):
        k = column_key(col)
        return aliases.get(k, k)
    return {old: next((new for new in new_columns if key(old) == key(new)), None) for old in old_columns}


def quantity(value, default_unit=''):
    text = clean(value)
    match = NUMBER.fullmatch(text)
    if not match:
        return None
    try:
        number = Decimal(match[1])
    except InvalidOperation:
        return None
    if not number.is_finite():
        return None
    unit = normalize_unit(match[2] or default_unit)
    if not unit:
        return number, 'unitless'
    if unit not in UNITS:
        return None
    dimension, scale = UNITS[unit]
    return number * Decimal(scale), dimension


def equivalent(a, b, old_unit='', new_unit='', relative_tolerance=0.0, absolute_tolerance=0.0):
    # Units are part of the meaning, including when supplied separately by the user.
    qa, qb = quantity(a, old_unit), quantity(b, new_unit)
    if qa is not None and qb is not None:
        if qa[1] != qb[1]:
            return False
        diff = abs(qa[0] - qb[0])
        limit = max(Decimal(str(absolute_tolerance)), Decimal(str(relative_tolerance)) * max(abs(qa[0]), abs(qb[0])))
        return diff <= limit
    if clean(a) != clean(b):
        return False
    return not (clean(a) and old_unit.strip().lower() != new_unit.strip().lower())


@dataclass
class Field:
    old: str
    new: str
    old_unit: str = ''
    new_unit: str = ''


def compare(old, new, old_tag, new_tag, fields, old_source='Revision A', new_source='Revision B',
            relative_tolerance=0.0, absolute_tolerance=0.0):
    if old_tag not in old or new_tag not in new:
        raise ValueError('Choose a valid equipment tag column for both revisions.')
    if not fields:
        raise ValueError('Map at least one attribute.')
    if len({f.old for f in fields}) != len(fields) or len({f.new for f in fields}) != len(fields):
        raise ValueError('Attribute mapping must be one-to-one.')
    if any(f.old not in old or f.new not in new or f.old == old_tag or f.new == new_tag for f in fields):
        raise ValueError('Attributes must exist and cannot be the tag column.')
    if any(not math.isfinite(x) or x < 0 for x in (relative_tolerance, absolute_tolerance)):
        raise ValueError('Tolerances must be finite and nonnegative.')
    for f in fields:
        for unit in (f.old_unit, f.new_unit):
            if unit and normalize_unit(unit) not in UNITS:
                raise ValueError(f'Unsupported default unit: {unit}')

    issues = []
    def index(frame, tag_col, side):
        records = {}
        for pos, (_, row) in enumerate(frame.iterrows(), start=2):
            tag = normalize_tag(row[tag_col])
            if not tag:
                issues.append(dict(side=side, row=pos, tag='', issue='Missing equipment tag; row excluded.'))
            else:
                records.setdefault(tag, []).append((pos, row))
        for tag, rows in records.items():
            if len(rows) > 1:
                for pos, _ in rows:
                    issues.append(dict(side=side, row=pos, tag=tag, issue='Duplicate normalized tag; equipment excluded on both sides.'))
        return records

    ai, bi = index(old, old_tag, 'A'), index(new, new_tag, 'B')
    blocked = {t for t, rows in ai.items() if len(rows) > 1} | {t for t, rows in bi.items() if len(rows) > 1}
    a = {t: rows[0] for t, rows in ai.items() if t not in blocked}
    b = {t: rows[0] for t, rows in bi.items() if t not in blocked}
    changes = []
    def emit(kind, tag, attr='', av='', bv='', ar=None, br=None, note=''):
        changes.append(dict(id=f'C{len(changes)+1:05d}', kind=kind, tag=tag, attribute=attr,
                            old_value=clean(av), new_value=clean(bv), old_source=old_source,
                            new_source=new_source, old_row=ar, new_row=br, note=note))

    for tag in sorted(a.keys() | b.keys()):
        if tag not in a:
            emit('Added', tag, br=b[tag][0], note='Equipment appears only in revision B.')
        elif tag not in b:
            emit('Removed', tag, ar=a[tag][0], note='Equipment appears only in revision A.')
        else:
            ar, av = a[tag]
            br, bv = b[tag]
            for f in fields:
                x, y = av[f.old], bv[f.new]
                if not equivalent(x, y, f.old_unit, f.new_unit, relative_tolerance, absolute_tolerance):
                    qx, qy = quantity(x, f.old_unit), quantity(y, f.new_unit)
                    note = ''
                    if qx and qy and qx[1] != qy[1]:
                        note = 'Unit dimensions differ, or one numeric value lacks a unit.'
                    elif not clean(x) or not clean(y):
                        note = 'A value was filled in or cleared.'
                    emit('Modified', tag, f.old, x, y, ar, br, note)
    return {
        'changes': changes, 'issues': issues,
        'summary': {'old_rows': len(old), 'new_rows': len(new), 'matched_equipment': len(a.keys() & b.keys()),
                    'excluded_tags': len(blocked), 'added': sum(x['kind'] == 'Added' for x in changes),
                    'removed': sum(x['kind'] == 'Removed' for x in changes),
                    'modified_fields': sum(x['kind'] == 'Modified' for x in changes)},
        'settings': {'old_tag': old_tag, 'new_tag': new_tag, 'fields': [asdict(f) for f in fields],
                     'old_source': old_source, 'new_source': new_source,
                     'relative_tolerance': relative_tolerance, 'absolute_tolerance': absolute_tolerance},
        'old_records': old.to_dict('records'), 'new_records': new.to_dict('records'),
    }


def export_excel(result, reviews=None):
    """Export source snapshots and results as literal text, never spreadsheet formulas."""
    buffer = BytesIO()
    changes = pd.DataFrame(result['changes'], columns=CHANGE_COLUMNS)
    reviews = reviews or {}
    changes['review_status'] = [reviews.get(x, {}).get('status', 'Unreviewed') for x in changes['id']]
    changes['review_note'] = [reviews.get(x, {}).get('note', '') for x in changes['id']]
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        tables = {'Summary': pd.DataFrame([result['summary']]), 'Changes': changes,
                  'Validation': pd.DataFrame(result['issues'], columns=ISSUE_COLUMNS),
                  'Revision A': pd.DataFrame(result['old_records']), 'Revision B': pd.DataFrame(result['new_records']),
                  'Mapping': pd.DataFrame(result['settings']['fields'])}
        tables['Settings'] = pd.DataFrame([{
            k: v for k, v in result['settings'].items() if k != 'fields'
        }])
        for name, frame in tables.items():
            frame.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = 'A2'
            ws.auto_filter.ref = ws.dimensions
            for row in ws:
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.data_type = 's'
            for i, col in enumerate(ws.columns, start=1):
                ws.column_dimensions[get_column_letter(i)].width = min(65, max(14, max(len(str(c.value or '')) for c in col) + 2))
    return buffer.getvalue()
