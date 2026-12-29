"""Regression cases for real spreadsheets, comparison symmetry and review state."""
from io import BytesIO
from pathlib import Path
import random
import sys
from time import perf_counter

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from core import Field, compare, equivalent, export_excel, read_table
import storage


def schedule(tags, powers):
    return pd.DataFrame({'tag': tags, 'power': powers})


def workbook_bytes(rows, title='Equipment'):
    wb = Workbook()
    wb.active.title = title
    for row in rows:
        wb.active.append(row)
    stream = BytesIO()
    wb.save(stream)
    return stream.getvalue()


def test_excel_uncalculated_formula_does_not_become_blank():
    data = workbook_bytes([['tag','power'], ['P-1','=5*1000']])
    with pytest.raises(ValueError, match='formula|Formula'):
        read_table(data, 'formula.xlsx')


def test_excel_error_is_not_silently_missing():
    data = workbook_bytes([['tag','power'], ['P-1','#DIV/0!']])
    with pytest.raises(ValueError, match='error|Error'):
        read_table(data, 'error.xlsx')


def test_milliwatts_and_megawatts_are_distinct():
    assert equivalent('1 mW', '0.001 W')
    assert equivalent('1 MW', '1000000 W')
    assert not equivalent('1 mW', '1 MW')


def test_explicit_units_override_conflicting_defaults():
    assert equivalent('5 kW','5000 W','m','bar')


def test_identical_csv_reordered_rows_and_columns():
    original = read_table(b'tag,power,type\n001,1 kW,Pump\n002,2000 W,Fan\n', 'a.csv')
    revised = original.iloc[::-1][['type','tag','power']]
    result = compare(original,revised,'tag','tag',[Field('power','power'),Field('type','type')])
    assert result['changes'] == []
    assert result['summary']['matched_equipment'] == 2


def test_multiple_changes_and_blank_values_have_source_rows():
    a = read_table(b'tag,power,type\nA,,Pump\nB,1,Fan\n', 'old.csv')
    b = read_table(b'tag,power,type\nB,,Pump\nA,2,Pump\n', 'new.csv')
    result = compare(a,b,'tag','tag',[Field('power','power'),Field('type','type')])
    assert [(c['tag'],c['attribute'],c['old_row'],c['new_row']) for c in result['changes']] == [('A','power',2,3),('B','power',3,2),('B','type',3,2)]


@pytest.mark.parametrize('tolerance', [-1,float('nan'),float('inf')])
def test_invalid_tolerances_rejected(tolerance):
    a = schedule(['A'],['1'])
    with pytest.raises(ValueError, match='Tolerances'):
        compare(a,a,'tag','tag',[Field('power','power')],relative_tolerance=tolerance)


@pytest.mark.parametrize('header', ['tag,tag','tag, tag ','tag,'])
def test_ambiguous_headers(header):
    with pytest.raises(ValueError, match='headings'):
        read_table((header+'\nA,1\n').encode(),'a.csv')


def test_excel_sheet_by_name_and_index_agree():
    data = workbook_bytes([['tag','power'],['001','NA'],['002',None]])
    assert read_table(data,'a.xlsx',0).equals(read_table(data,'a.xlsx','Equipment'))
    assert read_table(data,'a.xlsx').iloc[0].tolist() == ['001','NA']


def test_csv_quoted_newlines_and_commas_are_single_table_rows():
    table = read_table(b'tag,description\nA,"Pump, primary\nsecond line"\nB,"normal"\n', 'a.csv')
    assert len(table) == 2
    assert table.iloc[0]['description'] == 'Pump, primary\nsecond line'


def test_units_and_direction_are_symmetric_randomized():
    rng = random.Random(21)
    for _ in range(200):
        w = rng.randint(-100000,100000)
        a,b = f'{w} W', f'{w/1000:g} kW'
        assert equivalent(a,b) and equivalent(b,a)


def test_reverse_comparison_swaps_add_remove_and_modified_values():
    a,b = schedule(['A','B'],['1','2']), schedule(['A','C'],['3','4'])
    forward = compare(a,b,'tag','tag',[Field('power','power')])
    backward = compare(b,a,'tag','tag',[Field('power','power')])
    reverse = {'Added':'Removed','Removed':'Added','Modified':'Modified'}
    assert {(c['tag'], reverse[c['kind']], c['new_value'],c['old_value']) for c in forward['changes']} == {(c['tag'],c['kind'],c['old_value'],c['new_value']) for c in backward['changes']}


def test_export_no_changes_keeps_headers_and_sources():
    a = schedule(['A'],['1'])
    result=compare(a,a,'tag','tag',[Field('power','power')])
    wb=load_workbook(BytesIO(export_excel(result)))
    assert wb['Changes'].max_row == 1
    assert wb['Changes']['A1'].value == 'id'
    assert wb['Validation']['D1'].value == 'issue'
    assert wb['Revision A']['A2'].value == 'A'


def test_export_persisted_reviews_and_hashes(tmp_path):
    result=compare(schedule(['A'],['1']),schedule(['A'],['2']),'tag','tag',[Field('power','power')])
    result['settings']['old_sha256']='a'*64
    reviews={'C00001':{'status':'Needs investigation','note':'Ask design team'}}
    db=tmp_path/'test.sqlite3'
    ident=storage.save('Review',result,reviews,path=db)
    _,restored,notes=storage.load(ident,path=db)
    wb=load_workbook(BytesIO(export_excel(restored,notes)))
    assert wb['Changes']['M2'].value == 'Ask design team'
    assert 'a'*64 in [c.value for c in wb['Settings'][2]]


def test_save_keeps_other_comparisons_isolated(tmp_path):
    result=compare(schedule(['A'],['1']),schedule(['A'],['2']),'tag','tag',[Field('power','power')])
    db=tmp_path/'db.sqlite3'
    one=storage.save('one',result,{},path=db)
    two=storage.save('two',result,{},path=db)
    storage.save('one edited',result,{'C00001':{'status':'Dismissed','note':'Known'}},one,path=db)
    assert storage.load(two,path=db)[2] == {}
    assert len(storage.history(db)) == 2


def test_ten_thousand_equipment_known_changes():
    a=schedule([f'P-{i:05}' for i in range(10000)], ['1 kW']*10000)
    b=a.copy()
    b.loc[500:599,'power']='2 kW'
    start=perf_counter()
    result=compare(a,b,'tag','tag',[Field('power','power')])
    assert result['summary']['modified_fields'] == 100
    assert result['summary']['matched_equipment'] == 10000
    assert len(result['changes']) == 100
    print(f'\n10,000 equipment comparison: {perf_counter()-start:.3f}s')
