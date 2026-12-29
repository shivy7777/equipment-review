from io import BytesIO
from pathlib import Path
import sys

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from core import Field, compare, equivalent, export_excel, read_table
import storage


def frame(tags, values):
    return pd.DataFrame({'tag': tags, 'power': values})


def test_sample_expected_changes():
    root = Path(__file__).resolve().parents[1] / 'samples'
    a = read_table((root/'revision_a.csv').read_bytes(), 'a.csv')
    b = read_table((root/'revision_b.csv').read_bytes(), 'b.csv')
    result = compare(a, b, 'Equipment Tag', 'Tag', [Field('Power', 'Motor Power'), Field('Flow', 'Design Flow'), Field('Type', 'Equipment Type'), Field('Location', 'Area')])
    assert result['summary'] == dict(old_rows=4, new_rows=4, matched_equipment=3, excluded_tags=0, added=1, removed=1, modified_fields=2)
    assert {(x['tag'], x['attribute']) for x in result['changes'] if x['kind']=='Modified'} == {('P-101', 'Power'), ('F-201', 'Flow')}
    assert next(x for x in result['changes'] if x['tag']=='P-101')['old_row'] == 2


@pytest.mark.parametrize('a,b,au,bu,expected', [
    ('5 kW','5000 W','','',True), ('1 L/s','3.6 m3/h','','',True),
    ('1 bar','100 kPa','','',True), ('1000 mm','1 m','','',True),
    ('5','5','kW','W',False), ('5','5000','kW','W',True),
    ('5 kW','5000 W','m','m',True), ('5','5 W','','',False),
    ('5 kW','5 m','','',False), ('','', 'kW','W',True),
    ('Pump','pump','','',False), ('NA','','','',False),
    ('5 rpm','5 rpm','','',True), ('5 rpm','5 RPM','','',False),
    ('0.1 kW','100 W','','',True), ('5','5.0','','',True),
])
def test_equality(a,b,au,bu,expected):
    assert equivalent(a,b,au,bu) is expected


def test_tolerances():
    assert equivalent('1 kW', '1001 W', relative_tolerance=.001)
    assert not equivalent('1 kW', '1002 W', relative_tolerance=.001)
    assert equivalent('0 W', '.1 W', absolute_tolerance=.1)


def test_duplicate_blocks_both_sides_without_false_removed():
    a = frame(['p-1', ' P-1 ', 'P-2', ''], ['1', '2', '5','3'])
    b = frame(['P-1', 'P-2'], ['9','5'])
    result = compare(a,b,'tag','tag',[Field('power','power')])
    assert not result['changes']
    assert len(result['issues']) == 3
    assert result['summary']['excluded_tags'] == 1
    assert result['summary']['matched_equipment'] == 1


def test_new_duplicate_does_not_look_added():
    result = compare(frame(['A'], ['1']), frame(['B','b'], ['1','2']), 'tag','tag',[Field('power','power')])
    assert [x['kind'] for x in result['changes']] == ['Removed']


def test_read_preserves_leading_zero_and_na_and_source_row():
    table = read_table(b'tag,power\n001,NA\n,5\n002,\n', 'a.csv')
    assert table.iloc[0].tolist() == ['001', 'NA']
    assert table.iloc[2].tolist() == ['002', '']


def test_duplicate_headings_rejected():
    with pytest.raises(ValueError, match='unique'):
        read_table(b'tag,power,power\nA,1,2\n', 'a.csv')


def test_malformed_csv_is_not_silently_reindexed():
    with pytest.raises(ValueError, match='row 2'):
        read_table(b'tag,power\nA,1,extra\n', 'a.csv')


def test_blank_rows_preserve_source_positions():
    table = read_table(b'tag,power\nA,1\n\nB,2\n', 'a.csv')
    result = compare(table, frame(['A','B'], ['1','3']), 'tag','tag',[Field('power','power')])
    assert result['changes'][0]['old_row'] == 4
    assert result['issues'][0]['row'] == 3


def test_xlsx_sheet_selection_and_empty_cells():
    pytest.importorskip('openpyxl')
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        frame(['001'], ['']).to_excel(writer, sheet_name='Equipment', index=False)
        frame(['B'], ['2']).to_excel(writer, sheet_name='Other', index=False)
    table = read_table(buffer.getvalue(), 'x.xlsx', 'Equipment')
    assert table.iloc[0].tolist() == ['001', '']


def test_mapping_validation():
    a=frame(['A'], ['1'])
    with pytest.raises(ValueError, match='one-to-one'):
        compare(a,a,'tag','tag',[Field('power','power'), Field('power','power')])
    with pytest.raises(ValueError, match='at least'):
        compare(a,a,'tag','tag',[])


def test_export_literal_formulas_and_review_notes():
    load_workbook = pytest.importorskip('openpyxl').load_workbook
    result = compare(frame(['A'], ['1']), frame(['A'], ['=1+1']), 'tag','tag',[Field('power','power')])
    output = export_excel(result, {'C00001': {'status':'Needs investigation', 'note':'=HYPERLINK("x")'}})
    workbook = load_workbook(BytesIO(output))
    assert set(workbook.sheetnames) == {'Summary','Changes','Validation','Revision A','Revision B','Mapping','Settings'}
    assert workbook['Changes']['M2'].value == '=HYPERLINK("x")'
    assert workbook['Changes']['M2'].data_type == 's'
    assert workbook['Revision B']['B2'].data_type == 's'
    assert workbook['Changes']['L2'].value == 'Needs investigation'


def test_persistence_roundtrip_and_update(tmp_path):
    db=tmp_path/'review.db'
    result=compare(frame(['A'], ['1']),frame(['A'], ['2']),'tag','tag',[Field('power','power')])
    ident=storage.save('One',result,{},path=db)
    reviews={'C00001':{'status':'Accepted change','note':'Approved revision'}}
    assert storage.save('Renamed',result,reviews,ident,path=db) == ident
    assert len(storage.history(db)) == 1
    assert storage.load(ident,db) == ('Renamed',result,reviews)
