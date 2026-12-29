from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import storage
from streamlit.testing.v1 import AppTest


def test_demo_review_save_reopen(tmp_path, monkeypatch):
    # Redirect all storage operations away from the real user's local database.
    db=tmp_path/'test.sqlite3'
    original_connect=storage.connect
    monkeypatch.setattr(storage, 'connect', lambda path=storage.DEFAULT_DB: original_connect(db))
    app=AppTest.from_file(str(Path(__file__).resolve().parents[1]/'app.py'), default_timeout=30).run()
    assert not app.exception
    next(x for x in app.button if x.label=='Compare revisions').click().run()
    assert not app.exception
    assert [x.value for x in app.metric] == ['1','1','2','3','0']
    next(x for x in app.button if x.label=='Save comparison').click().run()
    assert not app.exception
    assert len(storage.history(db)) == 1
    next(x for x in app.button if x.label=='Open saved comparison').click().run()
    assert not app.exception
    assert app.session_state['result']['summary']['modified_fields'] == 2


def test_review_export_filter_and_new_comparison(tmp_path, monkeypatch):
    db=tmp_path/'test.sqlite3'
    original_connect=storage.connect
    monkeypatch.setattr(storage, 'connect', lambda path=storage.DEFAULT_DB: original_connect(db))
    app=AppTest.from_file(str(Path(__file__).resolve().parents[1]/'app.py'), default_timeout=30).run()
    next(x for x in app.button if x.label=='Compare revisions').click().run()
    app.session_state['review_editor'] = {'edited_rows': {0: {'status':'Needs investigation', 'note':'Confirm motor rating'}}, 'added_rows': [], 'deleted_rows': []}
    next(x for x in app.button if x.label=='Apply review decisions').click().run()
    assert not app.exception
    assert app.session_state['reviews']['C00001']['note'] == 'Confirm motor rating'
    next(x for x in app.text_input if x.label=='Filter equipment or attribute').set_value('P-101').run()
    assert not app.exception
    assert len(app.dataframe[2].value) == 1
    next(x for x in app.button if x.label=='Prepare Excel report').click().run()
    assert not app.exception
    from io import BytesIO
    from openpyxl import load_workbook
    wb=load_workbook(BytesIO(app.session_state['excel_report']))
    assert wb['Changes']['M2'].value == 'Confirm motor rating'
    next(x for x in app.button if x.label=='Save comparison').click().run()
    ident=app.session_state['comparison_id']
    assert storage.load(ident,path=db)[2]['C00001']['note'] == 'Confirm motor rating'
    next(x for x in app.button if x.label=='Compare revisions').click().run()
    assert not app.exception
    assert app.session_state['reviews'] == {}
    assert app.session_state['comparison_id'] is None
    assert 'excel_report' not in app.session_state
