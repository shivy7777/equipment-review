from hashlib import sha256
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from core import CHANGE_COLUMNS, ISSUE_COLUMNS, Field, UNITS, compare, export_excel, mapping_guess, read_table, tag_guess
import storage


st.set_page_config(page_title='Equipment Review', page_icon='↔', layout='wide')
st.markdown('''<style>
.stApp {background: #f7f8fa;}
h1 {letter-spacing: -1.5px;}
[data-testid="stMetric"] {background:white; border:1px solid #e1e5eb; border-radius:12px; padding:16px;}
</style>''', unsafe_allow_html=True)
st.caption('ENGINEERING DOCUMENTS / REVISION CONTROL')
st.title('Equipment Review')
st.write('Compare equipment schedules. Trace every change back to its source. Record your review.')
st.caption('Local processing • No API keys • CSV and Excel • Deterministic comparisons')

with st.sidebar:
    st.subheader('Workspace')
    mode = st.radio('Input', ['Sample project', 'Upload schedules'])
    st.divider()
    st.subheader('Saved comparisons')
    saved = storage.history()
    if saved:
        choices = {row[0]: f'{row[1]} · {row[2][:16]} UTC' for row in saved}
        selected = st.selectbox('Open a comparison', list(choices), format_func=choices.get)
        if st.button('Open saved comparison', use_container_width=True):
            name, result, reviews = storage.load(selected)
            st.session_state.update(result=result, reviews=reviews, comparison_id=selected, comparison_name=name)
            st.session_state.pop('review_editor', None)
            st.session_state.pop('excel_report', None)
    else:
        st.caption('Save a comparison to return to it later.')
    st.divider()
    st.caption('Saved data stays in the local data/reviews.sqlite3 database. Source snapshots are included.')


def source_input(label, prefix):
    st.subheader(label)
    upload = st.file_uploader('Schedule file', type=['csv', 'xlsx'], key=prefix)
    if upload is None:
        return None
    data = upload.getvalue()
    if len(data) > 20 * 1024 * 1024:
        st.error('Choose a file smaller than 20 MB.')
        return None
    digest = sha256(data).hexdigest()
    sheet = 0
    if upload.name.lower().endswith('.xlsx'):
        try:
            sheets = pd.ExcelFile(BytesIO(data), engine='openpyxl').sheet_names
            sheet = st.selectbox('Worksheet', sheets, key=f'{prefix}_{digest}_sheet')
        except Exception as exc:
            st.error(f'Cannot open workbook: {exc}')
            return None
    try:
        table = read_table(data, upload.name, sheet)
        source = upload.name + (f' / {sheet}' if isinstance(sheet, str) else '')
        st.caption(f'{len(table):,} equipment rows · {len(table.columns)} columns')
        st.dataframe(table.head(6), hide_index=True, use_container_width=True)
        return table, source, digest
    except Exception as exc:
        st.error(f'Cannot read schedule: {exc}')
        return None


with st.expander('1 · Select schedules and map columns', expanded='result' not in st.session_state):
    if mode == 'Sample project':
        root = Path(__file__).parent / 'samples'
        a_data, b_data = (root / 'revision_a.csv').read_bytes(), (root / 'revision_b.csv').read_bytes()
        inputs = ((read_table(a_data, 'revision_a.csv'), 'revision_a.csv', sha256(a_data).hexdigest()),
                  (read_table(b_data, 'revision_b.csv'), 'revision_b.csv', sha256(b_data).hexdigest()))
        st.info('Demo: one power change, one flow change, one addition, one removal. Equivalent power units should produce no change.')
        left, right = st.columns(2)
        left.dataframe(inputs[0][0], hide_index=True, use_container_width=True)
        right.dataframe(inputs[1][0], hide_index=True, use_container_width=True)
    else:
        left, right = st.columns(2)
        with left:
            ia = source_input('Revision A · Previous', 'old_upload')
        with right:
            ib = source_input('Revision B · Current', 'new_upload')
        inputs = (ia, ib)

    if all(x is not None for x in inputs):
        (a, aname, ahash), (b, bname, bhash) = inputs
        scope = ahash[:12] + bhash[:12] + aname + bname
        left, right = st.columns(2)
        atag = left.selectbox('Equipment tag · A', list(a.columns), index=list(a.columns).index(tag_guess(list(a.columns))), key=scope+'atag')
        btag = right.selectbox('Equipment tag · B', list(b.columns), index=list(b.columns).index(tag_guess(list(b.columns))), key=scope+'btag')
        st.caption('Tags are trimmed and compared without letter case. Punctuation is preserved. Duplicate tags are excluded on both sides.')
        acols, bcols = [x for x in a if x != atag], [x for x in b if x != btag]
        guesses = mapping_guess(acols, bcols)
        fields = []
        st.markdown('**Attribute mapping**')
        st.caption('Map every attribute you want checked. Unmapped columns are not compared. Default units apply only to bare numeric cells.')
        unit_options = [''] + list(UNITS)
        for index, old_col in enumerate(acols):
            c1, c2, c3 = st.columns([2, 1, 1])
            options = ['— Skip —'] + bcols
            guess = guesses[old_col]
            new_col = c1.selectbox(f'{old_col} → Revision B', options, index=options.index(guess) if guess else 0, key=scope+atag+btag+str(index)+'map')
            au = c2.selectbox('Default unit · A', unit_options, key=scope+str(index)+'au')
            bu = c3.selectbox('Default unit · B', unit_options, key=scope+str(index)+'bu')
            if new_col != '— Skip —':
                fields.append(Field(old_col, new_col, au, bu))
        skipped_a = [c for c in acols if c not in {f.old for f in fields}]
        skipped_b = [c for c in bcols if c not in {f.new for f in fields}]
        if skipped_a or skipped_b:
            st.warning(f'Uncompared columns — A: {", ".join(skipped_a) or "none"}; B: {", ".join(skipped_b) or "none"}.')
        with st.expander('Numeric tolerances'):
            st.caption('Applied to supported numeric quantities. Absolute tolerance uses base units: W, Pa, m³/h, m, or unitless. Text comparison is case-sensitive.')
            rel = st.number_input('Relative tolerance (%)', min_value=0.0, value=0.0, key=scope+'rel') / 100
            absolute = st.number_input('Absolute tolerance (base units)', min_value=0.0, value=0.0, key=scope+'abs')
        if st.button('Compare revisions', type='primary'):
            try:
                result = compare(a, b, atag, btag, fields, aname, bname, rel, absolute)
                result['settings']['old_sha256'] = ahash
                result['settings']['new_sha256'] = bhash
                st.session_state.update(result=result, reviews={}, comparison_id=None, comparison_name='Equipment review')
                st.session_state.pop('review_editor', None)
                st.session_state.pop('excel_report', None)
            except ValueError as exc:
                st.error(str(exc))

if 'result' not in st.session_state:
    st.info('Select schedules above, then compare revisions to begin.')
    st.stop()

result = st.session_state.result
st.subheader('2 · Review findings')
st.caption(f'{result["settings"]["old_source"]} → {result["settings"]["new_source"]}. Results reflect the last comparison you ran; changing inputs does not rerun it.')
metrics = st.columns(5)
for col, label, key in zip(metrics, ['Added', 'Removed', 'Changed fields', 'Matched equipment', 'Excluded tags'], ['added', 'removed', 'modified_fields', 'matched_equipment', 'excluded_tags']):
    col.metric(label, result['summary'][key])
if result['issues']:
    st.warning('Some rows could not be compared. Review validation issues before relying on the report.')

changes_tab, issues_tab, sources_tab = st.tabs(['Changes & review', 'Validation issues', 'Source snapshots'])
with changes_tab:
    frame = pd.DataFrame(result['changes'], columns=CHANGE_COLUMNS)
    if frame.empty:
        st.success('No differences found among the mapped attributes and valid equipment tags.')
    else:
        c1, c2 = st.columns([1, 2])
        kinds = c1.multiselect('Change types', ['Added', 'Removed', 'Modified'], default=['Added', 'Removed', 'Modified'])
        query = c2.text_input('Filter equipment or attribute', placeholder='P-101, Power, Flow…')
        visible = frame[frame.kind.isin(kinds)]
        if query:
            visible = visible[visible.tag.str.contains(query, case=False, regex=False) | visible.attribute.str.contains(query, case=False, regex=False)]
        st.dataframe(visible.drop(columns=['id']), hide_index=True, use_container_width=True)
        st.caption('Source row numbers include the header as row 1. Added and removed equipment details are in the source snapshots.')
        with st.form('review_form'):
            reviews = st.session_state.reviews
            edit = frame[['id', 'kind', 'tag', 'attribute']].copy()
            edit['status'] = [reviews.get(x, {}).get('status', 'Unreviewed') for x in edit.id]
            edit['note'] = [reviews.get(x, {}).get('note', '') for x in edit.id]
            st.markdown('**Review decisions · all findings**')
            edited = st.data_editor(edit, hide_index=True, disabled=['id', 'kind', 'tag', 'attribute'],
                column_config={'status': st.column_config.SelectboxColumn(options=['Unreviewed', 'Accepted change', 'Needs investigation', 'Dismissed'], required=True)},
                use_container_width=True, key='review_editor')
            if st.form_submit_button('Apply review decisions'):
                st.session_state.reviews = {row['id']: {'status': row['status'], 'note': row['note']} for row in edited.to_dict('records')}
                st.session_state.pop('excel_report', None)
                st.success('Review decisions applied. Save below to keep them after restarting.')
with issues_tab:
    st.dataframe(pd.DataFrame(result['issues'], columns=ISSUE_COLUMNS), hide_index=True, use_container_width=True)
    st.caption('Missing tags exclude that row. Duplicate tags exclude the entire tag from both revisions. Resolve these in your source files and compare again.')
with sources_tab:
    for label, key in [('Revision A', 'old_records'), ('Revision B', 'new_records')]:
        st.markdown(f'**{label}**')
        source = pd.DataFrame(result[key])
        source.insert(0, '_source_row', range(2, len(source)+2), allow_duplicates=True)
        st.dataframe(source, hide_index=True, use_container_width=True)
    st.json(result['settings'], expanded=False)

st.subheader('3 · Save and export')
name = st.text_input('Comparison name', key='comparison_name')
left, right = st.columns(2)
if left.button('Save comparison', use_container_width=True):
    ident = storage.save(name.strip() or 'Equipment review', result, st.session_state.reviews, st.session_state.get('comparison_id'))
    st.session_state.comparison_id = ident
    st.session_state.saved_message = 'Saved locally. Your review decisions and source snapshots are included.'
    st.rerun()
if 'saved_message' in st.session_state:
    st.success(st.session_state.pop('saved_message'))
if right.button('Prepare Excel report', use_container_width=True):
    try:
        st.session_state.excel_report = export_excel(result, st.session_state.reviews)
    except ImportError:
        st.error('Excel export requires openpyxl. Install the dependencies from requirements.txt, then retry.')
if 'excel_report' in st.session_state:
    st.download_button('Download Excel report', st.session_state.excel_report,
                       file_name='equipment_review.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True)
st.caption('Revision differences are findings for review, not automatic evidence of an engineering error. PDF extraction and cross-document contradiction detection are not included in this version.')
