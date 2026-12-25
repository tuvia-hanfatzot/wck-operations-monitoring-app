import json,sqlite3
from contextlib import closing
import streamlit as st
from report import ROOT,read,render,totals,labels,fitz,day,timedelta

st.set_page_config(page_title="WCK • Weekly reports",layout="wide")
st.title('WCK weekly report')
st.caption('Excel to PDF  /  Weekly operations')
with closing(sqlite3.connect(ROOT/'history.sqlite')) as db:
    db.execute('CREATE TABLE IF NOT EXISTS weeks (start TEXT PRIMARY KEY, data TEXT)')
    saved={k:json.loads(v) for k,v in db.execute('SELECT start,data FROM weeks')}
with st.sidebar:
    st.header('Source files')
    files=st.file_uploader('Weekly Excel workbooks',type=['xlsx'],accept_multiple_files=True)
    st.caption('Upload one report or several weeks together. Matching dates replace saved values only when you save.')
    baseline=st.checkbox('Include historical lines from the 2026 PDF',value=True)
    st.caption('Weeks 11–46 are estimated from the original chart. Workbooks take priority. Up to 36 weeks are shown.')
    st.divider()
    st.write(f'{len(saved)} weeks saved locally')
    st.caption('History is stored on this computer in the app folder.')
incoming={}
for f in files:
    try:
        data=read(f.getvalue())
        if data['start'] in incoming:raise ValueError('Duplicate week. Keep only one file for this period.')
        incoming[data['start']]=data
    except Exception as exc:
        st.error(f'{f.name} — {exc}')
        st.stop()
allweeks={**saved,**incoming}
if not allweeks:
    st.info('Choose your WCK workbook in the sidebar to generate a three-page Hebrew PDF.')
    st.subheader('Expected worksheets')
    st.table({'Sheet':['Hot Meals','Bread Loafs','Water'],'Data':['Four kitchen totals by day','Three bakery trucks by day','Seven daily water figures']})
    st.stop()
if incoming and st.sidebar.button('Save uploaded weeks to history',type='primary'):
    with closing(sqlite3.connect(ROOT/'history.sqlite')) as db:
        with db:db.executemany('INSERT OR REPLACE INTO weeks VALUES (?,?)',[(k,json.dumps(v)) for k,v in incoming.items()])
    st.rerun()
keys=sorted(allweeks,reverse=True)
key=st.selectbox('Workbook start date',keys,index=keys.index(max(incoming or saved)))
r=allweeks[key]
left,right=st.columns(2)
w=left.text_input('Week • שבוע',placeholder='שבוע 46',key='w'+key)
s=right.text_input('Dates • תאריכים',placeholder='08-14/11',key='s'+key)
if not w.strip() or not s.strip():
    st.info('Enter the week and seven-day date range to generate the report.')
    st.stop()
try:
    number,display,start=labels(r,w,s)
except ValueError as exc:
    st.error(str(exc));st.stop()
if start!=day(key):
    st.warning('The dates differ from Excel. The report uses your dates and keeps the seven workbook values in their original order.')
for col,name,v in zip(st.columns(3),['Hot meals','Bread','Water (L)'],totals(r)):col.metric(name,f'{v:,}')
with st.expander('Review daily figures'):
    st.table([dict(Date=str(start+timedelta(days=i)),Meals=a,Bread=b,Water=w) for i,(a,b,w) in enumerate(zip(*r['daily']))])
notes=st.text_area('תובנות ומגמות',key='notes'+key,placeholder='Optional Hebrew insights for page 2',height=90)
try:
    pdf=render(r,allweeks.values(),w,s,notes,baseline)
except Exception as exc:
    st.error(str(exc));st.stop()
st.download_button('Download PDF',pdf,f'WCK_Week{number}_{start}.pdf','application/pdf',type='primary')
with fitz.open(stream=pdf,filetype='pdf') as doc:
    for col,p in zip(st.columns(3),doc):
        col.image(p.get_pixmap(matrix=fitz.Matrix(1.5,1.5)).tobytes('png'),width='stretch')
