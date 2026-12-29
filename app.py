from pathlib import Path
import streamlit as st
import plotly.express as px
from engine import merge, clean, breakdown, report

st.set_page_config(page_title='DataWorks | Excel Toolkit',layout='wide')
st.markdown('**:blue[PARASHAR DATAWORKS]**   /   DATA TOOLS')
st.title('Excel Automation Toolkit')
st.caption('Combine exports, review changes and download a formatted workbook.')
with st.sidebar:
    st.header('Source')
    mode=st.radio('Choose data',['Sample sales','Upload files'],label_visibility='collapsed')
    if mode=='Sample sales':
        files=[(p.name,p.read_bytes()) for p in sorted(Path(__file__).parent.glob('Sales-*.xlsx'))]
        st.caption('Two fictional sales exports with overlapping orders.')
    else:
        st.warning("Use fictional or anonymised files only. Uploaded data is processed on the server.")
        items=st.file_uploader('Matching headers · first worksheet only',type=['xlsx','csv'],accept_multiple_files=True)
        files=[(p.name,p.getvalue()) for p in items]
        st.caption('Trusted files only · 10 MB total · UTF-8 CSV or XLSX')
    st.header('Cleaning rules')
    trim=st.checkbox('Trim surrounding spaces',True)
    dedup=st.checkbox('Remove identical rows',True)
    missing=st.selectbox('Missing values',['Keep blanks','Mark as Missing','Drop incomplete rows'])
if not files:
    st.info('Add one or more files in the sidebar.')
    st.stop()
try:
    raw=merge(files)
    df,rejected,stats=clean(raw,trim,dedup,missing)
except Exception as e:
    st.error(f'Unable to read files. Check the format and headers. {e}')
    st.stop()
for slot,(label,n) in zip(st.columns(5),stats.items()):
    slot.metric(label,f'{n:,}')
if df.empty:
    st.warning('No rows remain. Try keeping blanks.')
a,b=st.columns([2,1])
with a:
    st.subheader('Review changes')
    for tab,frame in zip(st.tabs(['Clean data','Original','Removed rows']),[df,raw,rejected]):
        with tab:
            st.dataframe(frame.head(200).astype('string').fillna(''),hide_index=True,use_container_width=True,height=340)
    st.caption('Preview shows up to 200 rows per tab. The workbook includes all processed rows.')
with b:
    col=st.selectbox('Group by',list(df.columns),index=list(df.columns).index('City') if 'City' in df else 0)
    if len(df):
        fig=px.bar(breakdown(df,col),x='Rows',y='Category',orientation='h',text='Rows',color_discrete_sequence=['#2563EB'])
        fig.update_layout(height=305,margin=dict(t=12,l=0,r=12,b=5),yaxis=dict(type='category',autorange='reversed',title=None))
        st.plotly_chart(fig,use_container_width=True)
    st.caption('Top 10 groups by row count')
try:
    data=report(df,rejected,stats,col)
    st.download_button('Download Excel report',data,'DataWorks-report.xlsx',type='primary',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.caption('Includes an overview, cleaned data and removed rows. Review all sheets before sharing.')
except Exception as e:
    st.error(f'Export failed. {e}')
