from pathlib import Path
from io import BytesIO
from openpyxl import load_workbook
from engine import merge, clean, report
from streamlit.testing.v1 import AppTest

raw=merge([(p.name,p.read_bytes()) for p in sorted(Path('.').glob('Sales-*.xlsx'))])
df,removed,stats=clean(raw)
print(stats)
assert list(stats.values())==[52,48,4,0,6]
assert len(clean(raw,missing='Drop incomplete rows')[0])==42
assert clean(raw,missing='Mark as Missing')[0].isna().sum().sum()==0
assert len(clean(raw,dedup=False)[0])==52
data=report(df,removed,stats,'City')
wb=load_workbook(BytesIO(data))
assert wb['Clean data'].max_row==49 and wb['Removed rows'].max_row==5
assert len(wb['Overview']._charts)==1
df,removed,stats=clean(merge([('a.csv',b'id,item\n001,=1+2\n'),('b.csv',b'item,id\n=1+2,001\n')]))
wb=load_workbook(BytesIO(report(df,removed,stats,'item')))
assert len(df)==1 and wb['Clean data']['A2'].value=='001' and wb['Clean data']['B2'].data_type=='s'
try:
    merge([('a.csv',b'id\n1'),('b.csv',b'other\n2')])
except ValueError:
    pass
else:
    raise AssertionError('Inconsistent headers accepted')
app=AppTest.from_file('app.py',default_timeout=25).run()
assert not app.exception and not app.error and app.metric[1].value=='48'
app.sidebar.selectbox[0].select('Drop incomplete rows').run()
assert app.metric[1].value=='42' and not app.error
Path('Sample-report.xlsx').write_bytes(data)
print('Checks passed')
