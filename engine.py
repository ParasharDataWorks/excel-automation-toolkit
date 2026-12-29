"""Local spreadsheet cleaning and workbook export."""
from io import BytesIO
import pandas as pd
import xlsxwriter

def merge(files):
    frames = []
    if sum(len(data) for _, data in files) > 10_000_000:
        raise ValueError("Choose up to 10 MB total.")
    for name, data in files:
        if name.lower().endswith(".xlsx"):
            from zipfile import ZipFile
            with ZipFile(BytesIO(data)) as archive:
                if sum(i.file_size for i in archive.infolist()) > 50_000_000:
                    raise ValueError("Workbook exceeds 50 MB when unpacked.")
        reader = pd.read_csv if name.lower().endswith('.csv') else pd.read_excel
        df = reader(BytesIO(data), dtype=object, keep_default_na=False, header=None)
        cols = [str(x).strip() for x in df.iloc[0]]
        if not all(cols) or len(cols) != len(set(cols)):
            raise ValueError(f"{name} needs unique, non-empty headers in row 1.")
        if frames and set(cols) != set(frames[0].columns):
            raise ValueError(f"{name} has different columns. Match headers before merging.")
        df.columns = cols
        frames.append(df.iloc[1:])
    result = pd.concat(frames, ignore_index=True)
    if result.empty or len(result)>50000 or result.shape[1]>100:
        raise ValueError("Use 1–50,000 data rows and up to 100 columns.")
    return result

def clean(raw, trim=True, dedup=True, missing='Keep blanks'):
    df = raw.map(lambda v: v.strip() if trim and isinstance(v,str) else v).replace('',None)
    dup = df.duplicated() if dedup else pd.Series(False,index=df.index)
    incomplete = df.isna().any(axis=1) & ~dup if missing=='Drop incomplete rows' else dup & False
    rejected = df[dup | incomplete].copy()
    out = df[~(dup | incomplete)].copy()
    if missing=='Mark as Missing':
        out = out.fillna('Missing')
    counts = {'Input rows':len(raw),'Output rows':len(out),'Duplicates removed':int(dup.sum()),
              'Incomplete rows removed':int(incomplete.sum()),'Blanks remaining':int(out.isna().sum().sum())}
    return out, rejected, counts

def breakdown(df, col):
    values = df[col].fillna('(blank)').astype(str)
    return values.value_counts().head(10).rename_axis('Category').reset_index(name='Rows')

def report(df, rejected, counts, col):
    buf = BytesIO()
    with xlsxwriter.Workbook(buf,{'strings_to_formulas':False,'strings_to_urls':False}) as book:
        head = book.add_format(dict(bg_color='#10213C',font_color='white',bold=True,valign='vcenter'))
        accent = book.add_format(dict(bg_color='#DDF6FF',font_color='#1455AF',bold=True))
        summary = book.add_worksheet('Overview')
        summary.hide_gridlines(2)
        summary.set_column('A:A',32)
        summary.set_column('B:H',14)
        summary.set_row(0,32)
        summary.merge_range('A1:H1','  PARASHAR DATAWORKS     /     Cleaning report',head)
        for i,(k,v) in enumerate(counts.items(),2):
            summary.write(i,0,k)
            summary.write(i,1,v,accent)
        summary.merge_range('A9:H9',f'Top groups by row count   /   {col}',head)
        groups = breakdown(df,col)
        for i,row in enumerate(groups.itertuples(index=False,name=None),9):
            summary.write_row(i,0,row)
        if len(groups):
            chart=book.add_chart({'type':'bar'})
            chart.add_series({'categories':['Overview',9,0,8+len(groups),0],
                              'values':['Overview',9,1,8+len(groups),1],
                              'fill':{'color':'#2563EB'},'data_labels':{'value':True}})
            chart.set_legend({'none':True})
            chart.set_y_axis({'reverse':True})
            chart.set_size({'width':465,'height':280})
            summary.insert_chart('C10',chart)
        for name,frame in [('Clean data',df),('Removed rows',rejected)]:
            ws=book.add_worksheet(name)
            ws.freeze_panes(1,0)
            ws.set_row(0,24)
            ws.write_row(0,0,frame.columns.tolist(),head)
            for j,c in enumerate(frame):
                width=max([len(c),12]+[len(str(x)) for x in frame[c].head(200)])
                ws.set_column(j,j,min(width+3,48))
            for i,row in enumerate(frame.itertuples(index=False,name=None),1):
                for j,x in enumerate(row):
                    if pd.isna(x):
                        continue
                    if hasattr(x,'isoformat'):
                        x=x.isoformat()
                    if ws.write(i,j,x)!=0:
                        raise ValueError('A cell exceeds Excel limits.')
            if len(frame):
                ws.autofilter(0,0,len(frame),len(frame.columns)-1)
            ws.set_tab_color('#06B6D4' if name=='Clean data' else '#FAAD43')
    return buf.getvalue()
