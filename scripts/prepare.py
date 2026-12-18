"""Prepare numeric wide tables and reviewable Origin jobs. Python 3.10+."""
import argparse, json, hashlib
from pathlib import Path
import numpy as np
import pandas as pd
from PIL import Image

def read(f, header):
    if f.suffix.lower() in ('.xlsx','.xlsm','.xls'):
        return pd.read_excel(f, sheet_name=None,header=header)
    for enc in ('utf-8-sig','gb18030'):
        try:
            return {'table':pd.read_csv(f,sep=None,engine='python',skip_blank_lines=False,encoding=enc,header=header)}
        except UnicodeDecodeError:
            continue
    raise ValueError(f'Unknown encoding: {f}')

def check(folder):
    for job in json.loads((folder/'job.json').read_text(encoding='utf8')):
        base=folder/job['id']
        with Image.open(base.with_suffix('.png')) as im:
            dpi=im.info.get('dpi',(0,0))
            im.thumbnail((1000,800))
            if max(abs(d-600) for d in dpi)>1 or im.convert('L').getextrema()[0]>240:
                raise ValueError(f'Inspect {base}: blank or wrong DPI')
            im.save(folder/(base.name+'_preview.png'))
        if not base.with_suffix('.opju').stat().st_size or not base.with_suffix('.pdf').read_bytes().startswith(b'%PDF'):
            raise ValueError(f'Invalid output: {base}')
        print(base.name,dpi)

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('source',type=Path)
    ap.add_argument('--out',type=Path)
    ap.add_argument('--check',action='store_true')
    ap.add_argument('--header',type=int,default=1)
    ap.add_argument('--x')
    ap.add_argument('--y',nargs='+')
    ap.add_argument('--ylabel')
    ap.add_argument('--kind',choices=['line','scatter','points','column'])
    ap.add_argument('--fit',action='store_true')
    ap.add_argument('--template',nargs=3,metavar=('OPJU','BOOK','GRAPH'))
    a=ap.parse_args()
    if a.check:
        return check(a.source)
    files=sorted(f for f in a.source.iterdir() if f.suffix.lower() in ('.csv','.tsv','.txt','.xls','.xlsx','.xlsm') and not f.name.startswith('~$')) if a.source.is_dir() else [a.source]
    if not files or not a.out or a.header<1:
        ap.error('Need input files, --out NEW_DIRECTORY and positive header')
    a.out.mkdir(parents=True,exist_ok=False)
    jobs=[]
    audit=[]
    fits=[]
    with pd.ExcelWriter(a.out/'data.xlsx',engine='openpyxl') as writer:
        pd.DataFrame({'source':[str(f.resolve()) for f in files]}).to_excel(writer,sheet_name='sources',index=False)
        for f in files:
            digest=hashlib.sha256(f.read_bytes()).hexdigest()
            for sheet,df in read(f,a.header-1).items():
                rec=dict(file=str(f.resolve()),sha256=digest,sheet=sheet,header=a.header,
                         columns=list(map(str,df.columns)),rows=len(df),duplicates=int(df.duplicated().sum()),
                         missing=int(df.isna().sum().sum()))
                audit.append(rec)
                df.columns=rec['columns']
                x=a.x or df.columns[0] if len(df.columns) else ''
                ys=a.y or [c for c in df if c!=x]
                cols=[x,*ys]
                if not ys or len(set(cols))!=len(cols) or not set(cols)<=set(df.columns) or not df.columns.is_unique:
                    rec['review']='Check column mapping'
                    continue
                blank=df[cols].isna().all(axis=1)
                rec['empty_records']=[int(i)+1 for i in df.index[blank]]
                if blank.any():
                    rec['review']='Empty records may separate runs'
                    continue
                data=df[cols].apply(pd.to_numeric,errors='coerce')
                arr=data.to_numpy(dtype=float)
                if len(arr)<2 or not np.isfinite(arr).all() or any(pd.api.types.is_datetime64_any_dtype(df[c]) for c in cols):
                    rec['review']='Check dates, categories, gaps, units or nonnumeric values'
                    continue
                if any(not np.isfinite(np.ptp(arr[:,c])) for c in range(arr.shape[1])):
                    rec['review']='Numeric range overflow'
                    continue
                X=arr[:,0]
                kind=a.kind or ('line' if np.all(np.diff(X)>0) and len(X)>=20 else 'scatter')
                if len(ys)>1 and not a.ylabel:
                    rec['review']='Specify shared --ylabel with unit or split series'
                    continue
                ident='fig%02d'%(len(jobs)+1)
                rec.update(id=ident,kind=kind,selection=cols)
                if a.fit:
                    if a.template or len(ys)!=1 or len(np.unique(X))<2 or kind=='column':
                        raise ValueError('Fit requires one Y, distinct X, no template or columns')
                    Y=arr[:,1]
                    slope,offset=np.polyfit(X,Y,1)
                    fit=slope*X+offset
                    ss=((Y-Y.mean())**2).sum()
                    fits.append(dict(id=ident,n=len(X),slope=slope,intercept=offset,
                                     R2=1-((Y-fit)**2).sum()/ss if ss else None))
                    data=data.sort_values(x,kind='stable').copy()
                    pred='OLS prediction'
                    while pred in data:
                        pred+=' (fit)'
                    data[pred]=slope*data[x]+offset
                    rec['order']='stable ascending X for OLS'
                data.to_excel(writer,sheet_name=ident,index=False)
                job=dict(id=ident,kind=kind,labels=list(data.columns),ylabel=a.ylabel or ys[0],
                         rows=data.to_numpy(float).tolist(),fit=a.fit,
                         palette=['0072B2','D55E00','009E73','CC79A7','7651A8','997000'])
                if a.template:
                    path,b,g=a.template
                    job.update(template=str(Path(path).resolve(strict=True)),book=b,graph=g)
                jobs.append(job)
        if fits:
            pd.DataFrame(fits).to_excel(writer,sheet_name='OLS',index=False)
        for ws in writer.book:
            ws.freeze_panes='B2'
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width=min(55,max(len(str(c.value)) for c in col)+5)
                for cell in col:
                    if cell.data_type=='f':
                        cell.data_type='s'
    for name,obj in [('job',jobs),('audit',audit)]:
        (a.out/(name+'.json')).write_text(json.dumps(obj,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf8')
    print(len(jobs),'ready;',len(audit)-len(jobs),'need review. See audit.json')
if __name__=='__main__':
    main()

