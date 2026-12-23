import json,re,datetime as dt
from openpyxl import load_workbook
d=json.load(open('tools/rows.json'));rows=d['rows']
seen=set();tot=0;valid=0;canc=0;dup=0;blank=0;bym={};byp={};byc={};units={}
for r in rows:
    if r[0] is None: blank+=1;continue
    k=r[0].replace(' ','').upper()
    if k in seen: dup+=1;continue
    seen.add(k)
    ds=r[3].strip()
    if '-' in ds: y,m=int(ds[:4]),int(ds[5:7])
    else: y,m=int(ds[-4:]),int(ds[3:5])
    q=int(r[5].split()[0]);p=float(re.sub(r'(€|EUR)','',r[6].upper()).strip().replace(',','.'))
    st=r[7].strip().lower()
    if st.startswith('can'): canc+=1;continue
    valid+=1;t=q*p;tot+=t;bym[y*100+m]=bym.get(y*100+m,0)+t
    byp[r[4]]=byp.get(r[4],0)+t;units[r[4]]=units.get(r[4],0)+q
    c=' '.join(r[1].split()).title();byc[c]=byc.get(c,0)+t
wb=load_workbook('orders_cleanup_demo.xlsx',data_only=True);s=wb['Summary']
got={s.cell(i,1).value:s.cell(i,2).value for i in range(3,11)}
exp={'Raw rows (incl. blank)':len(rows),'Blank rows removed':blank,'Duplicate orders removed':dup,'Unique orders':len(seen),'Cancelled orders (unique)':canc,'Valid orders':valid,'Revenue EUR':round(tot,2),'Average order value EUR':round(tot/valid,2)}
bad=0
for k,v in exp.items():
    g=got[k]; ok=abs(g-v)<0.006; bad+=not ok; print(k,g,v,'OK' if ok else 'BAD')
for i in range(3,9):
    m=s.cell(i,4).value; ok=abs(s.cell(i,5).value-bym.get(m,0))<0.006; bad+=not ok; print(m,s.cell(i,5).value,round(bym.get(m,0),2),ok)
for i in range(14,20):
    p=s.cell(i,1).value; ok=abs(s.cell(i,2).value-byp.get(p,0))<0.006 and s.cell(i,3).value==units.get(p,0); bad+=not ok; print(p,s.cell(i,2).value,round(byp.get(p,0),2),s.cell(i,3).value,units.get(p,0),ok)
for i in range(23,35):
    c=s.cell(i,1).value.title(); ok=abs(s.cell(i,2).value-byc.get(c,0))<0.006; bad+=not ok
print('checks',s['B36'].value,s['B37'].value,'mismatches',bad)
cl=wb['Clean'];errs=[c.coordinate for row in cl.iter_rows() for c in row if isinstance(c.value,str) and c.value.startswith('#')]
print('formula errors',errs[:5])
