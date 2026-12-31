import openpyxl as x,json
from pathlib import Path
base=Path('../2027年FCST/1月/26-12月-27-6月FCST预估')
m={};ids={}
for p in base.glob('*-FCST预估.xlsx'):
 w=x.load_workbook(p,read_only=True,data_only=True)
 for r in w['目标与依据'].iter_rows(min_row=11,min_col=21,values_only=True):
  if r[0] in ('摩登','轻熟','云端','视频号') and r[3]:
   ids[r[3]]=r[0]
   if r[12] and r[1]!=r[12]:m[r[12]]=r[1]
 w.close()
w=x.load_workbook(next(Path('../2026年FCST/12月FCST').glob('*11月16日*.xlsx')),read_only=True,data_only=True)
shops={};a=[]
for i,r in enumerate(w.active.iter_rows(min_row=2,values_only=True),2):
 if i in ids:shops.setdefault(r[2],set()).add(ids[i])
 if '2026-11-01'<=str(r[1])[:10]<='2026-11-16':
  a.append([str(r[1])[:10],r[2],r[7],r[9],r[11],r[18],r[28],r[4]])
print(shops,len(m),len(a),set(r[1] for r in a),list(m.items())[:3])
Path('历史衔接.json').write_text(json.dumps([a,m],ensure_ascii=False),encoding='utf8')
