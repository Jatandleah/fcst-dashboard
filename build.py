import csv,json,openpyxl,os,datetime,calendar
from pathlib import Path
os.chdir(Path(__file__).parent)
data={}; catalog={}
shops=['摩登','轻熟','云端','视频号']
def put(m,s,c,b,col,size,vals,date):
 key=m,s,c
 assert key not in data,key
 assert catalog.setdefault(c,[b,col,size])==[b,col,size],c
 data[key]=[m,s,c,b,col,size,*vals,date]
for f,ss in [('抖音三店',shops[:3]),('视频号',shops[3:])]:
 w=openpyxl.load_workbook('../'+f+'-FCST预估.xlsx',read_only=True,data_only=True)
 for s in ss:
  h,n,*rows=w[s+'FCST'].values
  for j in [*range(7,25),43,44,45,46,*range(53,61)]:
   assert abs(sum(r[j] or 0 for r in rows)-h[j])<.01,(s,j)
  for r in rows:
   c,b,col,size=r[:4]
   c=c or '临时-'+b+'-'+col+'-'+size
   for i in range(9):
    m=n[7+i][:7]
    a=[(r[k+i] or 0) for k in (43,45,57,59,53,55)] if i<2 else [None]*6
    put(m,s,c,b,col,size,[r[7+i] or 0,r[16+i] or 0,*a,None,None],['2026-10-31','2026-11-16'][i] if i<2 else '')
 if len(ss)==3:
  h=next(w['三店汇总FCST'].values)
  for i in range(9):
   for k,j in enumerate([7,16,43,45,57,59,53,55] if i<2 else [7,16]):
    assert abs(sum(r[6+k] for r in data.values() if r[0]==n[7+i][:7])-h[j+i])<.01
 w.close()
headers='月份 店铺 货品编码 系列 颜色 尺寸 FCST销量 FCST销售额 实际销量 实际销售额 发货销售额 退款金额 发货量 退货量 退货金额 退货销售额 截止日期'.split()
with open('月报格式.csv','w',encoding='utf-8-sig',newline='') as out:
 csv.writer(out).writerow(headers)
import math
for path in sorted(Path('月度更新').glob('*.csv')):
 seen=set()
 with path.open(encoding='utf-8-sig',newline='') as inp:
  for raw in csv.DictReader(inp):
   m,s,c,b,col,size,*v,date=[(raw.get(k) or '').strip() for k in headers]
   datetime.date.fromisoformat(m+'-01')
   assert s in shops and c and (m,s,c) not in seen,(path,m,s,c)
   seen.add((m,s,c))
   if c not in catalog:
    assert b and col and size
    catalog[c]=[b,col,size]
   if (m,s,c) not in data:put(m,s,c,*catalog[c],[None]*10,'')
   r=data[m,s,c]
   if any(v[2:]):
    assert date.startswith(m+'-') and datetime.date.fromisoformat(date)
    if date!=r[-1]:r[8:16]=[None]*8
    r[-1]=date
   for i,t in enumerate(v,6):
    if t:
     r[i]=float(t.replace(',',''))
     assert math.isfinite(r[i])
print(len(data),len(catalog))
for m in sorted(set(r[0] for r in data.values())):
 print(m,[round(sum(r[k] or 0 for r in data.values() if r[0]==m),2) for k in range(6,10)])
html=Path('view.html').read_text(encoding='utf-8-sig')
Path('index.html').write_text(html.replace('/*DATA*/',json.dumps(list(data.values()),ensure_ascii=False,separators=(',',':')).replace('<',r'\u003c')),encoding='utf8')


