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
 w=openpyxl.load_workbook('../2027年FCST/1月/26-12月-27-6月FCST预估/'+f+'-FCST预估.xlsx',read_only=True,data_only=True)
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
# 2027 forecast tabs: only AE:AJ are forecasts.
from collections import defaultdict
from decimal import Decimal
from datetime import date,timedelta
root=Path('../2027年FCST/1月')
shops+=['小红书','抖音达播']
for s,tab,j in [('小红书','小红书-总',55),('抖音达播','抖音达人',51)]:
 path=max((root/'小红书&达播').glob(s+'-产品FCST-*.xlsx'),key=lambda p:p.stat().st_mtime_ns)
 w=openpyxl.load_workbook(path,read_only=True,data_only=True)
 a=list(w[tab].values); w.close()
 assert a[0][30]=='预测销售' and a[8][37]=='零售价'
 for i in range(6):
  m=f'2027-{i+1:02}'
  assert a[8][30+i]==a[8][j+i]==str(i+1)+'月'
  for row in a[9:]:
   c,b,col,size=[str(t or '').strip() for t in row[:4]]
   u,y=row[30+i] or 0,row[j+i] or 0
   if not c:
    assert not u and not y
    continue
   assert y==u*(row[37] or 0),(s,m,c)
   if (m,s,c) in data:
    assert (u,y)==(0,0) and data[m,s,c][6:8]==[0,0]
    continue
   put(m,s,c,*catalog.get(c,[b or '未分类',col,size]),[u,y]+[None]*8,'')
  assert sum(r[7] for r in data.values() if r[:2]==[m,s])==a[7][j+i]
names=dict(zip(['抖音ITO旗舰店','抖音ITO官方旗舰店','抖音ITO行李箱旗舰店','视频号ITO旗舰店','小红书ITO旗舰店','抖音达播'],shops))
def shop(t):
 key=t.split('_')[-1]
 return key if key in shops else names[key]
daily={}
if not Path('历史衔接.json').exists():
 import history
hist,alias=json.loads(Path('历史衔接.json').read_text(encoding='utf8'))
for d,s,c,b,spec,u,y,sku in hist:
 daily.setdefault((shop(s),d),[]).append((c,b,spec,u,y,sku))
audit=[]
for path in sorted(Path('月度更新').glob('*.xlsx'),key=lambda p:(p.stat().st_mtime_ns,p.name)):
 if path.name.startswith('~$'):continue
 w=openpyxl.load_workbook(path,read_only=True,data_only=True)
 a=iter(w['源数据分日明细'].values)
 h=next(a)
 assert h[6]=='货品编号' and h[8:10]==('净销售额（元）','净销售件数'),path
 block={};control={}
 for d,s,y,*_ in list(w['店铺分日汇总'].values)[1:]:
  key=shop(s),str(d)[:10]
  assert key not in control
  control[key]=Decimal(str(y));block[key]=[]
 for d,s,platform,b,spec,sku,c,product,y,u,*_ in a:
  assert c and u is not None and y is not None
  block[shop(s),str(d)[:10]].append((c,b,spec,u,y,sku))
 w.close()
 for key,L in block.items():
  amount=sum(Decimal(str(t[4])) for t in L)
  assert abs(amount-control[key])<Decimal('0.01'),(path,key,amount,control[key])
  audit.append([*key,path.name,len(L),sum(t[3] for t in L),amount,'覆盖' if key in daily else '新增'])
  daily[key]=L
# Existing daily exports and the November bridge take precedence over this backfill.
source=Path('../2026年FCST/12月FCST/2025年1月-2026年11月16日单日货品汇总表，抖音+视频号+小红书.xlsx')
w=openpyxl.load_workbook(source,read_only=True,data_only=True)
raw=iter(w['Sheet1'].values)
header=next(raw)
assert [header[i] for i in (1,2,7,18,28,20,27,15,17,25)]==['日期','店铺','货品编号','实际销售量','实际销售额','发货总金额','分摊退款金额','发货总量','退货总量','退货总金额']
previous=set(daily)
extra=defaultdict(list)
skip=defaultdict(int)
for r in raw:
 if r[2]=='NA' and r[1]=='NA':continue
 d=str(r[1])[:10]
 assert '2025-01-01'<=d<='2026-11-16' and r[7]
 key=shop(r[2]),d
 if key in previous:
  skip[key]+=1
  continue
 extra[key].append((r[7],r[9],r[11],r[18],r[28],r[4],r[20],r[27],r[15],r[17],r[25]))
w.close()
assert previous.isdisjoint(extra)
daily.update(extra)
print('历史新增',len(extra),sum(map(len,extra.values())),'跳过',len(skip),sum(skip.values()))
audit_by_day={tuple(r[:2]):r for r in audit}
for key in sorted(set(extra)|set(skip)):
 if key in audit_by_day:
  audit_by_day[key][-1]+='，忽略附件重叠行 '+str(skip[key])
  continue
 L=daily[key]
 audit.append([*key,source.name if key in extra else '保留原分日记录',len(L),sum(t[3] for t in L),sum(Decimal(str(t[4])) for t in L),'补录' if key in extra else '忽略附件重叠行 '+str(skip[key])])
coverage={}
logistics=defaultdict(lambda:[Decimal(0)]*5)


# Normalize historical codes only when the store's forecast uses the successor.
plan=set(data)
monthly=defaultdict(lambda:defaultdict(lambda:[0,Decimal(0)]))
days=defaultdict(set)
for (s,d),L in sorted(daily.items(),key=lambda pair:(pair[0] in previous,pair[0]),reverse=True):
 m=d[:7];days[m,s].add(d)
 for c,b,spec,u,y,sku,*other in L:
  c=str(c).strip()
  if (m,s,c) not in plan and (m,s,alias.get(c)) in plan:c=alias[c]
  for j,n in enumerate(other):logistics[m,s,c][j]+=Decimal(str(n))
  col,_,size=str(spec or '').partition(' / ')
  catalog.setdefault(c,[str(b or '未分类'),col,size])
  t=monthly[m,s][c];t[0]+=u;t[1]+=Decimal(str(y))
for (m,s),ds in days.items():
 last=max(ds)
 start=date.fromisoformat(m+'-01')
 coverage[m+'|'+s]=len(ds)
 if m<'2026-11':
  last=m+'-'+str(calendar.monthrange(start.year,start.month)[1])
 else:assert len(ds)==(date.fromisoformat(last)-start).days+1,(s,m,'日期不连续',min(ds),last,len(ds))
 totals=monthly[m,s]
 for c in totals:
  if (m,s,c) not in data:put(m,s,c,*catalog[c],[None]*10,'')
 for r in data.values():
  if r[:2]==[m,s]:
   u,y=totals.get(r[2],(0,0))
   fields=[None]*5
   if m<'2026-11' and all((s,d) in extra for d in ds):
    fields=list(map(float,logistics[m,s,r[2]]))
   r[8:17]=[u,float(y),*fields,None,last]
 print(m,s,last,len(ds),sum(t[0] for t in totals.values()),sum(t[1] for t in totals.values()))
with open('分日对账.csv','w',encoding='utf-8-sig',newline='') as out:
 wr=csv.writer(out);wr.writerow('店铺 日期 来源 明细行数 净销售件数 净销售额 处理'.split());wr.writerows(sorted(audit,key=lambda r:(r[1],r[0])))


headers='月份 店铺 货品编码 系列 颜色 尺寸 FCST销量 FCST销售额 实际销量 实际销售额 发货销售额 退款金额 发货量 退货量 退货金额 退货销售额 截止日期'.split()
with open('月报格式.csv','w',encoding='utf-8-sig',newline='') as out:
 csv.writer(out).writerow(headers)
import math
for path in sorted(Path('月度更新').glob('*.csv'),key=lambda t:t.stat().st_mtime_ns):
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
   if (m,s) in days and any(v[2:]): raise ValueError('分日实绩与月累计冲突，请仅保留预估列 '+str(path))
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
outpath=Path('index.html')
outpath.write_text(html.replace('/*COVERAGE*/',json.dumps(coverage,ensure_ascii=False)).replace('/*DATA*/',json.dumps(list(data.values()),ensure_ascii=False,separators=(',',':')).replace('<',r'\u003c')),encoding='utf8')


if Path('github').is_dir():
 import shutil
 shutil.copyfile(outpath,'github/index.html')
