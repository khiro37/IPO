import csv, io, zipfile, os, re, json, datetime, time, gzip, html
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
from xml.etree import ElementTree as ET
from lxml import etree
import ipo_watch as w
key=os.environ.get('DART_API_KEY') or (Path.home()/'.ipo_dart_key').read_text().strip()
def read(f):return list(csv.DictReader(open(f+'.csv',encoding='utf-8-sig')))
active={d['종목'] for d in read('ipo_watch_results')}
items=[d for d in read('ipo_history') if d['구분']=='일반' and d['종목'] not in active]
codes={d['stock_code']:d['corp_code'] for d in read('corp_codes')}
def fetch(n):
 raw=w.dart_fetch(key,'document.xml',{'rcept_no':n})
 z=zipfile.ZipFile(io.BytesIO(raw))
 data=w.decode_bytes(z.read(max(z.infolist(),key=lambda x:x.file_size)))
 out=[]
 for t in re.findall(r'(?is)<TABLE(?:\s[^>]*)?>.*?</TABLE>',data):
  if not re.search('확약|미확|확\s*약|경쟁률|신청가격|일반투자자|거래실적|기관투자자|신청수량|참여수량|건수',t):continue
  tr=etree.HTML(t)
  rows=[[re.sub(r'\s+','',''.join(c.itertext())) for c in r.xpath('./td|./th|./tu')] for r in tr.xpath('//tr')]
  if any(len(r)>=3 and any(len(s)<30 and re.search('확약|개월|경쟁률|기관투자자|거래실적|건수|수량',s) for s in r) for r in rows) and len(rows)<100:
   out.append([[s if len(s)<65 else '' for s in r] for r in rows])
 return out
def collect(d):
 out={}
 try:
  day=datetime.date.fromisoformat(d['상장일'])
  raw=w.dart_fetch(key,'list.xml',dict(corp_code=codes[d['종목코드']],bgn_de=(day-datetime.timedelta(days=50)).strftime('%Y%m%d'),end_de=(day+datetime.timedelta(days=10)).strftime('%Y%m%d'),page_count=100))
  ls=[(e.findtext('report_nm'),e.findtext('rcept_no')) for e in ET.fromstring(raw).findall('list')]
  for mode,name in [('후','증권발행실적보고서'),('전','투자설명서')]:
   for n in sorted({n for title,n in ls if name in title and '예비' not in title and '채무' not in title},reverse=True)[:3]:
    rows=fetch(n)
    out.setdefault(mode,{})[n]=rows
    if any(any(r and '미확약' in r[0] for r in t) for t in rows):break
 except Exception as e:print(d['종목'],type(e).__name__,flush=True)
 print(d['종목'],[(m,list(v)) for m,v in out.items()],flush=True)
 return d['종목'],out
with ThreadPoolExecutor(4) as pool, gzip.open('tables.json.gz','wt',encoding='utf8') as f:
 for k,v in pool.map(collect,items):
  f.write(json.dumps([k,v],ensure_ascii=False)+'\n');f.flush()
