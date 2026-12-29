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
 txt=re.sub(r'\s+',' ',re.sub(r'<[^>]*>',' ',data))
 hits=re.findall(r'.{0,75}(?:확약(?:을|한|기간|현황|비율|수량|신청|건수|내역|내용)|의무보유\s*확약).{0,350}',txt)
 for pat in ['1,838,477,000','2,190,680,000','227,255,000','2,001,819,000','의무보유','미확약']:
  hits.extend(txt[m.start():m.start()+850] for m in list(re.finditer(pat,txt))[:7])
 return sorted(set(x for x in hits if re.search(r'\d,\d{3}|\d+\.\d+%',x)))[:55]
todo={'선진뷰티사이언스': {'전': ['20210114000349']}, '이삭엔지니어링': {'전': ['20210409000112']}, '아모센스': {'전': ['20210614000253']}, '스트라드비젼': {'전': ['20260617000171']}}
todo['아모센스']['후']=['20210618000192']
def collect(d):
 out={}
 for m,ns in todo[d['종목']].items():
  for n in ns:
   try:
    out.setdefault(m,{})[n]=fetch(n)
   except Exception as e:print(d['종목'],type(e).__name__,flush=True)
 return d['종목'],out
with ThreadPoolExecutor(5) as pool, gzip.open('tables.json.gz','wt',encoding='utf8') as f:
 for k,v in pool.map(collect,[d for d in items if d["종목"] in todo]):
  f.write(json.dumps([k,v],ensure_ascii=False)+'\n');f.flush()
