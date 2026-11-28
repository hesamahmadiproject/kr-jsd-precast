import os,json,re,datetime as dt,base64,hmac,urllib.request,io,zipfile,copy,pathlib
from http.server import BaseHTTPRequestHandler
from urllib.parse import urlparse,parse_qs
from lxml import etree as E
P=pathlib.Path(__file__).parent; SEED=json.loads((P/'seed.json').read_text()); SPECS={s['type']:s for s in SEED['specs']}; KEY='kr-precast-v2-state';
def redis(*args):
 u=os.environ['UPSTASH_REDIS_REST_URL'].rstrip('/'); req=urllib.request.Request(u,data=json.dumps(args).encode(),headers={'Authorization':'Bearer '+os.environ['UPSTASH_REDIS_REST_TOKEN'],'Content-Type':'application/json'}); r=json.load(urllib.request.urlopen(req,timeout=15));
 if 'error' in r:raise ValueError(r['error'])
 return r['result']
def initial():return dict(rows=SEED['history'],issues=SEED['issues'],specs=SEED['specs'],dates=SEED['dates'],audit=[],mapping=[],plan={},version=0)
def get():
 raw=redis('GET',KEY)
 if raw is None:
  redis('SET',KEY,json.dumps(initial(),separators=(',',':')),'NX');raw=redis('GET',KEY)
 return raw,json.loads(raw)
def commit(raw,s):
 s['version']+=1; new=json.dumps(s,separators=(',',':')); script="if redis.call('GET',KEYS[1])==ARGV[1] then redis.call('SET',KEYS[2],ARGV[1],'EX',2592000); redis.call('SET',KEYS[1],ARGV[2]); return 1 else return 0 end"; ok=redis('EVAL',script,2,KEY,KEY+':backup:'+dt.date.today().isoformat(),raw,new)
 if not ok:raise ValueError('Concurrent update. Reload and retry.')
def parse(text,date):
 out={}; pattern=r'\bQW\s*[-–]?\s*(\d+)\s*\(\s*No\.?\s*([\d,،\s]+)\)'; matches=list(re.finditer(pattern,text,re.I));
 if not matches or len(matches)!=len(re.findall(r'\bQW\s*[-–]?\s*\d+',text,re.I)):raise ValueError('Unrecognized QW tags')
 m=re.search(r'\bon\s+(\d{1,2})[- ]([A-Za-z]{3,9})(?:[- ](\d{4}))?',text,re.I)
 if m and dt.datetime.strptime(m[1]+' '+m[2][:3]+' '+(m[3] or date[:4]),'%d %b %Y').date().isoformat()!=date:raise ValueError('Text date differs from selected date')
 for m in matches:out.setdefault('QW'+str(int(m[1])),[]).extend(re.split(r'[,،\s]+',m[2].strip()))
 m=re.search(r'total\s+([\d,]+)\s+blocks',text,re.I);return out,int(m[1].replace(',','')) if m else None
def update(s,p):
 date=dt.date.fromisoformat(p['date']).isoformat(); text=p.get('text',''); entries,declared=parse(text,date) if text.strip() else ({},None)
 for t,v in p.get('manual',{}).items():
  if v.strip():entries[t]=re.split(r'[,،\s]+',v.strip())
 for t in SPECS:
  if t.startswith(p.get('nil','!') or '!'):entries.setdefault(t,[])
 if not entries:raise ValueError('No entries')
 changes=[]
 for t,tags in entries.items():
  if t not in SPECS:raise ValueError('Unknown type '+t)
  tags=[str(int(x)) for x in tags]; spec=SPECS[t]; hist=sorted([r for r in s['rows'] if r['type']==t],key=lambda r:r['date']); old=next((r for r in hist if r['date']==date),None)
  if len(tags)!=len(set(tags)) or any(not 1<=int(x)<=spec['target'] for x in tags):raise ValueError('Invalid or duplicate tag: '+t)
  if old and old['tags']==tags and old['qty']==len(tags):continue
  if hist and date<hist[-1]['date'] and not old:raise ValueError('Historical insertion requires reconciliation: '+t)
  if old and not p.get('reason','').strip():raise ValueError('Correction reason required: '+t)
  if any(set(tags)&set(r['tags']) for r in hist if r['date']!=date):raise ValueError('Tag already registered: '+t)
  before=next((r['cum'] for r in reversed(hist) if r['date']<date),0); delta=len(tags)-(old['qty'] if old else 0); cum=old['cum']+delta if old else before+len(tags)
  if cum>spec['target'] or cum<0 or any(r['cum']+delta>spec['target'] for r in hist if r['date']>date):raise ValueError('Target exceeded: '+t)
  if old:s['rows'].remove(old)
  for r in hist:
   if r['date']>date:r['cum']+=delta
  new=dict(date=date,type=t,tags=tags,qty=len(tags),cum=cum,raw=text or 'Manual',source='Web',volume=len(tags)*spec['volume'],unit=spec['volume'],inferred=False);s['rows'].append(new);changes.append(dict(before=old,after=new))
 s['rows'].sort(key=lambda r:(r['date'],r['type']));s['dates']=sorted(set(s['dates']+[date])); actual=sum(next((r['cum'] for r in reversed(s['rows']) if r['type']==t and r['date']<=date),0) for t in SPECS if t.startswith('QW'))
 if declared is not None and actual!=declared:raise ValueError(f'Cumulative mismatch: calculated {actual}, reported {declared}')
 s['audit'].append(dict(ts=dt.datetime.now(dt.timezone.utc).isoformat(),action='save',detail=dict(date=date,reason=p.get('reason',''),changes=changes,text=text)));return len(changes)
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; Q=lambda x:'{'+NS+'}'+x
# Modify only XML cells in original XLSM archive; all VBA and drawing binaries are copied verbatim.
def export(s,dates):
 if not dates or len(dates)>25:raise ValueError('Select 1–25 report dates per workbook')
 out=io.BytesIO(); src=zipfile.ZipFile(P/'template.xlsm'); wb=E.fromstring(src.read('xl/workbook.xml')); sheets=wb.find(Q('sheets')); rel=E.fromstring(src.read('xl/_rels/workbook.xml.rels')); targets={x.get('Id'):x.get('Target') for x in rel}; patches={}; oldnames=[x.get('name') for x in sheets]; rid='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
 def setcell(root,addr,val):
  c=root.xpath('.//m:c[@r=$a]',namespaces={'m':NS},a=addr)
  if not c:
   row=root.xpath('.//m:row[@r=$r]',namespaces={'m':NS},r=re.search(r'\d+',addr).group())[0]; c=[E.SubElement(row,Q('c'),r=addr)]
  c=c[0];
  for x in list(c):c.remove(x)
  c.attrib.pop('t',None)
  if isinstance(val,(int,float)):E.SubElement(c,Q('v')).text=str(val)
  elif val is not None:c.set('t','inlineStr');E.SubElement(E.SubElement(c,Q('is')),Q('t')).text=str(val)
 for i,sh in enumerate(list(sheets)):
  if i>=len(dates):sheets.remove(sh);continue
  date=dates[i];sh.set('name',date);sh.attrib.pop('state',None); path=targets[sh.get(rid)].lstrip('/');path=path if path.startswith('xl/') else 'xl/'+path; original=E.fromstring(src.read(path)); root=E.fromstring(src.read('xl/worksheets/sheet25.xml'));
  if original.find(Q('sheetPr')) is not None and root.find(Q('sheetPr')) is not None:
   cn=original.find(Q('sheetPr')).get('codeName');
   if cn:root.find(Q('sheetPr')).set('codeName',cn)
  for a in ['R3','R29','R45']:setcell(root,a,date)
  for t,sp in SPECS.items():
   row=sp['row']; day=next((r for r in s['rows'] if r['date']==date and r['type']==t),None); last=next((r for r in reversed(s['rows']) if r['date']<=date and r['type']==t),None); tags=','.join(day['tags']) if day else ''; qty=day['qty'] if day else 0
   setcell(root,'D'+str(row),tags or None);setcell(root,('Q' if t.startswith('QW') else 'K')+str(row),last['cum'] if last else 0)
   # Preserve counting formula except where source tags are unresolved.
   if day and len(day['tags'])!=qty:setcell(root,'E'+str(row),qty)
  patches[path]=E.tostring(root,encoding='UTF-8',xml_declaration=True)
 dn=wb.find(Q('definedNames'))
 if dn is not None:
  for x in list(dn):
   idx=x.get('localSheetId')
   if idx is not None:
    i=int(idx)
    if i>=len(dates):dn.remove(x);continue
    if x.text:x.text=x.text.replace(oldnames[i],dates[i])
 calc=wb.find(Q('calcPr'))
 if calc is not None:calc.set('fullCalcOnLoad','1');calc.set('forceFullCalc','1')
 for v in wb.findall('.//'+Q('workbookView')):v.set('activeTab','0');v.set('firstSheet','0')
 for x in list(rel):
  if x.get('Type','').endswith('/calcChain'):rel.remove(x)
 patches['xl/_rels/workbook.xml.rels']=E.tostring(rel,encoding='UTF-8',xml_declaration=True)
 patches['xl/workbook.xml']=E.tostring(wb,encoding='UTF-8',xml_declaration=True)
 with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
  for n in src.namelist():z.writestr(n,patches.get(n,src.read(n)))
 return out.getvalue()
class handler(BaseHTTPRequestHandler):
 def send(self,data,status=200,typ='application/json',name=None):
  self.send_response(status);self.send_header('Content-Type',typ);self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('X-Frame-Options','DENY');
  if status==401:self.send_header('WWW-Authenticate','Basic realm="KR Precast"')
  if name:self.send_header('Content-Disposition','attachment; filename="'+name+'"')
  self.end_headers();self.wfile.write(data if isinstance(data,bytes) else (data.encode() if isinstance(data,str) else json.dumps(data).encode()))
 def auth(self):
  pw=os.environ.get('SITE_PASSWORD',''); expected='Basic '+base64.b64encode(('owner:'+pw).encode()).decode();return bool(pw) and hmac.compare_digest(self.headers.get('Authorization',''),expected)
 def do_GET(self):
  if not self.auth():return self.send('Authentication required',401,'text/plain')
  try:
   q=parse_qs(urlparse(self.path).query); a=q.get('action',['home'])[0]
   if a=='home':return self.send((P/'index.html').read_bytes(),typ='text/html; charset=utf-8')
   raw,s=get()
   if a=='state':return self.send(s)
   if a=='backup':return self.send(raw,name='precast-backup.json')
   if a=='excel':
    start=q.get('from',[''])[0];end=q.get('to',['9999'])[0];dates=[d for d in s['dates'] if start<=d<=end];
    if len(dates)<=25:return self.send(export(s,dates),typ='application/vnd.ms-excel.sheet.macroEnabled.12',name='Precast_Report.xlsm')
    b=io.BytesIO()
    with zipfile.ZipFile(b,'w') as z:
     for i in range(0,len(dates),25):z.writestr('Precast_'+dates[i]+'.xlsm',export(s,dates[i:i+25]))
    return self.send(b.getvalue(),typ='application/zip',name='Precast_Reports.zip')
   return self.send({'error':'Unknown action'},404)
  except Exception as e:return self.send({'error':str(e)},400)
 def do_POST(self):
  if not self.auth():return self.send('Authentication required',401,'text/plain')
  try:
   if self.headers.get('Content-Type','').split(';')[0]!='application/json':raise ValueError('JSON required')
   n=int(self.headers['Content-Length']);
   if n>3000000:raise ValueError('Request too large')
   p=json.loads(self.rfile.read(n));raw,s=get();a=p.get('action');
   if a=='save':result=update(s,p)
   elif a=='mapping':
    for x in p['mapping']:
     if x['type'] not in SPECS or not 1<=int(x['tag'])<=SPECS[x['type']]['target'] or any(not isinstance(x[k],(int,float)) for k in ['x','y','w','h']) or min(x['w'],x['h'])<=0:raise ValueError('Invalid mapping')
    s['mapping']=p['mapping'];result=len(s['mapping'])
   elif a=='plan':s['plan']=p['plan'];result=1
   else:raise ValueError('Unknown action')
   commit(raw,s);return self.send({'changed':result})
  except Exception as e:return self.send({'error':str(e)},400)
