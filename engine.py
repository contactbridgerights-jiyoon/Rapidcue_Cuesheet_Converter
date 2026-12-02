import io,re,zipfile,datetime,math,copy
from lxml import etree as E
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel
from pathlib import Path
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def tag(n):return '{'+NS+'}'+n
def norm(v):return re.sub(r'\s+','',str(v or '')).upper()
def sec(v):
 if isinstance(v,datetime.time):return math.floor(v.hour*3600+v.minute*60+v.second+v.microsecond/1e6+.5)
 if isinstance(v,datetime.timedelta):return math.floor(v.total_seconds()+.5)
 if isinstance(v,(int,float)):return math.floor(v*86400+.5)
 h,m,s=map(float,str(v).split(':'));return math.floor(h*3600+m*60+s+.5)
def splitname(n):
 p=n.split(); surnames=set('KIM LEE PARK CHOI CHOE JEONG JUNG CHUNG JO CHO YOON YUN JANG CHANG LIM IM HAN SHIN SIN SEO SUH OH O KANG GANG KWON KWAN HWANG AHN AN SONG YOO YU RYU BAE BAI BYEON BYUN JEON CHUN NAM MOON MUN BANG HONG BAEK PAIK SON SOHN GO KO HA HEO HUH NO RO NA RA YANG HONG BAN'.split())
 if len(p)==3 and p[0].upper() in surnames:return ' '.join(p[1:]),p[0],False
 return n,None,len(p)>1 and '(' not in n

def patch(template,values,yellow):
 with zipfile.ZipFile(io.BytesIO(template)) as z:
  root=E.fromstring(z.read('xl/worksheets/sheet1.xml')); styles=E.fromstring(z.read('xl/styles.xml'))
  cells={c.get('r'):c for c in root.iter(tag('c'))}; fills=styles.find(tag('fills')); xfs=styles.find(tag('cellXfs'))
  fill=E.SubElement(fills,tag('fill')); pat=E.SubElement(fill,tag('patternFill'),patternType='solid'); E.SubElement(pat,tag('fgColor'),rgb='FFFFFF00'); E.SubElement(pat,tag('bgColor'),indexed='64'); fills.set('count',str(len(fills))); cache={}
  for addr in set(values)|set(yellow):
   c=cells.get(addr)
   if c is None:raise ValueError('Template cell missing: '+addr)
   if addr in values:
    if c.find(tag('f')) is not None:raise ValueError('Formula overwrite: '+addr)
    for child in list(c):c.remove(child)
    v=values[addr];c.attrib.pop('t',None)
    if isinstance(v,(datetime.datetime,datetime.date)):v=to_excel(v)
    if isinstance(v,(int,float)):E.SubElement(c,tag('v')).text=str(v)
    elif v is not None:c.set('t','inlineStr');E.SubElement(E.SubElement(c,tag('is')),tag('t')).text=str(v)
   if addr in yellow:
    old=int(c.get('s','0'))
    if old not in cache:
     xf=copy.deepcopy(xfs[old]);xf.set('fillId',str(len(fills)-1));xf.set('applyFill','1');cache[old]=len(xfs);xfs.append(xf)
    c.set('s',str(cache[old]))
  xfs.set('count',str(len(xfs))); out=io.BytesIO()
  with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as o:
   for item in z.infolist():o.writestr(item,E.tostring(root if item.filename=='xl/worksheets/sheet1.xml' else styles,encoding='UTF-8',xml_declaration=True) if item.filename in ('xl/worksheets/sheet1.xml','xl/styles.xml') else z.read(item.filename))
 return out.getvalue()

def convert(source,template):
 w=load_workbook(io.BytesIO(source),data_only=True); info=w['작품정보']; master=w['관리작가 정보']; sheets=[s for s in w if s.title not in ('작품정보','관리작가 정보')]; s=next((s for s in sheets if s.title.lower()=='eng'),None)
 if s is None:
  if len(sheets)!=1:raise ValueError('영문 큐시트를 식별할 수 없습니다.')
  s=sheets[0]
 meta={str(r[1]).strip().rstrip(':'):r[2] for r in info.iter_rows(max_col=3,values_only=True) if r[1]}
 names={}; active=False
 for r in master.iter_rows(max_col=10,values_only=True):
  if r[1]=='작가명':active=True;continue
  if active and (not r[1] or r[1]=='그 외 작가'):break
  if active:
   ln,fn=r[2],r[3]; names[norm(' '.join(str(x) for x in (ln,fn) if x))]=(fn or ln,ln if fn else None,r[5],r[6]=='O')
 episodes={}; ep=None; cols={}
 for i,r in enumerate(s.iter_rows(max_col=30,values_only=True),1):
  m=re.fullmatch(r'EP\s*\.?\s*(\d+)',str(r[0] or '').strip(),re.I)
  if m or (ep is None and any(str(x).strip().lower()=='title of song' for x in r)):
   ep=int(m.group(1)) if m else 1;episodes.setdefault(ep,[]);cols={str(x).strip().lower():j for j,x in enumerate(r) if x};continue
  if ep is not None and ('title of song' in cols) and (r[cols['title of song']] is not None or re.fullmatch(r'#?\d+',str(r[0] or ''))):episodes[ep].append((i,{k:r[j] for k,j in cols.items()}))
 if not episodes:raise ValueError('EP 또는 큐시트 헤더 없음')
 mapping={'Cue Sheet Classification':'D4','Date Prepared':'D5','Initial Airdate':'D8','Category':'D9','Version':'D10','Network/Source':'D11','Program (series, film, etc.) Title':'N4','Program Title AKA(s)':'N5','Episode Title AKA(s)':'N7','Production Number':'N9','Production Company':'N11','Mailing Address':'N12','Cue Sheet Prepared By':'N13','Email Address':'N14'}
 required={'Cue Sheet Classification','Date Prepared','Category','Version','Program (series, film, etc.) Title','Cue Sheet Prepared By','Email Address'}
 results=[]
 for ep,cues in episodes.items():
  v={a:meta.get(k) for k,a in mapping.items()}; y=set(); issues=[];row=20;total=0
  def flag(a,msg):y.add(a);issues.append(f'{a}: {msg}')
  for k in required:
   if not meta.get(k):flag(mapping[k],'필수 정보 누락')
  v.update(N6=ep,N8=ep,D13=70,F13=0)
  for source_row,c in cues:
   def put(col,val,r=None):v[f'{col}{row if r is None else r}']=val
   title=c.get('title of song');put('B',title)
   if not title:flag(f'B{row}','곡명 누락')
   usage={'I':'BI','V':'BV'}.get(norm(c.get('i/v')));put('C',usage)
   if not usage:flag(f'C{row}','Usage 확인')
   try:
    a,b=sec(c.get('time in')),sec(c.get('time out'))
    if a<0 or b<a or b>=36000:raise ValueError()
    for col,val in zip('DEFGHI',(a//3600,a//60%60,a%60,b//3600,b//60%60,b%60)):put(col,val)
    total+=b-a
   except Exception:flag(f'D{row}','시간 확인');flag(f'G{row}','시간 확인')
   writers=[x.strip() for x in str(c.get('composer') or '').split('/') if x.strip()] or ['']; lead=[norm(x)=='HAGEUNYEONG' for x in writers]; shares=[(1 if len(writers)==1 else .5 if l else .5/(len(writers)-1)) if sum(lead)==1 else None for l in lead]; managed=[]
   for j,n in enumerate(writers):
    r=row+j; rec=names.get(norm(n)); fn,ln,pro,ok=rec if rec else (*splitname(n)[:2],None,False);managed.append(ok)
    put('L','Composer',r);put('M',fn or None,r);put('N',ln,r)
    if not n:flag(f'M{r}','작가명 누락')
    elif not rec and splitname(n)[2]:flag(f'M{r}','영문명 분리 확인')
    if ok:
     put('Q',pro,r);put('R',shares[j],r)
     if not pro:flag(f'Q{r}','PRO 누락')
     if shares[j] is None:flag(f'R{r}','수동 지분 확인')
   for j,ok in enumerate(managed):
    r=row+len(writers)+j;put('L','Publisher',r)
    if ok:
     put('O','BRIDGERIGHTS A',r);put('Q','ASCAP',r);put('R',shares[j],r)
     if shares[j] is None:flag(f'R{r}','수동 지분 확인')
   row+=2*len(writers)
  if row>1000:raise ValueError(f'EP {ep}: 템플릿 980행 초과')
  if total>4200:flag('D14','음악 사용 시간 70분 초과');flag('F14','음악 사용 시간 70분 초과')
  name=re.sub(r'\s+','_',re.sub(r'\s*\([^)]*\)','',str(v.get('N4') or 'UNTITLED')).strip());name=re.sub(r'[^\w.-]','_',name)
  results.append((ep,f'{name}_{ep}.xlsx',patch(template,v,y),len(cues),issues))
 return results
