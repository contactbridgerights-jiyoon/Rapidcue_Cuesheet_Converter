import io,re,zipfile,datetime,math,copy
from lxml import etree as E
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel
from pathlib import Path
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def tag(n):return '{'+NS+'}'+n
def norm(v):return re.sub(r'\s+','',str(v or '')).upper()
def rawsec(v, fps=None):
 if isinstance(v,datetime.time):return v.hour*3600+v.minute*60+v.second+v.microsecond/1e6
 if isinstance(v,datetime.timedelta):return v.total_seconds()
 if isinstance(v,(int,float)):return v*86400
 m=re.fullmatch(r'(\d+):(\d{1,2}):(\d{1,2})(?:[.:;,](\d+))?',str(v).strip())
 if not m:raise ValueError('Invalid time: '+str(v))
 h,mi,se,f=m.groups()
 if int(mi)>=60 or int(se)>=60:raise ValueError('Invalid time: '+str(v))
 if fps is not None and f and int(f)>=fps:raise ValueError('Frame out of range')
 return int(h)*3600+int(mi)*60+int(se)+(int(f)/fps if f and fps else float('0.'+f) if f else 0)
def sec(v):return math.floor(rawsec(v)+.5)
def splitwriters(v, separators="/"):
 parts=[];buf=[];depth=0
 for ch in str(v or ''):
  if ch=='(':depth+=1
  elif ch==')':depth=max(0,depth-1)
  if ch in separators and depth==0:parts.append(''.join(buf).strip());buf=[]
  else:buf.append(ch)
 parts.append(''.join(buf).strip())
 return parts
# Explicit reviewable source-name splits; no generic surname guessing for aliases.
COMPACT_NAMES = {'JOHYERAN':('HYE RAN','JO'), 'KIMSEONGHYE':('SEONG HYE','KIM'), 'KIMSEOHUI':('SEO HUI','KIM'), 'CHOIBOYUN':('BO YUN','CHOI'), 'YUJIEUN':('JI EUN','YU'), 'KIMSEJONG':('SE JONG','KIM'), 'LEEJUNHYEONG':('JUN HYEONG','LEE'), 'PARKJUNHA':('JUN HA','PARK'), 'ODONGJUN':('DONG JUN','O'), 'KIMJIHWAN':('JI HWAN','KIM'), 'LEEGAYEONG':('GA YEONG','LEE')}
# Confirmed aliases and romanized Korean syllable evidence.
ALIASES = {'VERYBERRY','RARASWEET','NAIV','JAYINS','SPACECOWBOY','SOPHIYA','MAGICMANSION','JANNABIJH'}
KOREAN_GIVEN_SYLLABLE = re.compile(r'(?:[bcdfghjklmnpqrstvwxyz]{0,3})(?:ae|eo|eu|oe|ui|oo|ou|yeo|ye|ya|yo|yu|wae|wa|wo|we|wi|a|e|i|o|u)(?:ng|[gknmlrptbh])?', re.I)
def writer_base(n):
 # VENDORS member identifiers distinguish separate writers.
 if re.fullmatch(r'VENDORS\s*\([^)]*\)',n,re.I):return n
 return re.sub(r'\s*\([^)]*\)\s*$','',n).strip()

def splitname(n):
 if re.fullmatch(r'VENDORS\s*\([^)]*\)',n,re.I):return None,n,False
 n=writer_base(n)
 if norm(n) in COMPACT_NAMES:return (*COMPACT_NAMES[norm(n)],True)
 p=n.split(); surnames=set('JU JOO CHU CHOO KIM LEE PARK CHOI CHOE JEONG JUNG CHUNG JO CHO YOON YUN JANG CHANG LIM IM HAN SHIN SIN SEO SUH OH O KANG GANG KWON KWAN HWANG AHN AN SONG YOO YU RYU BAE BAI BYEON BYUN JEON CHUN NAM MOON MUN BANG HONG BAEK PAIK SON SOHN GO KO HA HEO HUH NO RO NA RA YANG HONG BAN NOH RHO ROH KOO GU KOH GOO HAH HUR HUH HUH NAH RAH RIM LYU LYOU YOU YOUN YOON JOUNG CHOUNG CHEONG CHONG CHEON CHON CHUNN SEONG SUNG SEUNG SEOL SUL SEOK SUK SEOKK SHIM SIM MIN MA MENG MAENG TAK TACK PYO PYEO GONG KONG HYEON HYUN HAM HAHM EOM UM UHM YEOM YUM YEO YUH YEOH JIN CHIN JI CHI GIL KIL GYE KY EUN EUNN BOK BONG BIN PAE PANG PYEON PYUN PYEON PAEK BAECK BAEG BAEG BAEK DO TO DONG NAMGUNG NAMGOONG HWANGBO HWANGPO JEGAL ZEGAL SEONU SUNWOO SEONWOO SAGONG SAKONG DOKGO DOKKO MOK MYUNG MYEONG OK WANG WEON WON WI WEE YONG YONGG GYEON KYUN PUNG POONG PUNG'.split())
 if norm(n) in ALIASES:return None,n,False
 # Three-token romanized Korean names retain the first token as surname when recognized.
 if len(p)>=2 and p[0].upper() in surnames:
  plausible = len(p)==3 and all(KOREAN_GIVEN_SYLLABLE.fullmatch(x) for x in p[1:])
  return ' '.join(p[1:]),p[0],not plausible if len(p)==3 else False
 if norm(n) in ('CLAUDEDEBUSSY','ANDYLOVE','GEORGFRIEDRICHHANDEL','WOLFGANGAMADEUSMOZART'):return ' '.join(p[:-1]),p[-1],False
 if len(p)>1 and not re.search(r'[가-힣]',n):return ' '.join(p[:-1]),p[-1],True
 return None,n,bool(re.search(r'[가-힣]',n))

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

def convert(source,template, frame_rate=24):
 if frame_rate not in (None,24,25,30,50,60):raise ValueError('Unsupported frame rate')
 w=load_workbook(io.BytesIO(source),data_only=True,read_only=True); info=w['작품정보']; master=w['관리작가 정보']; sheets=[s for s in w if s.title not in ('작품정보','관리작가 정보')]; s=next((s for s in sheets if s.title.lower()=='eng'),None)
 if s is None:
  if len(sheets)!=1:raise ValueError('영문 큐시트를 식별할 수 없습니다.')
  s=sheets[0]
 meta={str(r[1]).strip().rstrip(':'):r[2] for r in info.iter_rows(max_col=3,values_only=True) if r[1]}
 def clean(x):
  return None if x is None or str(x).strip() in ('','공란') else str(x).strip()
 rows=list(master.values)
 def table(headers):
  for i,r in enumerate(rows):
   h={str(x).strip():j for j,x in enumerate(r) if x is not None}
   if all(k in h for k in headers):
    for rr in rows[i+1:]:
     if not clean(rr[h[headers[0]]]):break
     yield {k:clean(rr[h[k]]) for k in headers}
    return
  raise ValueError('관리작가 정보 표 누락: '+', '.join(headers))
 names={}; rules={}; selectors=[]
 direct_headers=['작가명','Writer LN','Writer FN','PR Affiliation','관리 여부','Publisher','Publisher Affiliation']
 sp_headers=['작가명','Writer LN','Writer FN','PR Affiliation','관리 여부','SP Publisher']
 def has_headers(headers):
  return any(set(headers)<= {str(x).strip() for x in r if x is not None} for r in rows)
 direct=has_headers(direct_headers)
 publishers={} if direct else {norm(r['출판사명']):re.sub(r'^\d+\s*-\s*','',r['PR Affiliation'] or '') or None for r in table(['구분','출판사명','PR Affiliation']) if r['구분']=='SP'}
 for rec in table(direct_headers if direct else sp_headers):
  if rec['작가명']=='그 외 작가':continue
  ln,fn=rec['Writer LN'],rec['Writer FN']
  pub=rec['Publisher'] if direct else rec['SP Publisher']
  pubpro=(re.sub(r'^\d+\s*-\s*','',rec['Publisher Affiliation'] or '') or None) if direct else publishers.get(norm(pub))
  item=(fn,ln,rec['PR Affiliation'],rec['관리 여부']=='O',pub,pubpro)
  for key in (rec['작가명'],' '.join(x for x in (ln,fn) if x)):
   if not key:continue
   k=norm(key)
   if k in names and names[k]!=item:raise ValueError('중복 작가 매칭: '+key)
   names[k]=item
 # Identity matching is separate from output spelling.
 if norm('이가영') in names:
  names['LEEGAYEONG']=names[norm('이가영')]
 for rec in table(['Case','작가 구성','Writer Share 입력 규칙']):
  rules[rec['Case']]=rec
 legacy=False
 if not any('규칙 ID' in r for r in rows):
  expected=[[50],[25,25],[25,12.5],[25,25],[25,25]]
  if all([float(x) for x in re.findall(r'(\d+(?:\.\d+)?)\s*%',rules.get(f'W{i:02d}',{}).get('Writer Share 입력 규칙',''))]==v for i,v in enumerate(expected,1)) and norm('하근영') in names:
   legacy=True
   selectors.append((names[norm('하근영')],[]))
  else:raise ValueError('Share 적용 조건 누락: S01 확인 필요')
 for rec in ([] if legacy else table(['규칙 ID','적용 조건','적용 Share 규칙'])):
  m=re.fullmatch(r'(.+?)이?\s*해당\s*Cue에\s*참여한\s*경우',rec['적용 조건'] or '',re.I)
  # Also support the Korean subject particle 가.
  if not m:raise ValueError('지원하지 않는 Share 적용 조건: '+str(rec))
  anchor=m.group(1).strip().removesuffix('가') if norm(m.group(1)) not in names else m.group(1).strip()
  anchor_rec=names.get(norm(anchor))
  if not anchor_rec:raise ValueError('기준 작가 미등록: '+anchor)
  ids=re.fullmatch(r'(W\d+)\s*[~～-]\s*(W\d+)',rec['적용 Share 규칙'] or '')
  if not ids:raise ValueError('지원하지 않는 Share 규칙 범위: '+str(rec))
  start,end=(int(x[1:]) for x in ids.groups()); group=[rules.get(f'W{i:02d}') for i in range(start,end+1)]
  if len(group)!=6 or any(x is None for x in group):raise ValueError('Share 세부 규칙 6개 필요: '+str(rec))
  # Supported pattern: solo, 1/2/3/N co-writers, manual exception.
  for j,g in enumerate(group[:5]):
   nums=[float(x) for x in re.findall(r'(\d+(?:\.\d+)?)\s*%',g['Writer Share 입력 규칙'] or '')]
   expected=[100] if j==0 else [50,50 if j in (1,3,4) else 25]
   if nums!=expected:raise ValueError('지원하지 않는 Share 계산식: '+str(g))
  selectors.append((anchor_rec,group))
 def share_for(writers,records,exception):
  if exception:return [None]*len(writers),True
  matches=[i for anchor,_ in selectors for i,rec in enumerate(records) if rec is not None and rec==anchor]
  if not matches:return [None]*len(writers),True
  if len(matches)!=1 or any(not n for n in writers):return [None]*len(writers),True
  if len(writers)==1:return [1.0],False
  # Allocate integer basis points so displayed percentages sum to 100.00%.
  q,rem=divmod(5000,len(writers)-1); out=[]
  for i in range(len(writers)):
   if i==matches[0]:out.append(.5)
   else:out.append((q+int(rem>0))/10000);rem=max(0,rem-1)
  return out,False
 episodes={}; ep=None; cols={}; pending=None; korean_layout=False
 aliases={'title':'title of song','in':'time in','out':'time out','inst/voc구분':'i/v','inst/voc':'i/v','i/v':'i/v','음원명':'title of song','tcin':'time in','tcout':'time out','dur':'duration','작곡가':'composer'}
 for i,r in enumerate(s.iter_rows(max_col=30,values_only=True),1):
  h={aliases.get(re.sub(r'\s+','',str(x)).lower(),str(x).strip().lower()):j for j,x in enumerate(r) if x is not None}
  if {'title of song','time in','time out','duration','publisher','lyricist','arrangement','i/v'} <= h.keys() and 'composer' not in h and h['duration']==4 and r[5] is None and norm(r[6])=='PUBLISHER':h['composer']=5
  if {'title of song','time in','time out','composer'} <= h.keys():
   korean_layout=any(norm(x)=='음원명' for x in r)
   marker=re.fullmatch(r'EP\s*\.?\s*(\d+)',str(r[0] or '').strip(),re.I)
   if marker:ep=int(marker.group(1));pending=None
   elif pending is not None:ep=pending;pending=None
   elif ep is None:ep=1
   episodes.setdefault(ep,[]);cols=h;continue
  label=str(r[0] or '').strip()
  nonempty=[str(x).strip() for x in r if x is not None and str(x).strip()]
  if len(nonempty)==1 and re.fullmatch(r'EP\s*\.?\s*\d+',nonempty[0],re.I):label=nonempty[0]
  m=re.fullmatch(r'EP\s*\.?\s*(\d+)',label,re.I)
  if m and {'title of song','time in','time out','composer'} <= h.keys():pass
  if m:
   pending=int(m.group(1));cols={};continue
  if label and all(x is None or str(x).strip()=='' for x in r[1:]):
   m=re.fullmatch(r'[^\n]+?\s+(\d+)\s*(?:회|화)?',label)
   if m:pending=int(m.group(1));cols={};continue
  if ep is not None and cols and re.fullmatch(r'#?\d+(?:\.0)?',label):
   episodes[ep].append((i,{**{k:r[j] for k,j in cols.items()}, '_korean_layout':korean_layout}))
 if not episodes or not any(episodes.values()):raise ValueError('EP 또는 큐시트 헤더 없음')
 mapping={'Cue Sheet Classification':'D4','Date Prepared':'D5','Initial Airdate':'D8','Category':'D9','Version':'D10','Network/Source':'D11','Program (series, film, etc.) Title':'N4','Program Title AKA(s)':'N5','Episode Title AKA(s)':'N7','Production Number':'N9','Production Company':'N11','Mailing Address':'N12','Cue Sheet Prepared By':'N13','Email Address':'N14'}
 required={'Cue Sheet Classification','Date Prepared','Category','Version','Program (series, film, etc.) Title','Cue Sheet Prepared By','Email Address'}
 results=[]
 for ep,cues in episodes.items():
  v={a:meta.get(k) for k,a in mapping.items()}; y=set(); issues=[];row=20;total=0
  episode_fps=frame_rate
  if any(c.get('_korean_layout') for _,c in cues):
   suffixes=[int(m.group(1)) for _,c in cues for k in ('time in','time out') if (m:=re.fullmatch(r'\d+:\d{1,2}:\d{1,2}[.:](\d{2})',str(c.get(k))))]
   if frame_rate is not None and suffixes and max(suffixes)>=frame_rate and max(suffixes)<100:
    episode_fps=None
    issues.append('회차 시간 기준: 100분의 1초로 추정 (프레임 범위 초과; 원본 확인 필요)')
   else:issues.append(f'신규 양식 시간 기준: {frame_rate}fps (가정, 원본 확인 필요)')
  if legacy:issues.append('구형 EBR 50% Share 표 감지: 합의된 RapidCue 100% 규칙 적용. W06 예외 별도 확인 필요.')
  def flag(a,msg):y.add(a);issues.append(f'{a}: {msg}')
  for k in required:
   if not meta.get(k):flag(mapping[k],'필수 정보 누락')
  v.update(N6=ep,N8=ep,D13=70,F13=0)
  for seq,(source_row,c) in enumerate(cues,1):
   def put(col,val,r=None):v[f'{col}{row if r is None else r}']=val
   title=c.get('title of song');put('B',title)
   if not title:flag(f'B{row}','곡명 누락')
   usage={'I':'BI','V':'BV'}.get(norm(c.get('i/v')));put('C',usage)
   if not usage:flag(f'C{row}','Usage 확인')
   try:
    if frame_rate is None and c.get('_korean_layout') and any(re.search(r'[.:]\d{2}$',str(c.get(k))) and len(re.split(r'[:.]',str(c.get(k))))==4 for k in ('time in','time out')):
     raise ValueError('Frame rate unconfirmed')
    fps=episode_fps if c.get('_korean_layout') else None
    ra,rb=rawsec(c.get('time in'),fps),rawsec(c.get('time out'),fps)
    a,b=math.floor(ra+.5),math.floor(rb+.5)
    if ra<0 or rb<=ra or b>=36000:raise ValueError()
    if b==a:b=a+1
    if b>=36000:raise ValueError()
    for col,val in zip('DEFGHI',(a//3600,a//60%60,a%60,b//3600,b//60%60,b%60)):put(col,val)
    total+=b-a
   except Exception:
    for col in 'DEFGHI':flag(f'{col}{row}','시간 확인 (신규 양식은 프레임레이트 확인 필요)' if c.get('_korean_layout') else '시간 확인')
   writers=splitwriters(c.get('composer'), '/,')
   records=[names.get(norm(n)) or names.get(norm(writer_base(n))) for n in writers]
   exception=norm(c.get('share exception')) in ('Y','O','YES','W06','TRUE','1')
   shares,share_review=share_for(writers,records,exception)
   if any(x is not None for x in shares) and (any(x is None for x in shares) or not math.isclose(sum(shares),1.0,abs_tol=1e-9)):
    raise ValueError(f'EP {ep} Seq {seq}: Writer Share must total 100%')
   for j,n in enumerate(writers):
    r=row+j;rec=records[j];alias=re.match(r'^(.+?)\s*\([^)]*\)\s*$',n)
    if rec:
     fn,ln,pro,ok,pub,pubpro=rec; uncertain=False
     if norm(n)=='LEEGAYEONG':fn,ln,uncertain=splitname(n)
     if norm(writer_base(n)) in ALIASES:
      fn,ln=None,writer_base(n)
    else:fn,ln,uncertain=splitname(n);pro=None;ok=False;pub=None;pubpro=None
    put('L','Composer',r);put('M',fn or None,r);put('N',ln or None,r);put('Q',pro,r);put('R',shares[j],r)
    if not n or uncertain:flag(f'N{r}','작가명 확인');flag(f'M{r}','작가명 확인')
    if ok and not pro:flag(f'Q{r}','Writer PRO 수동 확인')
    if share_review and shares[j] is None:flag(f'R{r}','수동 지분 확인')
    pr=row+len(writers)+j;put('L','Publisher',pr);put('R',shares[j],pr)
    if ok:
     put('O',pub,pr);put('Q',pubpro,pr)
     if not pub:flag(f'O{pr}','Publisher 누락')
     if not pubpro:flag(f'Q{pr}','Publisher PRO 확인')
    else:put('O','UNKNOWN PUBLISHER',pr)
    if share_review and shares[j] is None:flag(f'R{pr}','수동 지분 확인')
   row+=2*len(writers)
  if row>1000:raise ValueError(f'EP {ep}: 템플릿 980행 초과')
  if total>4200:flag('D14','음악 사용 시간 70분 초과');flag('F14','음악 사용 시간 70분 초과')
  name=re.sub(r'\s+','_',re.sub(r'\s*\([^)]*\)','',str(v.get('N4') or 'UNTITLED')).strip());name=re.sub(r'[^\w.-]','_',name)
  results.append((ep,f'{name}_{ep}.xlsx',patch(template,v,y),len(cues),issues))
 return results
