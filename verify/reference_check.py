# VBA v2.0과 같은 규칙의 독립 구현 → 정답지
import os, collections, re, csv, sys
ROOT=sys.argv[1]
CFG=dict(pat=['*.csv','*.txt'],nom=3000,capmax=1.2,ref=3,fail=0.8,cew=0.995,tmax=45,tvmin=-40,tvmax=100,tgt=500,win=20)
MAP={0:"Cell_ID|Cell ID|CellID|Barcode|Cell Barcode|Serial|Serial No|셀ID|셀 ID|셀번호|바코드",
1:"Channel|CH|Chan|Channel No|Channel_No|채널|채널번호",2:"Cycler|Equipment|Equipment ID|Tester|Machine|장비|장비ID|장비명",
3:"Cycle|Cycle_Index|Cycle Index|CycleNo|Cycle No|Cycle_No|사이클|사이클번호",
4:"Charge_mAh|Charge Capacity(mAh)|Charge_Capacity(mAh)|Chg Capacity (mAh)|Charge Capacity(Ah)|Charge_Capacity(Ah)|Chg Capacity (Ah)|충전용량(mAh)|충전용량(Ah)",
5:"Discharge_mAh|Discharge Capacity(mAh)|Discharge_Capacity(mAh)|DChg Capacity (mAh)|Discharge Capacity(Ah)|Discharge_Capacity(Ah)|DChg Capacity (Ah)|방전용량(mAh)|방전용량(Ah)",
6:"Temp_C|Temp|Temperature|Temperature (degC)|Max Temp(C)|Max_Temperature(C)|Cell Temp|온도|최고온도|셀온도",
7:"Test_Date|Date|DateTime|Date Time|End Time|Timestamp|시험일시|일시|종료시간"}
norm=lambda s:''.join(c for c in s.lower() if c.isascii() and c.isalnum() or '\uac00'<=c<='\ud7a3')
ALIAS={}
for f,a in MAP.items():
    for x in a.split('|'):
        k=norm(x)
        if k and k not in ALIAS: ALIAS[k]=f
def unit(h):
    h=h.lower()
    if 'mah' in h: return 1
    return 1000 if ('(ah)' in h or '[ah]' in h or h.endswith('_ah') or h.endswith(' ah')) else 1
def split(s,d):
    if '"' not in s: return [x.strip() for x in s.split(d)]
    out=[];cur='';q=False;i=0
    while i<len(s):
        ch=s[i]
        if ch=='"':
            if q and s[i+1:i+2]=='"': cur+='"';i+=1
            else: q=not q
        elif ch==d and not q: out.append(cur.strip());cur=''
        else: cur+=ch
        i+=1
    out.append(cur.strip()); return out
def num(s,d):
    s=s.strip().replace(' ','')
    if d!=',': s=s.replace(',','.')
    if not s or ',' in s: return None
    try: return float(s)
    except: return None
def decode(b):
    try:
        t=b.decode('utf-8')
        if any(x>127 for x in b): return t.lstrip('\ufeff')
    except UnicodeDecodeError: pass
    return b.decode('cp949')
issues=[]; add=lambda *a: issues.append(a)
files=[]
for dp,_,fs in os.walk(ROOT):
    for f in fs:
        if f.lower().startswith('~$'): continue
        if any(re.fullmatch(p.replace('.',r'\.').replace('*','.*'),f.lower()) for p in CFG['pat']): files.append(os.path.relpath(os.path.join(dp,f),ROOT))
files.sort(key=lambda p:p.lower().replace(os.sep,'\x01'))
MIS=[0]; MIX=[]
buf=[]; seen={}; capMax=CFG['nom']*CFG['capmax']
for rel in files:
    b=open(os.path.join(ROOT,rel),'rb').read()
    if not b: add(rel,'빈 파일'); continue
    lines=decode(b).replace('\r','').split('\n')
    hdr=None
    for i in range(min(len(lines),50)):
        for d in [',','\t',';']:
            hv=split(lines[i],d); col=[-1]*8; uf=[1]*8
            for j,h in enumerate(hv):
                k=norm(h)
                if k in ALIAS and col[ALIAS[k]]<0: col[ALIAS[k]]=j; uf[ALIAS[k]]=unit(h)
            if col[3]>=0 and col[5]>=0: hdr=(i,d,col,uf,len(hv)); break
        if hdr: break
    if not hdr: add(rel,'헤더 미검출'); continue
    hi,d,col,uf,nh=hdr; meta=['']*8
    for s in lines[:hi]:
        def trym(k,v):
            if not k or not v or k not in ALIAS: return False
            f=ALIAS[k]
            if f in (0,1,2):
                if not meta[f]: meta[f]=v
                return True
            return False
        p=s.find(':')
        if p>0 and trym(norm(s[:p]),s[p+1:].strip().strip('"').strip()): continue
        pa=split(s,d)
        if len(pa)>=2: trym(norm(pa[0]),pa[1])
    stem=os.path.splitext(os.path.basename(rel))[0]
    cycler=meta[2] or stem.split('_')[0]
    fixed=''
    if col[0]<0:
        fixed=meta[0]
        if not fixed: fixed=stem; add(rel,'ID 대체')
    hasC=col[4]>=0; hasT=col[6]>=0; same=0; nmis=0; ndd=0
    for ln in lines[hi+1:]:
        if not ln.strip(): continue
        v=split(ln,d)
        if all(x=='' for x in v): continue
        if len(v)<nh: add(rel,'형식 오류'); continue
        k=norm(v[col[3]])
        if k and ALIAS.get(k)==3: continue
        cid=v[col[0]] if col[0]>=0 else fixed
        if not cid: add(rel,'ID 누락'); continue
        cy=num(v[col[3]],d); dc=num(v[col[5]],d)
        if cy is None or dc is None: add(rel,'수치 오류'); continue
        ch=None
        if hasC:
            ch=num(v[col[4]],d)
            if ch is None: add(rel,'수치 오류'); continue
            ch*=uf[4]
        dc*=uf[5]
        if cy<0 or dc<=0 or dc>capMax or (hasC and ch<=0): add(rel,'범위 이탈'); continue
        tv=None; ti=''
        if hasT:
            t=num(v[col[6]],d)
            if t is None: ti='온도 누락'
            elif t<CFG['tvmin'] or t>CFG['tvmax']: ti='온도 이상값'
            else: tv=t
        key=(cid.lower(),int(round(cy)))
        row=dict(cid=cid,cyc=cy,chg=ch,dch=dc,ce=(dc/ch if hasC else None),t=tv,cycler=cycler)
        ndd+=1
        if key in seen:
            j=seen[key]
            if buf[j]['dch']==dc and buf[j]['chg']==ch: same+=1; continue
            nmis+=1
            if nmis<=5: add(rel,'중복(값 불일치)')
            buf[j]=row
        else:
            seen[key]=len(buf); buf.append(row)
        if ti: add(rel,ti)
    if same: add(rel,'동일 중복')
    if nmis>5: add(rel,'중복(값 불일치)')
    MIS[0]+=nmis
    if ndd and nmis/ndd>=0.05: MIX.append(f"{rel} ({nmis/ndd:.0%})")
g=collections.defaultdict(list)
for r in buf: g[r['cid'].lower()].append(r)
out=[]
for _,rs in g.items():
    rs.sort(key=lambda r:r['cyc']); n=len(rs)
    r0=next((j for j,r in enumerate(rs) if r['cyc']>=CFG['ref']),0)
    ref=rs[r0]['dch']; last=rs[-1]; ret=last['dch']/ref
    s0=max(n-CFG['win'],r0); seg=rs[s0:]; w=len(seg)
    xs=[r['cyc'] for r in seg]; ys=[r['dch']/ref for r in seg]
    sx,sy=sum(xs),sum(ys); sxx=sum(x*x for x in xs); sxy=sum(x*y for x,y in zip(xs,ys))
    slope=(w*sxy-sx*sy)/(w*sxx-sx*sx)
    ces=[r['ce'] for r in seg if r['ce'] is not None]; ce=sum(ces)/len(ces) if ces else None
    ts=[r['t'] for r in rs if r['t'] is not None]; mt=max(ts) if ts else None
    eol=None
    if ret<CFG['fail']: es='도달'
    elif slope<0: eol=round(last['cyc']+(ret-CFG['fail'])/(-slope)); es=eol
    else: es='열화 추세 없음'
    fail=ret<CFG['fail'] or (mt is not None and mt>CFG['tmax'])
    watch=(ce is not None and ce<CFG['cew']) or (eol is not None and 0<eol<CFG['tgt'])
    j='Fail' if fail else 'Watch' if watch else 'Pass'
    out.append((rs[0]['cid'],last['cycler'],int(last['cyc']),round(ret,4),round(ce,5) if ce else 'N/A',es,mt,j))
rank={'Fail':1,'Watch':2,'Pass':3}; out.sort(key=lambda r:(rank[r[7]],r[3]))
with open(sys.argv[2],'w',newline='',encoding='utf-8-sig') as fh:
    w=csv.writer(fh); w.writerow(['Cell_ID','Cycler','최종 Cycle','용량유지율','최근 평균 CE','예상 EOL(cycle)','최고온도(℃)','판정']); w.writerows(out)
print('mismatch rows',MIS[0],'mix files',MIX)
print('files',len(files),'valid rows',len(buf),'cells',len(out),'issue lines',len(issues))
print(collections.Counter(i[1] for i in issues))
print(collections.Counter(r[7] for r in out))
for r in out[:8]: print(r)
