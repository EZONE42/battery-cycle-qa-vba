# v2 실제형 더미데이터: 장비 3종 형식 + 누적 내보내기 + 노이즈 파일
import random, math, datetime, os
random.seed(20261218)
import sys
OUT=sys.argv[1] if len(sys.argv)>1 else 'sample_data/input'
os.makedirs(OUT+'/CYC03',exist_ok=True)
NCYC={'CYC01':300,'CYC02':300,'CYC03':300,'CYC04':260}
special={('CYC01',3):'watch_fade',('CYC02',6):'watch_fade',('CYC04',2):'watch_fade',
         ('CYC02',2):'fail_knee',('CYC03',7):'fail_knee',('CYC03',4):'ce_low',('CYC01',8):'temp_spike'}
start={'CYC01':datetime.datetime(2026,9,1,9),'CYC02':datetime.datetime(2026,9,1,9),
       'CYC03':datetime.datetime(2026,9,2,10),'CYC04':datetime.datetime(2026,9,7,14)}
def series(cy,ch):
    prof=special.get((cy,ch),'normal'); c0=3000+random.gauss(0,15); rows=[]
    for c in range(1,NCYC[cy]+1):
        r=1-0.0035*math.sqrt(c)-0.00005*c
        if c<=3: r-= (0.006,0.003,0.001)[c-1]            # 화성(활성화) 구간: 초기 용량 상승
        if cy in('CYC01','CYC02') and 150<=c<160: r+=0.006*math.exp(-(c-150)/3)  # 휴지 후 용량 회복
        if prof=='watch_fade': r-=0.00025*c
        if prof=='fail_knee' and c>180: r-=0.0000125*(c-180)**2
        d=c0*r+random.gauss(0,2.5)
        ce=(0.86,0.985,0.995)[c-1] if c<=3 else min(0.9999,(0.9930 if prof=='ce_low' else 0.9986)+random.gauss(0,0.0002))
        t=25+0.5*math.sin(c/3.3)+2.0+random.gauss(0,0.4)    # 챔버 25℃ + 일주기 + 발열
        if prof=='temp_spike' and c==250: t=47.5
        ts=start[cy]+datetime.timedelta(hours=6.5*c)
        rows.append(dict(c=c,chg=d/ce,dch=d,t=t,ts=ts))
    return rows
cid=lambda cy,ch: f"NCM811-B2612-{(int(cy[-1])-1)*8+ch:03d}"
data={(cy,ch):series(cy,ch) for cy in NCYC for ch in range(1,9)}

# ---- 형식 A: 장비 통합 CSV(mAh, 쉼표, CRLF), 채널 블록마다 헤더 반복 / 전일 누적본 ----
def typeA(cy,upto,fname,bom=False,quote=False,extra=False,mods=None):
    hdr=['Channel','Cell_ID','Cycle','Test_Date','Charge_mAh','Discharge_mAh','Temp_C']+(['Voltage_V','Energy_Wh'] if extra else [])
    out=[]
    for ch in range(1,9):
        out.append(hdr[:])
        for r in data[(cy,ch)][:upto]:
            row=[str(ch),cid(cy,ch),str(r['c']),r['ts'].strftime('%Y-%m-%d %H:%M'),f"{r['chg']:.1f}",f"{r['dch']:.1f}",f"{r['t']:.1f}"]
            if extra: row+=[f"{3.62-0.0002*r['c']:.3f}",f"{r['dch']*3.62/1000:.2f}"]
            out.append(row)
    if mods: mods(out)
    q=(lambda s:f'"{s}"') if quote else (lambda s:s)
    txt='\r\n'.join(','.join(q(x) for x in row) for row in out)+'\r\n'
    open(f"{OUT}/{fname}",'wb').write((b'\xef\xbb\xbf' if bom else b'')+txt.encode('utf-8'))
def find(out,ch,c): return next(i for i,r in enumerate(out) if r[0]==str(ch) and r[2]==str(c))
def mod17(out):   # 전일본의 1개 값은 이후 재계산되어 오늘본과 다름
    out[find(out,2,120)][5]=f"{float(out[find(out,2,120)][5])-5:.1f}"
typeA('CYC01',292,'CYC01_20261217.csv',mods=mod17)
typeA('CYC01',300,'CYC01_20261218.csv')
def mod02(out):
    for ch,c in [(1,50),(3,120),(4,200)]: out[find(out,ch,c)][6]=''
    out[find(out,5,77)][5]='ERR'
    for ch,c in [(7,33),(7,34)]: out[find(out,ch,c)][6]='-999.0'   # 센서 단선
typeA('CYC02',300,'CYC02_20261218.csv',bom=True,quote=True,extra=True,mods=mod02)

# ---- 형식 B: 채널별 파일(하위 폴더), 메타데이터 블록, Ah 단위, 불필요 열 포함, LF ----
for ch in range(1,9):
    meta=[f"Test Name: B2612_CycleLife_1C1C",f"Equipment: CYC03",f"Channel: {ch}"]
    if ch!=5: meta.append(f"Cell ID: {cid('CYC03',ch)}")
    meta+= [f"Start Time: {start['CYC03']:%Y-%m-%d %H:%M:%S}","Protocol: CC-CV 1C / CC 1C, 4.2-2.8V",""]
    lines=meta+["Cycle Index,Chg Capacity (Ah),DChg Capacity (Ah),Max Temp(C),DCIR (mOhm),End Time"]
    for r in data[('CYC03',ch)]:
        lines.append(f"{r['c']},{r['chg']/1000:.4f},{r['dch']/1000:.4f},{r['t']:.1f},{18.5+0.01*r['c']:.2f},{r['ts']:%Y-%m-%d %H:%M:%S}")
    if ch==1: lines[[i for i,l in enumerate(lines) if l.startswith('88,')][0]]=lines[[i for i,l in enumerate(lines) if l.startswith('88,')][0]].replace(lines[[i for i,l in enumerate(lines) if l.startswith('88,')][0]].split(',')[2],'0.0000',1).replace(lines[[i for i,l in enumerate(lines) if l.startswith('88,')][0]].split(',')[1],'0.0000',1)
    if ch==8:
        i=[k for k,l in enumerate(lines) if l.startswith('140,')][0]; p=lines[i].split(','); p[2]='9.9990'; lines[i]=','.join(p)
    if ch==2:
        i=[k for k,l in enumerate(lines) if l.startswith('210,')][0]; lines[i]=','.join(lines[i].split(',')[:3])
    open(f"{OUT}/CYC03/CYC03_CH{ch:02d}.csv",'w',newline='',encoding='utf-8').write('\n'.join(lines)+'\n')

# ---- 형식 C: 국내 장비 txt(CP949, 세미콜론, 소수점 쉼표, 한글 헤더, 줄 끝 구분자) ----
lines=["셀ID;채널;사이클;충전용량(Ah);방전용량(Ah);최고온도(℃);시험일시"]
for ch in range(1,9):
    for r in data[('CYC04',ch)]:
        f=lambda x,n: f"{x:.{n}f}".replace('.',',')
        lines.append(f"{cid('CYC04',ch)};{ch};{r['c']};{f(r['chg']/1000,4)};{f(r['dch']/1000,4)};{f(r['t'],1)};{r['ts']:%Y-%m-%d %H:%M};")
i=[k for k,l in enumerate(lines) if l.startswith(f"{cid('CYC04',6)};6;201;")][0]; lines[i]=';'+lines[i].split(';',1)[1]  # 바코드 미판독
open(f"{OUT}/CYC04_20261218.txt",'wb').write(('\r\n'.join(lines)+'\r\n').encode('cp949'))

# ---- 노이즈 파일 ----
open(f"{OUT}/NOTE_equipment_memo.txt",'wb').write("CYC02 7번 채널 온도센서 점검 요청(12/15)\r\n담당: 설비팀\r\n".encode('cp949'))
open(f"{OUT}/CYC05_20261218.csv",'wb').close()                    # 내보내기 실패로 0바이트
open(f"{OUT}/~$CYC01_20261218.csv",'wb').write(b'lock')           # 엑셀 임시 잠금 파일
print(sorted(os.listdir(OUT)), os.listdir(OUT+'/CYC03'))
