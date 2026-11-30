import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
SUPS=[('r','RMS'),('x','XINYUN'),('i','INL GLOBAL'),('k','KOSSCO')]
def q(up=None, lt=None, org='정품', usd=None, text=None): return dict(up=up, lt=lt, org=org, usd=usd, text=text)
def R(desc, pn, qty, unit, note='', **sup): return dict(desc=desc, pn=pn, qty=qty, unit=unit, note=note, s=sup)
B=[
 dict(maker='KEYSTONE (K-VALVE)', equip='Butterfly valve lug type JIS 10K (SC/ALBC/SUS304/NBR, w/o actuator)', vessel='NELEUS',
  note='RMS 최저 (INL보다 약 4%, KOSSCO보다 약 8% 저렴) / 납기 모두 9주 / KOSSCO만 DDP(도착도), RMS·INL은 EXW BUSAN / 모두 100% 선결제',
  rows=[R('Butterfly valve 350A (14") – DWG 002-000-027 Rev.5','FIG.2',1,'PCS',r=q(2290000,63),i=q(2390000,63),k=q(2480000,63)),
        R('Butterfly valve 550A (22") – DWG 002-000-016 Rev.7','FIG.2',1,'PCS',r=q(10200000,63),i=q(10630000,63),k=q(11070000,63)),
        R('Butterfly valve 600A (24") – DWG 002-000-016 Rev.7','FIG.2',1,'PCS',r=q(11700000,63),i=q(12180000,63),k=q(12680000,63),
          note='RMS 납기 9주(협의 가능) / KOSSCO 견적서 RFQ#이 "VEGABAR 83"으로 잘못 적혀 있음')]),
 dict(maker='DONGHWA PNEUTEC', equip='Control air compressor NeX-55WB (RMS KQU-000124206)', vessel='ONEIROI',
  note='RMS만 견적 / 같은 P/N이 NELEUS 건(RMS 10/30)보다 14~201% 비쌈 — 이번 가격은 옥슨·한일 NELEUS 단가와 비슷한 수준 / 21 영업일',
  rows=[R('Air filter element','FIL1200002-00',4,'PCS','RMS 10/30 NELEUS 견적 150,000 / 옥슨 296,600 / 한일 282,440',r=q(310000,21)),
        R('Oil separator element','FIL1200008-00',4,'PCS','RMS 10/30 NELEUS 견적 900,000 / 옥슨 983,400 / 한일 936,560',r=q(1028000,21)),
        R('Oil separator gasket','GAS100058-00',8,'PCS','RMS 10/30 NELEUS 견적 23,000 / 옥슨 63,500 / 한일 57,040',r=q(62600,21)),
        R('Oil filter','FIL1300001-00',4,'PCS','RMS 10/30 NELEUS 견적 103,000 / 옥슨 296,600 / 한일 282,440',r=q(310000,21)),
        R('Air filter element','H300E',3,'PCS','신규 품목',r=q(565000,21))]),
 dict(maker='HMMCO (INCINERATOR)', equip='Waste oil incinerator spares (RMS KQU-000124209)', vessel='ONEIROI',
  note='RMS만 견적 / 3 영업일 / 스팀트랩·메카니컬씰·O-ring·오일씰은 MELICERTES 건 RMS 단가와 같음 (ONEIROI 요청 맞음 — 확인 완료)',
  rows=[R('Temp. sensor – primary chamber K(H1) 0.75 class','9',1,'PCS','MELICERTES 건 RMS 263,000',r=q(228000,3)),
        R('Temp. sensor – secondary chamber K(H1) 0.75 class','11',1,'PCS','',r=q(228000,3)),
        R('Flame detector','13',1,'PCS','RMS: 모델이 2가지라 품목 사진 필요',r=q(323000,3)),
        R('Pressure switch – combustion air','14',1,'PCS','',r=q(75000,3)),
        R('Pressure switch – combustion chamber','15',1,'PCS','',r=q(75000,3)),
        R('Oil seal','9',4,'PCS','',r=q(5700,3)),
        R('Motor','1',1,'PCS','',r=q(634000,3)),
        R('Electrode unit','77S4062',2,'PCS','',r=q(11500,3)),
        R('Oil seal','118',6,'PCS','MELICERTES 건과 같은 단가',r=q(5700,3)),
        R('Casing O-ring','107',4,'PCS','MELICERTES 건과 같은 단가',r=q(2300,3)),
        R('Suction cover O-ring','109',4,'PCS','MELICERTES 건은 Pos.108',r=q(2300,3)),
        R('Double mechanical seal','106',1,'PCS','MELICERTES 건과 같은 단가(173,000)',r=q(173000,3)),
        R('Steam trap (disc type)','',2,'PCS','MELICERTES 건과 같은 단가(253,000)',r=q(253000,3))]),
 dict(maker='(품목 확인 필요)', equip='Oil filter / suction filter (RMS KQU-000124207)', vessel='ONEIROI', note='RMS만 견적 / 10 영업일',
  rows=[R('Oil filter element','A406300401',4,'PCS','',r=q(77500,10)),R('Suction filter assy (element)','A406302502',4,'PCS','',r=q(225000,10))]),
 dict(maker='(품목 확인 필요)', equip='Silver carbon wound filter (RMS KQU-000124208)', vessel='ONEIROI', note='RMS만 견적 / 5 영업일 / 인증서 포함',
  rows=[R('Silver carbon wound filter','SKPM-SML-077-01',2,'PCS','인증서 포함',r=q(253000,5))]),
 dict(maker='DEIF', equip='Insulation monitor with alarm SIM-Q (XINYUN XY-2026113012)', vessel='ONEIROI',
  note='XINYUN만 견적 / 구형 단종 → 신형 SIM-Q(AC220V) / DDP SHANGHAI(그 외 국가는 실비) / 전액 선결제 후 5일',
  rows=[R('Insulation monitor with alarm (upgraded type, AC220V)','SIM-Q',2,'PCS','USD 940/개',x=q(usd=940,lt=5))]),
]
wb=Workbook(); ws=wb.active; ws.title='11.30 신규견적'
F='Arial'; f=lambda b=False,sz=9,c='000000',i=False: Font(name=F,size=sz,bold=b,color=c,italic=i)
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
GRAY=PatternFill('solid',fgColor='EDEDED'); HEAD=PatternFill('solid',fgColor='D9D9D9'); YEL=PatternFill('solid',fgColor='FFF2CC')
NS=len(SUPS); BASE={k:6+4*i for i,(k,_) in enumerate(SUPS)}; CMP=6+4*NS; NOTE=CMP+3
AMT=[L(BASE[k]+1) for k,_ in SUPS]
widths=[5,46,18,10,6]+[11,12,7,7]*NS+[10,12,8,60]
for i,w in enumerate(widths,1): ws.column_dimensions[L(i)].width=w
MONEY='#,##0;-#,##0;"-"'
def put(r,c,v,fmt=None,b=False,al=None,fill=None,color='000000'):
    x=ws.cell(r,c,v); x.font=f(b,c=color); x.border=BOX
    if fmt: x.number_format=fmt
    if fill: x.fill=fill
    x.alignment=Alignment(horizontal=al,vertical='center',wrap_text=c in (2,NOTE)); return x
def cmpf(r,fill=None):
    cells=[f'{a}{r}' for a in AMT]; lst=','.join(cells); n=f'COUNT({lst})'; mn=f'MIN({lst})'
    name=f'"{SUPS[-1][1]}"'
    for (k,nm),c in reversed(list(zip(SUPS[:-1],cells[:-1]))): name=f'IF({mn}={c},"{nm}",{name})'
    put(r,CMP,f'=IF({n}<2,"",{name})',al='center',b=True,fill=fill)
    put(r,CMP+1,f'=IF({n}<2,"",MAX({lst})-{mn})',MONEY,fill=fill)
    put(r,CMP+2,f'=IF(OR({n}<2,{mn}=0),"",{L(CMP+1)}{r}/{mn})','0%',al='center',fill=fill)
r=1
ws.cell(r,1,'11/30 신규 견적 비교 (기존 전체 비교표에 합치기 전 임시본)').font=f(True,13); r+=1
ws.cell(r,1,'KRW · VAT 별도 · 금액 = 수량 × 단가 · 납기 = 발주 후 일수(영업일 표기는 그대로 숫자 사용, 9주 = 63일) · 행마다 최저 금액 굵게').font=f(sz=9,c='595959'); r+=1
for k,v in [('RMS','ACE-RMS: EXW KOREA · 선결제 · 유효 4주(품목별 10일 표기) · 견적번호 QKPC03PC2611270080(ONEIROI) / QKPC03PC2611240158(NELEUS 밸브)'),
            ('XINYUN','XINYUN (HONGKONG): USD → 아래 환율로 환산 · DDP SHANGHAI(그 외 국가는 실비) · 전액 선결제 후 5일 · XY-2026113012'),
            ('INL GLOBAL','(주)아이엔엘글로벌: EXW BUSAN · 100% T/T 선결제 · 유효 30일 · INL26111000'),
            ('KOSSCO','KOSSCO Co., Ltd.(거제): DDP(도착도) · 100% T/T 선결제 · 유효 2026-12-26 · KQ52611205090')]:
    ws.cell(r,1,k).font=f(True); ws.cell(r,3,v).font=f(); r+=1
ws.cell(r,1,'USD 환율').font=f(True); c=ws.cell(r,3,1350); c.number_format='"USD 1 = "#,##0"원"'; c.fill=YEL; c.font=f(True); c.border=BOX; FX=f'$C${r}'; r+=2
def header(r):
    for c in range(1,NOTE+1): put(r,c,None,fill=HEAD)
    for k,nm in SUPS:
        ws.merge_cells(start_row=r,start_column=BASE[k],end_row=r,end_column=BASE[k]+3); put(r,BASE[k],nm,b=True,al='center',fill=HEAD)
    ws.merge_cells(start_row=r,start_column=CMP,end_row=r,end_column=CMP+2); put(r,CMP,'비교',b=True,al='center',fill=HEAD)
    r+=1
    for c,t in enumerate(['No','품명','Part No.','수량','단위']+['단가','금액','납기','구분']*NS+['최저','차액','차이%','비고'],1): put(r,c,t,b=True,al='center',fill=HEAD)
    return r+1
first=None
for b in B:
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=NOTE)
    put(r,1,f"■ {b['vessel']}  |  {b['maker']}  —  {b['equip']}",b=True,fill=GRAY); r+=1
    put(r,1,None); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=NOTE); put(r,2,'요약: '+b['note'],color='595959'); r+=1
    r=header(r); first=first or r; r0=r
    for no,row in enumerate(b['rows'],1):
        put(r,1,no,al='center'); put(r,2,row['desc']); put(r,3,row['pn'] or None); put(r,4,row['qty'],'#,##0',al='center'); put(r,5,row['unit'],al='center')
        for k,_ in SUPS:
            bc=BASE[k]; v=row['s'].get(k)
            if not v:
                for c in range(bc,bc+4): put(r,c,None)
                continue
            up=f'=ROUND({v["usd"]}*{FX},0)' if v.get('usd') else v['up']
            put(r,bc,up,MONEY); put(r,bc+1,f'=$D{r}*{L(bc)}{r}',MONEY); put(r,bc+2,v['lt'],'0"일"',al='center'); put(r,bc+3,v['org'],al='center')
        cmpf(r); put(r,NOTE,row['note'] or None); r+=1
    put(r,1,None,fill=GRAY); put(r,2,'소계',b=True,fill=GRAY)
    for c in range(3,NOTE+1): put(r,c,None,fill=GRAY)
    for k,_ in SUPS:
        col=L(BASE[k]+1); put(r,BASE[k]+1,f'=IF(COUNT({col}{r0}:{col}{r-1})=0,"",SUM({col}{r0}:{col}{r-1}))',MONEY,b=True,fill=GRAY)
    cmpf(r,GRAY); r+=2
allc=','.join(f'${a}{first}' for a in AMT)
for a in AMT:
    ws.conditional_formatting.add(f'{a}{first}:{a}{r}',FormulaRule(formula=[f'AND(ISNUMBER({a}{first}),COUNT({allc})>=2,{a}{first}=MIN({allc}))'],font=Font(name=F,size=9,bold=True),fill=PatternFill('solid',fgColor='E2EFDA')))
ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=90; ws.freeze_panes='C1'
ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
wb.save(sys.argv[1]); print('ok', r)
