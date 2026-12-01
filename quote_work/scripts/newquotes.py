import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
SUPS=[('x','XINYUN'),('a','AFS'),('r','RMS'),('s','S1 마린'),('i','INL GLOBAL'),('k','KOSSCO'),('d','DINTEC')]
def q(up=None, lt=None, org='정품', usd=None, text=None, eur=None): return dict(up=up, lt=lt, org=org, usd=usd, text=text, eur=eur)
def T(t): return q(text=t, org=None)
def R(desc, pn, qty, unit, note='', opt=False, **sup): return dict(desc=desc, pn=pn, qty=qty, unit=unit, note=note, s=sup, opt=opt)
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
 # ---------- AFS EUROPE (EUR) ----------
 dict(maker='SIEMENS', equip='SIPART PS2 I/P converter (AFS 0000122668)', vessel='MELICERTES', cmp_total=True,
  note='RMS 최저(KRW, 60일) / AFS는 2주 납기, 유럽 출고 / AFS 반품 불가',
  rows=[R('I/P converter SIPART PS2','C73451-A430-D80',2,'PCS','AFS EUR 855.33',a=q(eur=855.33,lt=14),r=q(870000,60,'OEM'))]),
 dict(maker='WAGO', equip='M/E EGR O2 sensor SD card (AFS 0000122664)', vessel='MELICERTES', cmp_total=True,
  note='S1 최저 / AFS는 P/N 758-879/000-000(1GB)로 견적 — 요청 P/N 000-001(2GB)과 다름, 확인 필요 / 최근 MELICERTES 요청은 수량 1개',
  rows=[R('SD card for EGR O2 sensors','758-879/000-001',3,'PCS','AFS: 1GB industrial grade (758-879/000-000), EUR 174.41 / RMS 견적서 USD로 보고 환산',a=q(eur=174.41,lt=42),s=q(231000,21),r=q(usd=245.05,lt=75,org='OEM'))]),
 dict(maker='VEGA', equip='M/E EGR VEGABAR 83 diff. press transmitter (AFS 0000122667)', vessel='MELICERTES', cmp_total=True,
  note='AFS만 견적 (RMS 견적 불가) / 8일 / 반품 불가',
  rows=[R('Diff. press transmitter MASTER (S/N 6290676)','B83.AMDUSGGMSXKI1XX',1,'PCS','AFS EUR 1,441.63',a=q(eur=1441.63,lt=8),r=T('견적 불가')),
        R('Diff. press transmitter SLAVE (S/N 60392712)','B83.AMDUSGGMHXKI1AX',1,'PCS','AFS EUR 1,696.66',a=q(eur=1696.66,lt=8),r=T('견적 불가'))]),
 dict(maker='PHOENIX CONTACT', equip='EGR valves – solid state relay (AFS 0000129624, MLC_R02)', vessel='MELICERTES', cmp_total=True,
  note='AFS만 견적 / 2~3일 / 터미널은 SSR(2900398)에 기본 포함',
  rows=[R('Solid state relay PLC-OPT, 28.8V DC, push-in','2900398',3,'PCS','AFS EUR 97.76',a=q(eur=97.76,lt=3)),
        R('Terminal for solid state relay','',1,'PCS','AFS: SSR이 완제품 모듈(PLC-INTERFACE)이라 베이스 터미널 기본 포함',a=T('SSR에 포함')),
        R('Jumper – PLC-RSC accessory (red), 5pcs/bag','',2,'BAG','요청 8개 → 5개입 2봉(10개) / AFS EUR 9.17/봉',a=q(eur=9.17,lt=3))]),
 dict(maker='BATTERY', equip='Lifeboat / emergency generator battery (AFS 0000129669, MLC_R06)', vessel='MELICERTES', cmp_total=True,
  note='AFS만 견적 / 구명정 배터리는 DELCO 12V 70AH로 대체 제안(요청: Varta 6-QW-70) / 비상발전기 배터리는 사진·메이커 정보 요청',
  rows=[R('Battery for lifeboat 12V 70AH (요청 Varta 6-QW-70)','',6,'PCS','AFS: DELCO 12V 70AH 261×175×220mm, EUR 87.27, 납기 미기재',a=q(eur=87.27,lt=None,org='대체품')),
        R('Battery for emergency generator engine (Daejin PNB 12200, 400AH)','',4,'PCS','AFS: 사진·메이커 타입 등 추가 정보 요청',a=T('정보 요청'))]),
 dict(maker='TOTALENERGIES / KLÜBER', equip='Lube oil & grease (AFS 0000129622, MLC_R10)', vessel='MELICERTES', cmp_total=True,
  note='AFS만 견적 / 3일 / 그리스는 요청 20kg → 25kg 1팩(kg당 단가) 기준, 1kg 팩은 EUR 449.04',
  rows=[R('Barelf SM 46 (20L pail)','',200,'L','AFS EUR 9.63/L',a=q(eur=9.63,lt=3)),
        R('Barelf CH 100 (20L pail)','',200,'L','AFS EUR 14.42/L',a=q(eur=14.42,lt=3)),
        R('Visga 68 (20L pail)','',100,'L','AFS EUR 6.71/L',a=q(eur=6.71,lt=3)),
        R('Klüberquiet BOH 72-102 grease (25kg pack)','',25,'KG','요청 20kg / AFS EUR 198.59/kg',a=q(eur=198.59,lt=3)),
        R('[옵션] Klüberquiet BOH 72-102 grease (1kg pack)','',1,'PKG','AFS EUR 449.04 / 소계 제외',opt=True,a=q(eur=449.04,lt=3))]),
 dict(maker='ALFA LAVAL AALBORG', equip='Aux. boiler OS-TCI (MLC_R04) — AFS 견적 대기', vessel='MELICERTES', cmp_total=True,
  note='AFS에는 11/27 RFQ 보낸 상태(받은 파일은 요청서 양식, 단가 없음) / 옥슨: 사진 주면 견적 / RMS: 메이커가 선주에게만 견적',
  rows=[R('Nozzle heating element (TAG 1F187)','',2,'PCS','',a=T('회신 대기'),r=T('견적 불가')),
        R('Oil nozzle (Tag S-F1-3, DWG 8610000162)','',1,'PCS','',a=T('회신 대기'),r=T('견적 불가'))]),
 dict(maker='SIEMENS', equip='GCU motor thermistor (AFS 0000124929)', vessel='ONEIROI', cmp_total=True,
  note='AFS만 견적 / 2주 / 반품 불가 — ONEIROI 요청 22번(GCU motor thermistor)',
  rows=[R('Thermistor motor protection relay','3RN2012-2BW30',3,'PCS','AFS EUR 243.27',a=q(eur=243.27,lt=14))]),
 dict(maker='UNITOR', equip='IGG N2 / regulator / Aqua filter cartridge (AFS 0000122673, IOB RFQ 14)', vessel='ONEIROI', cmp_total=False,
  note='AFS가 3품목 모두 견적(1~2일) / DINTEC은 레귤레이터만 단가(USD 3,235)라 AFS(EUR 196.19)와 차이가 매우 큼 — 같은 모델(593632)인지 확인 필요 / ONEIROI 요청 4번(IGG span gas) 관련',
  rows=[R('Nitrogen 99.999% (10L)','589069',1,'PCS','AFS 옵션1 EUR 426.20 / 50L은 아래 옵션',a=q(eur=426.20,lt=2),d=T('추후 제시')),
        R('Regulator','593632',1,'PCS','AFS EUR 196.19, 납기 미기재 / DINTEC USD 3,235',a=q(eur=196.19,lt=None),d=q(usd=3235,lt=5,org='미기재')),
        R('Unitor 6M filter cartridge replacement pack (Aqua filter)','779260',10,'PCS','AFS EUR 629.15',a=q(eur=629.15,lt=2),d=T('견적 불가')),
        R('[옵션] Nitrogen 99.999% (50L)','',1,'PCS','AFS 옵션2 EUR 635.91 / 소계 제외',opt=True,a=q(eur=635.91,lt=2))]),
 dict(maker='WAGO', equip='M/E EGR system controller PFC200 (AFS 0000122664)', vessel='AEOLUS', cmp_total=True,
  note='S1 최저(2,082,300, 35일) / AFS EUR 1,873.54(3~4주)는 EUR 1,550 기준 가장 비쌈 / 옥슨은 엔진메이커 견적 필요',
  rows=[R('WAGO controller for EGR system PFC200','750-8216/040-00',1,'SET','AFS EUR 1,873.54',a=q(eur=1873.54,lt=28),s=q(2082300,35),r=q(2300000,60,'OEM'))]),
]
VES = sys.argv[2] if len(sys.argv) > 2 else None
if VES:
    B=[b for b in B if b['vessel']==VES]
    used={k for b in B for row in b['rows'] for k in row['s']}
    SUPS=[(k,n) for k,n in SUPS if k in used]
wb=Workbook(); ws=wb.active; ws.title=(VES or '11.30') + ' 신규견적'
F='Arial'; f=lambda b=False,sz=9,c='000000',i=False: Font(name=F,size=sz,bold=b,color=c,italic=i)
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
GRAY=PatternFill('solid',fgColor='EDEDED'); HEAD=PatternFill('solid',fgColor='D9D9D9'); YEL=PatternFill('solid',fgColor='FFF2CC')
NS=len(SUPS); BASE={k:6+4*i for i,(k,_) in enumerate(SUPS)}; CMP=6+4*NS; NOTE=CMP+3
AMT=[L(BASE[k]+1) for k,_ in SUPS]
widths=[5,46,18,10,6]+[11,12,7,7]*NS+[10,12,8,65]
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
ws.cell(r,1,(f'{VES} — ' if VES else '')+'11/30 이후 신규 견적 비교 (기존 전체 비교표에 합치기 전 임시본)').font=f(True,13); r+=1
ws.cell(r,1,'KRW · VAT 별도 · 금액 = 수량 × 단가 · 납기 = 발주 후 일수(영업일 표기는 그대로 숫자 사용, 9주 = 63일) · 행마다 최저 금액 굵게').font=f(sz=9,c='595959'); r+=1
for k,v in [('RMS','ACE-RMS: EXW KOREA · 선결제 · 유효 4주(품목별 10일 표기) · 견적번호 QKPC03PC2611270080(ONEIROI) / QKPC03PC2611240158(NELEUS 밸브)'),
            ('XINYUN','XINYUN (HONGKONG): USD → 아래 환율로 환산 · DDP SHANGHAI(그 외 국가는 실비) · 전액 선결제 후 5일 · XY-2026113012'),
            ('INL GLOBAL','(주)아이엔엘글로벌: EXW BUSAN · 100% T/T 선결제 · 유효 30일 · INL26111000'),
            ('KOSSCO','KOSSCO Co., Ltd.(거제): DDP(도착도) · 100% T/T 선결제 · 유효 2026-12-26 · KQ52611205090'),
            ('AFS','AFS EUROPE (네덜란드 Ridderkerk): EUR 견적 → 아래 EUR 환율로 환산 · 모든 품목 반품 불가 · 견적 9건(10/22~11/27) + R04 보일러는 RFQ 양식만'),
            ('S1 마린 / DINTEC','이전에 받은 같은 품목 견적(참고용으로 같이 표시)')]:
    ws.cell(r,1,k).font=f(True); ws.cell(r,3,v).font=f(); r+=1
ws.cell(r,1,'USD 환율').font=f(True); c=ws.cell(r,3,1350); c.number_format='"USD 1 = "#,##0"원"'; c.fill=YEL; c.font=f(True); c.border=BOX; FX=f'$C${r}'; r+=1
ws.cell(r,1,'EUR 환율').font=f(True); c=ws.cell(r,3,1550); c.number_format='"EUR 1 = "#,##0"원"'; c.fill=YEL; c.font=f(True); c.border=BOX; EUR=f'$C${r}'
ws.cell(r,4,'← 가정값(노란칸). AFS·S1 그린인스트루먼트 등 EUR 견적에 적용 — 실제 환율로 바꾸면 자동 재계산').font=f(sz=9,c='595959'); r+=2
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
    def item(row,no):
        global r
        put(r,1,no,al='center'); put(r,2,row['desc']); put(r,3,row['pn'] or None); put(r,4,row['qty'],'#,##0',al='center'); put(r,5,row['unit'],al='center')
        for k,_ in SUPS:
            bc=BASE[k]; v=row['s'].get(k)
            if not v:
                for c in range(bc,bc+4): put(r,c,None)
                continue
            if v.get('text'):
                put(r,bc,None); put(r,bc+1,v['text'],al='center',color='808080'); put(r,bc+2,None); put(r,bc+3,None); continue
            up=f'=ROUND({v["usd"]}*{FX},0)' if v.get('usd') else (f'=ROUND({v["eur"]}*{EUR},0)' if v.get('eur') else v['up'])
            put(r,bc,up,MONEY); put(r,bc+1,f'=$D{r}*{L(bc)}{r}',MONEY); put(r,bc+2,v['lt'],'0"일"',al='center'); put(r,bc+3,v['org'],al='center')
        cmpf(r); put(r,NOTE,row['note'] or None); r+=1
    main=[x for x in b['rows'] if not x.get('opt')]; opt=[x for x in b['rows'] if x.get('opt')]
    for no,row in enumerate(main,1): item(row,no)
    put(r,1,None,fill=GRAY); put(r,2,'소계',b=True,fill=GRAY)
    for c in range(3,NOTE+1): put(r,c,None,fill=GRAY)
    for k,_ in SUPS:
        col=L(BASE[k]+1); put(r,BASE[k]+1,f'=IF(COUNT({col}{r0}:{col}{r-1})=0,"",SUM({col}{r0}:{col}{r-1}))',MONEY,b=True,fill=GRAY)
    if b.get('cmp_total',True): cmpf(r,GRAY)
    else:
        for c in (CMP,CMP+1,CMP+2): put(r,c,'-',al='center',fill=GRAY,color='808080')
    r+=1
    for no,row in enumerate(opt,len(main)+1): item(row,no)
    r+=1
allc=','.join(f'${a}{first}' for a in AMT)
for a in AMT:
    ws.conditional_formatting.add(f'{a}{first}:{a}{r}',FormulaRule(formula=[f'AND(ISNUMBER({a}{first}),COUNT({allc})>=2,{a}{first}=MIN({allc}))'],font=Font(name=F,size=9,bold=True),fill=PatternFill('solid',fgColor='E2EFDA')))
ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=90; ws.freeze_panes='C1'
ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
wb.save(sys.argv[1]); print('ok', r)
