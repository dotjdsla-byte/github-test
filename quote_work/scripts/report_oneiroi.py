import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from vessel_data import B
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L

USD=1350
SUP=[('x','XINYUN'),('o','옥슨'),('r','RMS'),('s','S1 마린'),('h','한일후지'),('d','DINTEC')]
SNAME=dict(SUP)
TERM={'x':'DDP SHANGHAI(중국 도착, 그 외 국가는 실비) · 전액 선결제 후 5일 · USD 견적',
 'o':'EXW BUSAN (일부 EXW CHINA → 운송·통관 별도) · 납품 후 1개월 결제 · 유효 20일',
 'r':'ACE-RMS: EXW KOREA · 선결제 · 유효 4주(품목별 10일) · 납기는 영업일 기준',
 's':'S1 마린: 결제·인도조건 미기재',
 'h':'EXW BUSAN · 선결제 · 유효 5일',
 'd':'DINTEC: EXW BUSAN · 선결제 · 수출 포장비 실비 별도 · 싱가포르 견적은 USD'}
# 항목: (시트명, 블록 maker, 블록 equip 일부, 한글 제목, 요청 설명, 한글 품명 매핑, 견적일·유효기간, 확인 사항)
ITEMS=[
 ('1.밸러스트 솔레노이드밸브','PARKER / ATOS','Ballast hyd','Ballast hyd. solenoid valve (HYD.VRC)','밸러스트 유압 시스템 솔레노이드 밸브 4종 × 3개 (PARKER 2종, ATOS 2종)',
  ['PARKER 솔레노이드 밸브 D1VW4CNJWF (THR형)','PARKER 솔레노이드 밸브 D1VW20DNJWF (O/S형)','ATOS 솔레노이드 밸브 DHW-0713P (단종 → 신형 대체)','ATOS 솔레노이드 밸브 DHW-0751/2 (단종 → 신형 대체)'],
  {'o':'10/29 견적 · 유효 20일 (11/18 만료)','r':'RFQ 회신 (날짜 미기재) · 유효 20일','h':'10월말 견적 · 유효 5일 (만료)','d':'11/10 수정견적 · 12/10까지'},
  ['PARKER 2종은 구형(D1VW4CNJWF 등) 단종으로 신형(D1VW004CNJW / D1VW020DNJW)으로 견적 — 본선 사양 확인 필요',
   'RMS는 ATOS 2종을 견적하지 못함(견적 불가) → 4품목 전체 비교에서 제외',
   '옥슨 PARKER 2종은 EXW CHINA(중국 출고, 운송·통관 별도) 10일, ATOS 2종은 부산 출고 3일',
   '납기: DINTEC PARKER 65일·ATOS 5일 / 한일 85일 / RMS PARKER 90일 — 일정이 급하면 옥슨이 유리',
   'DINTEC 견적은 12/10 만료 예정 — 결정 시 갱신 필요']),
 ('2.STP 진공펌프 부품','JONGHAP / VACDRAIN','STP AEROB','STP AEROB-45N / vacuum pump','오수처리장치(STP) AEROB-45N: OH 라디칼 램프 + VacDrain 진공펌프 부품 11품목',
  ['OH 라디칼 램프','플랩 밸브 베이스','너트 M6','O링 (2220153091)','O링 (2220153088)','O링 (2220153087)','O링 (2220153090)','샤프트 실 (2220153031)','샤프트 실 (2220153020)','슬리브','플레이트'],
  {'o':'10/29 견적 · 유효 20일 (11/18 만료)','r':'10/30 통합견적 · 유효 4주 (11/27 만료)','d':'10/26 싱가포르 견적 · 11/25까지 (만료)'},
  ['RMS(ACE) 최저 — 정품, 납기 4~21일. RMS는 OH 라디칼 램프 단품 견적이며 Ballast 2개(550,000원)는 사진상 필요해 보여 옵션으로 제안',
   'DINTEC은 USD 견적(1 USD = 1,350원 환산)이고 다른 업체의 약 2.5배 — 비교 대상으로 부적합할 수 있음',
   '옥슨 OH 라디칼 램프는 OEM, 나머지 부품은 정품(GEN)으로 표기']),
 ('3.BWTS TRO 쿨러','HF SCIENTIFIC','BWTS TRO port','BWTS TRO port side cooler (HYUNDAI 4S-LP-H)','BWTS TRO 포트측 쿨러: 냉각 챔버(CLX-XT) + 전원·온도제어 어셈블리',
  ['냉각 챔버 (Cooling chamber, CLX-XT)','전원·온도제어 어셈블리 (Power supply & temp. control)'],
  {'r':'10/30 통합견적 · 유효 4주 (11/27 만료)','s':'견적일 미기재 (RFQ 10/27)','d':'10/22 견적 · 11/21까지 (만료)'},
  ['S1은 두 품목을 일괄 3,969,900원(7일)으로 견적 — 전원부는 "1번 포함"',
   'RMS 3일로 가장 빠름 — S1과 금액 차이는 약 10만원',
   'DINTEC은 품목 사진이 맞는지 확인을 요청했고 전원부 납기가 60일 — 비싸고 느림',
   '모델 정보(HF28365MS / HF28360)는 RMS 견적서 기준 — 본선 명판 사진 대조 필요']),
 ('4.갤리 전기레인지','HACCP MASTER','Galley','Galley – electric cooking range ER641','갤리 전기 레인지(HACCP MASTER ER641) 핫플레이트 4개',
  ['쿡킹 레인지 핫플레이트 (Cooking range hot plate)'],
  {'r':'RFQ 회신 (날짜 미기재) · 유효 20일','h':'10/29 견적 · 유효 5일 (만료)','d':'10/21 견적 · 11/20까지 (만료)'},
  ['DINTEC은 재고품(즉시 출고)이며 신형(11.33460.344)으로 견적 — 수령 후 가열 상태에서 절연 점검 요청',
   'RMS 최저 (한일 대비 약 55% 저렴, 3일)',
   'DINTEC 재고는 "선매 조건(Ex stock subject to prior sale)" — 재고 상태 재확인 필요']),
 ('5.워터미스트 배터리','SEBANG GLOBAL BATTERY (ROCKET)','Water mist','Water mist pump starter battery','워터미스트 디젤 펌프 시동용 배터리 Rocket AGM 60L2 (12V 60Ah, 640 CCA) 2개',
  ['시동용 AGM 배터리 (Rocket AGM 60L2, 12V 60Ah)'],
  {'o':'10/28 견적 · 유효 20일 (11/17 만료)','h':'10/29 견적 · 유효 5일 (만료)'},
  ['위험물이라 해외 탁송 불가 — 본선 입항지에서 인도 방식 확인 필요',
   '옥슨과 한일의 금액 차이는 8,284원(약 3%)으로 사실상 동일']),
 ('6.루프 캘리브레이터','FLUKE','Loop','Loop calibrator','루프 캘리브레이터 FLUKE 707 (ETO 압력 트랜스미터 교정용) 1대',
  ['루프 캘리브레이터 FLUKE 707'],
  {'h':'10/29 견적 · 유효 5일 (만료)','d':'10/26 싱가포르 견적 · 11/25까지 (만료)'},
  ['DINTEC은 USD 1,320 (1 USD = 1,350원 환산) — 환율에 따라 달라짐',
   '두 업체 모두 3일 납기, 한일이 약 16만원 저렴']),
 ('7.절연감시기 SIM-Q','DEIF','Insulation','Insulation monitor with alarm SIM-Q','절연 감시기(경보 포함) Deif SIM-Q 2개 — 구형 단종, 신형(AC220V)으로 견적',
  ['절연 감시기 Deif SIM-Q (신형, AC 220V)'],
  {'x':'11/30 견적 · 유효기간 미기재'},
  ['XINYUN만 견적 — 비교 가능한 다른 업체 견적 없음',
   '구형 단종으로 신형 SIM-Q 견적 → 본선 장착 호환성(전원 AC220V) 확인 필요 (참고 사진 수령)',
   'DDP SHANGHAI(중국 도착, 다른 국가는 운송비 실비) · 대금 전액 선결제 후 5일']),
]
F='Arial'
fnt=lambda b=False,sz=9,c='000000',i=False: Font(name=F,size=sz,bold=b,color=c,italic=i)
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
HEAD=PatternFill('solid',fgColor='D9D9D9'); GRAY=PatternFill('solid',fgColor='F2F2F2'); YEL=PatternFill('solid',fgColor='FFF2CC'); GRN=PatternFill('solid',fgColor='E2EFDA'); TITLE=PatternFill('solid',fgColor='1F4E79')
MONEY='#,##0;-#,##0;"-"'
wb=Workbook(); S=wb.active; S.title='요약'
def cell(ws,r,c,v=None,fmt=None,b=False,al=None,fill=None,color='000000',wrap=False,border=True,sz=9,i=False):
    x=ws.cell(r,c,v); x.font=fnt(b,sz,color,i)
    if border: x.border=BOX
    if fmt: x.number_format=fmt
    if fill: x.fill=fill
    x.alignment=Alignment(horizontal=al,vertical='center',wrap_text=wrap); return x
def priced(v): return bool(v) and any(v.get(k) is not None for k in ('up','usd','eur'))
def covered(v): return priced(v) or (bool(v) and '포함' in str(v.get('text','')))
# 환율 (요약 시트)
S['A1']='ONEIROI 스페어 견적 보고 — 7개 품목'; S['A1'].font=fnt(True,14)
S['A2']='작성일 2026-12-09 · 금액 KRW, VAT 별도 · 견적 기준 10/21 ~ 11/30 (유효기간은 아래 표 참고)'; S['A2'].font=fnt(sz=9,c='595959')
cell(S,3,1,'USD 환율',b=True,border=False); x=cell(S,3,2,USD,'"USD 1 = "#,##0"원"',b=True,fill=YEL)
cell(S,3,3,'← USD 견적(XINYUN, DINTEC 싱가포르)에 적용. 환율을 바꾸면 모든 시트가 다시 계산돼요',border=False,color='595959')
RATE="'요약'!$B$3"
sheet_info=[]   # 요약표용
for (sn,maker,eq,title,desc,kor,valid,notes) in ITEMS:
    blk=[b for b in B if b['vessel']=='ONEIROI' and b['maker']==maker and eq in b['equip']][0]
    main=[r for r in blk['rows'] if not r['opt']]; opt=[r for r in blk['rows'] if r['opt']]
    assert len(kor)==len(main),(sn,len(kor),len(main))
    sups=[k for k,_ in SUP if any(priced(r['s'].get(k)) for r in main)]
    ws=wb.create_sheet(sn)
    nS=len(sups); BASE={k:7+4*i for i,k in enumerate(sups)}; NOTEC=7+4*nS
    ws.column_dimensions['A'].width=5; ws.column_dimensions['B'].width=34; ws.column_dimensions['C'].width=34; ws.column_dimensions['D'].width=20; ws.column_dimensions['E'].width=6; ws.column_dimensions['F'].width=6
    for k in sups:
        for j,w in enumerate((11,12,7,8)): ws.column_dimensions[L(BASE[k]+j)].width=w
    ws.column_dimensions[L(NOTEC)].width=44
    for c in range(1,NOTEC+1): cell(ws,1,c,None,fill=TITLE,border=False)
    cell(ws,1,1,f'{sn[0]}. {title}',b=True,color='FFFFFF',fill=TITLE,border=False,sz=13)
    cell(ws,2,1,f'선박: ONEIROI   |   메이커: {maker}   |   요청: {desc}',border=False,color='404040')
    # ---- 상세표 위치 계산 (표 A가 위에 있으므로 먼저 행 번호 확정)
    rowA=4; hdrA=rowA+1; firstA=hdrA+1; endA=firstA+nS-1
    rowB=endA+2; hdrB=rowB+1; firstB=hdrB+1
    last_main=firstB+len(main)-1; totB=last_main+1
    # ---- 표 B: 상세 품목
    cell(ws,rowB,1,'상세 품목 및 업체별 단가',b=True,border=False,sz=10)
    for c in range(1,NOTEC+1): cell(ws,hdrB,c,None,fill=HEAD)
    for k in sups:
        ws.merge_cells(start_row=hdrB,start_column=BASE[k],end_row=hdrB,end_column=BASE[k]+3); cell(ws,hdrB,BASE[k],SNAME[k],b=True,al='center',fill=HEAD)
    for c,t in enumerate(['No','품명 (한글)','품명 (영문)','Part No.','수량','단위'],1): cell(ws,hdrB+1,c,t,b=True,al='center',fill=HEAD)
    for k in sups:
        for j,t in enumerate(['단가','금액','납기','구분']): cell(ws,hdrB+1,BASE[k]+j,t,b=True,al='center',fill=HEAD)
    cell(ws,hdrB+1,NOTEC,'비고',b=True,al='center',fill=HEAD)
    firstB=hdrB+2; last_main=firstB+len(main)-1; totB=last_main+1
    for i,(rw,kr) in enumerate(zip(main,kor)):
        r=firstB+i
        cell(ws,r,1,i+1,al='center'); cell(ws,r,2,kr,wrap=True); cell(ws,r,3,rw['desc'],wrap=True); cell(ws,r,4,rw['pn'] or None,wrap=True)
        cell(ws,r,5,rw['qty'],'#,##0',al='center'); cell(ws,r,6,rw['unit'],al='center')
        for k in sups:
            v=rw['s'].get(k); bc=BASE[k]
            if not v:
                for j in range(4): cell(ws,r,bc+j,None)
                continue
            if v.get('text') and not priced(v):
                cell(ws,r,bc,None); cell(ws,r,bc+1,v['text'],al='center',color='808080'); cell(ws,r,bc+2,None); cell(ws,r,bc+3,None); continue
            up=f'=ROUND({v["usd"]}*{RATE},0)' if v.get('usd') is not None else v['up']
            cell(ws,r,bc,up,MONEY); cell(ws,r,bc+1,f'=$E{r}*{L(bc)}{r}',MONEY); cell(ws,r,bc+2,v['lt'],'0"일"',al='center'); cell(ws,r,bc+3,v['org'],al='center')
        cell(ws,r,NOTEC,rw['note'] or None,wrap=True)
        ws.row_dimensions[r].height=max(26,13*(1+len(kr)//18))
    # 합계 행
    for c in range(1,NOTEC+1): cell(ws,totB,c,None,fill=GRAY)
    cell(ws,totB,2,'합계 (견적한 품목)',b=True,fill=GRAY)
    for k in sups:
        col=L(BASE[k]+1); cell(ws,totB,BASE[k]+1,f'=IF(COUNT({col}{firstB}:{col}{last_main})=0,"",SUM({col}{firstB}:{col}{last_main}))',MONEY,b=True,fill=GRAY)
    r=totB
    for i,rw in enumerate(opt):
        r+=1
        cell(ws,r,1,f'옵션',al='center',color='808080'); cell(ws,r,2,'(옵션) '+rw['desc'].replace('[옵션] ',''),wrap=True,color='808080'); cell(ws,r,3,rw['desc'].replace('[옵션] ',''),color='808080'); cell(ws,r,4,rw['pn'] or None); cell(ws,r,5,rw['qty'],'#,##0',al='center'); cell(ws,r,6,rw['unit'],al='center')
        for k in sups:
            v=rw['s'].get(k); bc=BASE[k]
            if v and priced(v):
                cell(ws,r,bc,v['up'],MONEY,color='808080'); cell(ws,r,bc+1,f'=$E{r}*{L(bc)}{r}',MONEY,color='808080'); cell(ws,r,bc+2,v['lt'],'0"일"',al='center',color='808080'); cell(ws,r,bc+3,v['org'],al='center',color='808080')
            else:
                for j in range(4): cell(ws,r,bc+j,None)
        cell(ws,r,NOTEC,(rw['note'] or '')+' / 합계에서 제외',wrap=True,color='808080')
    # ---- 표 A: 업체별 합계
    cell(ws,rowA,1,'업체별 견적 합계',b=True,border=False,sz=10)
    hdr=['','업체','견적 품목수','합계 금액 (KRW)','최저가 대비','납기','구분','견적일 · 유효기간','인도 · 결제 조건']
    heads=[(1,''),(2,'업체'),(3,'견적 품목수 / 전체'),(4,'합계 금액 (KRW)'),(5,''),(6,'')]
    for c in range(1,NOTEC+1): cell(ws,hdrA,c,None,fill=HEAD)
    cell(ws,hdrA,1,'No',b=True,al='center',fill=HEAD); cell(ws,hdrA,2,'업체',b=True,al='center',fill=HEAD); cell(ws,hdrA,3,'견적 품목수 / 전체',b=True,al='center',fill=HEAD)
    cell(ws,hdrA,4,'합계 금액 (KRW)',b=True,al='center',fill=HEAD)
    ws.merge_cells(start_row=hdrA,start_column=5,end_row=hdrA,end_column=7); cell(ws,hdrA,5,'최저가 대비',b=True,al='center',fill=HEAD)
    ws.merge_cells(start_row=hdrA,start_column=8,end_row=hdrA,end_column=10); cell(ws,hdrA,8,'납기',b=True,al='center',fill=HEAD)
    ws.merge_cells(start_row=hdrA,start_column=11,end_row=hdrA,end_column=13); cell(ws,hdrA,11,'구분',b=True,al='center',fill=HEAD)
    ws.merge_cells(start_row=hdrA,start_column=14,end_row=hdrA,end_column=max(NOTEC,14))
    cell(ws,hdrA,14,'견적일 · 유효기간 / 인도·결제 조건',b=True,al='center',fill=HEAD)
    full=[k for k in sups if all(covered(rw['s'].get(k)) for rw in main)]
    amt_cells={}
    for i,k in enumerate(sups):
        r=firstA+i; col=L(BASE[k]+1); ltc=L(BASE[k]+2); orc=L(BASE[k]+3)
        cell(ws,r,1,i+1,al='center'); cell(ws,r,2,SNAME[k],b=True)
        n_q=sum(1 for rw in main if priced(rw['s'].get(k)))
        incl=sum(1 for rw in main if (rw['s'].get(k) or {}).get('text') and '포함' in rw['s'][k]['text'])
        cell(ws,r,3,f'=(COUNT({col}{firstB}:{col}{last_main})+{incl})&" / {len(main)}"',al='center')
        cell(ws,r,4,f'=IF(COUNT({col}{firstB}:{col}{last_main})=0,"",SUM({col}{firstB}:{col}{last_main}))',MONEY,b=True); amt_cells[k]=f'D{r}'
        ws.merge_cells(start_row=r,start_column=5,end_row=r,end_column=7)
        if k in full and len(full)>=2:
            mn='MIN('+','.join(amt_cells_k for amt_cells_k in [f'$D${firstA+sups.index(kk)}' for kk in full])+')'
            cell(ws,r,5,f'=IF(D{r}={mn},"최저가",D{r}/{mn}-1)','+0%;-0%',al='center',b=True)
        elif k in full: cell(ws,r,5,'단독 견적',al='center',color='808080')
        else: cell(ws,r,5,'일부 품목만 견적 (비교 제외)',al='center',color='C00000',wrap=True)
        ws.merge_cells(start_row=r,start_column=8,end_row=r,end_column=10)
        cell(ws,r,8,f'=IF(COUNT({ltc}{firstB}:{ltc}{last_main})=0,"-",IF(MIN({ltc}{firstB}:{ltc}{last_main})=MAX({ltc}{firstB}:{ltc}{last_main}),MIN({ltc}{firstB}:{ltc}{last_main})&"일",MIN({ltc}{firstB}:{ltc}{last_main})&"~"&MAX({ltc}{firstB}:{ltc}{last_main})&"일"))',al='center')
        ws.merge_cells(start_row=r,start_column=11,end_row=r,end_column=13)
        orgs=[]; 
        for rw in main:
            v=rw['s'].get(k)
            if priced(v) and v.get('org') and v['org'] not in orgs: orgs.append(v['org'])
        cell(ws,r,11,'/'.join(orgs) or '미기재',al='center')
        ws.merge_cells(start_row=r,start_column=14,end_row=r,end_column=max(NOTEC,14))
        cell(ws,r,14,f"{valid.get(k,'')}  |  {TERM[k]}",wrap=True); ws.row_dimensions[r].height=28
    if len(full)>=2:
        rng=','.join(f'$D${firstA+sups.index(kk)}' for kk in full)
        for k in full:
            r=firstA+sups.index(k)
            ws.conditional_formatting.add(f'D{r}',FormulaRule(formula=[f'D{r}=MIN({rng})'],fill=GRN,font=Font(name=F,size=9,bold=True)))
    # 확인 사항
    r=totB+len(opt)+2
    cell(ws,r,1,'검토 · 확인 사항',b=True,border=False,sz=10); r+=1
    for n in notes:
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=NOTEC); cell(ws,r,1,'• '+n,border=False,wrap=True); ws.row_dimensions[r].height=16 if len(n)<110 else 28; r+=1
    ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=90; ws.freeze_panes=None
    ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
    sheet_info.append(dict(sn=sn,title=title,maker=maker,desc=desc,sups=sups,full=full,firstA=firstA,amt=amt_cells,notes=notes,n=len(main),BASE=BASE,firstB=firstB,last=last_main,valid=valid))
# ---------------- 요약 시트 ----------------
r=5
S.cell(r,1,'1. 품목별 최저가 요약').font=fnt(True,11); r+=1
H=['No','품목','내용','비교 기준 업체','최저가 업체','최저가 (KRW)','2순위 업체','2순위 (KRW)','차이','핵심 확인 사항']
for c,t in enumerate(H,1): cell(S,r,c,t,b=True,al='center',fill=HEAD)
first_sum=r+1
for i,inf in enumerate(sheet_info):
    r=first_sum+i; sn=inf['sn']; q="'"+sn+"'!"
    full=inf['full']; cs=[q+'$'+inf['amt'][k][0]+'$'+inf['amt'][k][1:] for k in full]
    cell(S,r,1,i+1,al='center'); c=cell(S,r,2,inf['title'],b=True,wrap=True); c.hyperlink=f"#'{sn}'!A1"; c.font=Font(name=F,size=9,bold=True,color='0563C1',underline='single')
    cell(S,r,3,inf['desc'],wrap=True)
    cell(S,r,4,' · '.join(SNAME[k] for k in full)+(' (전 품목 견적)' if len(inf['sups'])==len(full) else f" (※ {', '.join(SNAME[k] for k in inf['sups'] if k not in full)} 일부 품목만)"),wrap=True)
    if len(full)>=2:
        mn='MIN('+','.join(cs)+')'
        nm='"'+SNAME[full[-1]]+'"'
        for k,cc in reversed(list(zip(full[:-1],cs[:-1]))): nm=f'IF({mn}={cc},"{SNAME[k]}",{nm})'
        cell(S,r,5,'='+nm,b=True,al='center'); cell(S,r,6,'='+mn,MONEY,b=True,fill=GRN)
        sec='SMALL(('+','.join(cs)+'),2)' 
        # 2순위: 가장 작은 값 다음 값
        cell(S,r,8,f'=SMALL(({",".join(cs)}),2)',MONEY)
        nm2='"'+SNAME[full[-1]]+'"'
        for k,cc in reversed(list(zip(full[:-1],cs[:-1]))): nm2=f'IF(H{r}={cc},"{SNAME[k]}",{nm2})'
        cell(S,r,7,'='+nm2,al='center'); cell(S,r,9,f'=H{r}-F{r}',MONEY)
    else:
        k=full[0]; cell(S,r,5,SNAME[k]+' (단독 견적)',b=True,al='center',wrap=True); cell(S,r,6,'='+cs[0],MONEY,b=True,fill=GRN); cell(S,r,7,'-',al='center'); cell(S,r,8,'-',al='center'); cell(S,r,9,'-',al='center')
    cell(S,r,10,inf['notes'][0] if i not in (0,) else inf['notes'][1]+' / '+inf['notes'][3],wrap=True); S.row_dimensions[r].height=54
    S.cell(r,10).alignment=Alignment(wrap_text=True,vertical='center')
last_sum=first_sum+len(sheet_info)-1
r=last_sum+1
for c in range(1,11): cell(S,r,c,None,fill=GRAY)
cell(S,r,2,'최저가 합계 (7개 품목)',b=True,fill=GRAY); cell(S,r,6,f'=SUM(F{first_sum}:F{last_sum})',MONEY,b=True,fill=GRAY)
r+=2
S.cell(r,1,'2. 업체별 금액 비교 (비교 기준 품목 합계, KRW)').font=fnt(True,11); r+=1
sl=[k for k,_ in SUP]
cell(S,r,1,'No',b=True,al='center',fill=HEAD); cell(S,r,2,'품목',b=True,al='center',fill=HEAD)
for j,k in enumerate(sl): cell(S,r,3+j,SNAME[k],b=True,al='center',fill=HEAD)
hdr_m=r; r+=1; first_m=r
for i,inf in enumerate(sheet_info):
    q="'"+inf['sn']+"'!"
    cell(S,r,1,i+1,al='center'); cell(S,r,2,inf['title'],wrap=True)
    for j,k in enumerate(sl):
        if k in inf['sups']:
            a=inf['amt'][k]; cell(S,r,3+j,f'={q}{a}',MONEY,color='000000' if k in inf['full'] else 'C00000')
        else: cell(S,r,3+j,None)
    S.row_dimensions[r].height=28; r+=1
S.cell(r,2,'※ 빨간 글씨 = 일부 품목만 견적한 업체(전체 품목 비교 제외). 빈칸 = 견적 없음').font=fnt(sz=8,c='808080',i=True)
r+=2
S.cell(r,1,'3. 견적 유효기간 현황 (견적서에 적힌 기준) — 발주 전 재확인 필요').font=fnt(True,11); r+=1
for c,t in enumerate(['업체','견적일 / 유효기간','현재(12/09) 상태','대상 품목'],1): cell(S,r,c,t,b=True,al='center',fill=HEAD)
val=[('옥슨','10/28~10/29 견적 · 유효 20일 (11/17~11/18 만료)','만료','솔레노이드 밸브(PARKER·ATOS), STP, 워터미스트 배터리'),
     ('한일후지','10월말 견적 · 유효 5일 (11/3경 만료)','만료','솔레노이드 밸브, 갤리 레인지, 워터미스트 배터리, FLUKE'),
     ('RMS','10/30 통합견적 · 유효 4주 (11/27 만료), 품목별 "유효 10일"','만료','STP, BWTS 쿨러, (갤리 레인지·솔레노이드는 RFQ 회신, 유효 20일)'),
     ('S1 마린','견적일·유효기간 미기재 (RFQ 10/27)','확인 필요','BWTS 쿨러'),
     ('DINTEC','10/21~10/26 견적 (11/20~11/25까지) — 만료 / 솔레노이드 수정견적 11/10 (12/10까지)','대부분 만료, 솔레노이드는 12/10 만료 예정','BWTS 쿨러, 갤리 레인지, STP·FLUKE(싱가포르 USD), 솔레노이드'),
     ('XINYUN','11/30 견적 · 유효기간 미기재','확인 필요','절연감시기 SIM-Q')]
for u in val:
    r+=1
    for c,v in enumerate(u,1): cell(S,r,c,v,wrap=True,b=(c==1),color=('C00000' if (c==3 and '만료' in v) else '000000'))
    S.row_dimensions[r].height=30
r+=2
S.cell(r,1,'4. 업체별 인도·결제 조건').font=fnt(True,11)
for k,_ in SUP:
    r+=1; cell(S,r,1,SNAME[k],b=True); S.merge_cells(start_row=r,start_column=2,end_row=r,end_column=10); cell(S,r,2,TERM[k],wrap=True)
for c,w in enumerate([5,30,40,28,18,16,14,16,14,70],1): S.column_dimensions[L(c)].width=w
S.column_dimensions['A'].width=12
S.sheet_view.showGridLines=False; S.sheet_view.zoomScale=90
S.page_setup.orientation='landscape'; S.page_setup.fitToWidth=1; S.page_setup.fitToHeight=0; S.sheet_properties.pageSetUpPr.fitToPage=True
wb.move_sheet('요약',offset=-len(wb.sheetnames)+1)
wb.save(sys.argv[1]); print('saved',[w.title for w in wb.worksheets])
