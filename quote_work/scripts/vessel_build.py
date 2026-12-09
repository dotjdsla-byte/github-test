import sys, os, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from vessel_data import B as ALL
import config_split, config_notes
config_split.apply(ALL)
from copy import copy
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
VES=sys.argv[2]
SUPS_ALL=[('x','XINYUN','XINYUN'),('a','AFS','AFS'),('o','옥슨','옥슨'),('r','RMS','RMS'),('s','S1 마린','S1'),('g','GMS','GMS'),('i','INL GLOBAL','INL'),('k','KOSSCO','KOSSCO'),('h','한일후지','한일'),('d','DINTEC','딘텍')]
TERMS={'x':'XINYUN (HONGKONG): USD → 환율 환산 · DDP CHINA/SHANGHAI (그 외 국가는 실비) · 선결제',
 'a':'AFS EUROPE (네덜란드): EUR → 환율 환산 · 모든 품목 반품 불가',
 'o':'EXW BUSAN (일부 EXW CHINA/DENMARK → 운송·통관 별도) · 납품 후 1개월 결제 (M/E·일부 3개월) · 유효 20일',
 'r':'ACE-RMS: EXW KOREA · 선결제 · 유효 4주(품목별 10일) · 납기 "영업일/주" 표기는 상한값을 일수로 환산',
 's':'S1 마린: KRW (일부 USD/EUR) · 결제·인도조건 미기재 · 11/6 이후 견적은 영업일 기준',
 'g':'Global Marine Service: EXW BUSAN · 결제 AS USUAL',
 'i':'(주)아이엔엘글로벌: EXW BUSAN · 100% T/T 선결제 · 유효 30일',
 'k':'KOSSCO(거제): DDP(도착도) · 100% T/T 선결제 · 견적서별 유효 ~1개월 · 견적서 금액은 VAT 10% 별도',
 'h':'EXW BUSAN · 선결제 · 유효 5일',
 'd':'DINTEC: EXW BUSAN · 선결제 · 유효 약 30일 · 수출 포장비 실비 별도 (싱가포르 견적은 USD)'}
VORDER=['AEOLUS','MELICERTES','NELEUS','ONEIROI','미확인']
B=[b for b in ALL if VES=='ALL' or b['vessel']==VES]
def priced(v): return bool(v) and any(v.get(k) is not None for k in ('up','usd','eur'))
for b in B:
    b['sup']=[k for k,_,_ in SUPS_ALL if k not in b['excl'] and any(priced(r['s'].get(k)) for r in b['rows'] if not r['opt'])]
used={k for b in B for r in b['rows'] for k in r['s']}
SUPS=[s for s in SUPS_ALL if s[0] in used]; KEYS=[k for k,_,_ in SUPS]; NAME={k:n for k,n,_ in SUPS}; SHORT={k:s for k,_,s in SUPS}
NS=len(SUPS); BASE={k:6+4*i for i,k in enumerate(KEYS)}; AMT={k:BASE[k]+1 for k in KEYS}; LT={k:BASE[k]+2 for k in KEYS}; ORG={k:BASE[k]+3 for k in KEYS}
CMP=6+4*NS; NOTE=CMP+3; HELP=NOTE+1; NCOL=NOTE
AMTL=[L(AMT[k]) for k in KEYS]
def cover(r):  # 견적 낸 업체 수 (+포함)
    return sum(1 for k in KEYS if priced(r['s'].get(k)) or '포함' in str((r['s'].get(k) or {}).get('text','')))
for b in B:
    n=len(b['sup']); main=[r for r in b['rows'] if not r['opt']]
    b['cmp'] = n>=2 and any(cover(r)>=n or r['force'] for r in main)
    if n>=2 and not any(cover(r)>=n for r in main if not r['force']): b['cmp']=False
def grp(b):
    if len(b['sup'])>=2 and b['cmp']: return ' · '.join(NAME[k] for k in b['sup'])+' 비교'
    if len(b['sup'])>=2: return '여러 업체 (겹치는 품목 없음)'
    return (NAME[b['sup'][0]]+' 단독') if b['sup'] else '단가 없음'
for b in B: b['group']=grp(b)
B.sort(key=lambda b:(VORDER.index(b['vessel']),0 if b['cmp'] else (1 if b['sup'] else 2), -len(b['sup']) if b['cmp'] else 0, [KEYS.index(k) for k in b['sup']]))
wb=Workbook(); ws=wb.active; ws.title='견적비교'
F='Arial'; fnt=lambda b=False,sz=9,c='000000',i=False: Font(name=F,size=sz,bold=b,color=c,italic=i)
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
GRAY=PatternFill('solid',fgColor='EDEDED'); HEAD=PatternFill('solid',fgColor='D9D9D9'); YEL=PatternFill('solid',fgColor='FFF2CC')
MONEY='#,##0;-#,##0;"-"'
widths=[5,44,22,8,6]+[11,12,7,8]*NS+[9,12,8,55,5]
for i,w in enumerate(widths,1): ws.column_dimensions[L(i)].width=w
ws.column_dimensions[L(HELP)].hidden=True
def put(r,c,v,fmt=None,b=False,al=None,fill=None,color='000000',sheet=None):
    w=sheet or ws; x=w.cell(r,c,v); x.font=fnt(b,c=color); x.border=BOX
    if fmt: x.number_format=fmt
    if fill: x.fill=fill
    x.alignment=Alignment(horizontal=al,vertical='center',wrap_text=c in (2,NOTE)); return x
def cmpf(r,nocmp=False,fill=None):
    if nocmp:
        for c in (CMP,CMP+1,CMP+2): put(r,c,None,fill=fill)
        return
    cells=[f'{a}{r}' for a in AMTL]; lst=','.join(cells); n=f'COUNT({lst})'; mn=f'MIN({lst})'
    ties='+'.join(f'ISNUMBER({c})*({c}={mn})' for c in cells)
    name=f'"{SHORT[KEYS[-1]]}"'
    for k,c in reversed(list(zip(KEYS[:-1],cells[:-1]))): name=f'IF({mn}={c},"{SHORT[k]}",{name})'
    put(r,CMP,f'=IF({n}<2,"",IF({ties}>1,"동일",{name}))',al='center',b=True,fill=fill)
    put(r,CMP+1,f'=IF({n}<2,"",MAX({lst})-{mn})',MONEY,fill=fill)
    put(r,CMP+2,f'=IF(OR({n}<2,{mn}=0),"",{L(CMP+1)}{r}/{mn})','0%',al='center',fill=fill)
row=1
ws.cell(row,1,f'{"전체 선박" if VES=="ALL" else VES} 스페어 견적 비교 (10/30 ~ 12/08 누적, '+' / '.join(NAME[k] for k in KEYS)+')').font=fnt(True,13); row+=1
ws.cell(row,1,'KRW · VAT 별도 · 금액 = 수량 × 단가 · 납기 = 발주 후 일수 · 행마다 최저 금액 굵게 · 차이% = (최고−최저)/최저 · 비교금액 = 블록 안 모든 업체가 견적 낸 품목만 합산').font=fnt(sz=9,c='595959'); row+=1
for k in KEYS:
    ws.cell(row,1,NAME[k]).font=fnt(True); ws.cell(row,3,TERMS[k]).font=fnt(); row+=1
ws.cell(row,1,'USD 환율').font=fnt(True); c=ws.cell(row,3,1350); c.number_format='"USD 1 = "#,##0"원"'; c.fill=YEL; c.font=fnt(True); c.border=BOX; FX=f'$C${row}'
ws.cell(row,4,'← 지정 환율').font=fnt(sz=9,c='595959'); row+=1
ws.cell(row,1,'EUR 환율').font=fnt(True); c=ws.cell(row,3,1550); c.number_format='"EUR 1 = "#,##0"원"'; c.fill=YEL; c.font=fnt(True); c.border=BOX; EUR=f'$C${row}'
ws.cell(row,4,'← 가정값(노란칸) — 실제 환율로 바꾸면 전체 자동 재계산').font=fnt(sz=9,c='595959'); row+=2
def header(r,cols,sheet=None):
    w=sheet or ws
    for c in range(1,NCOL+1): put(r,c,None,fill=HEAD,sheet=w)
    for k in KEYS:
        w.merge_cells(start_row=r,start_column=BASE[k],end_row=r,end_column=BASE[k]+3); put(r,BASE[k],NAME[k],b=True,al='center',fill=HEAD,sheet=w)
    w.merge_cells(start_row=r,start_column=CMP,end_row=r,end_column=CMP+2); put(r,CMP,'비교',b=True,al='center',fill=HEAD,sheet=w)
    r+=1
    for c,t in enumerate(cols,1): put(r,c,t,b=True,al='center',fill=HEAD,sheet=w)
    return r+1
def gbar(r,text):
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=NCOL); put(r,1,text,b=True,fill=GRAY)
    for c in range(2,NCOL+1): ws.cell(r,c).border=BOX
def orgs(b,k):
    out=[]
    for r in b['rows']:
        v=r['s'].get(k)
        if r['opt'] or not priced(v): continue
        if v.get('org') and v['org'] not in out: out.append(v['org'])
    return '/'.join(out) or '미기재'
ws.cell(row,1,'1. 메이커별 요약').font=fnt(True,11); row+=1
row=header(row,['No','메이커','장비','선박','품목수']+['','금액','납기','구분']*NS+['최저','차액','차이%','비고'])
sum_start=row; srow={}; last=None
for i,b in enumerate(B):
    key=(b['vessel'],b['group'])
    if key!=last: gbar(row,'■ '+(b['vessel']+' · ' if VES=='ALL' else '')+b['group']); row+=1; last=key
    srow[i]=row; put(row,1,i+1,al='center'); put(row,2,b['maker'],b=True); put(row,3,b['equip']); put(row,4,b['vessel'][:3],al='center')
    for k in KEYS: put(row,BASE[k],None); put(row,ORG[k],orgs(b,k) if k in b['sup'] else None,al='center')
    put(row,NOTE,b['note']); row+=1
from itertools import combinations
for a_,c_ in combinations(KEYS,2):
    rows_=[srow[i] for i,b in enumerate(B) if b['cmp'] and a_ in b['sup'] and c_ in b['sup']]
    if not rows_: continue
    put(row,1,None,fill=GRAY); ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=5)
    put(row,2,f'합계 {NAME[a_]} vs {NAME[c_]} (공통 {len(rows_)}건)',b=True,fill=GRAY)
    for c in range(3,6): ws.cell(row,c).border=BOX; ws.cell(row,c).fill=GRAY
    for c in range(6,CMP): put(row,c,None,fill=GRAY)
    for k in (a_,c_):
        col=L(AMT[k]); refs=','.join(f'{col}{r}' for r in rows_)
        put(row,AMT[k],f'=IF(COUNT({refs})=0,"",SUM({refs}))',MONEY,b=True,fill=GRAY)
    cmpf(row,fill=GRAY); put(row,NOTE,'두 업체 모두 견적 낸 메이커끼리 합산(공통 품목 기준)',fill=GRAY); row+=1
ws.cell(row,2,'※ 요약 금액 = 아래 상세의 "비교금액"(비교 건) 또는 "소계"(그 외). 단가 없는 칸의 회신 내용은 상세표에 있음').font=fnt(sz=8,c='808080',i=True); row+=2
ws.cell(row,1,'2. 메이커별 상세').font=fnt(True,11); row+=1
DET=['No','품명','Part No.','수량','단위']+['단가','금액','납기','구분']*NS+['최저','차액','차이%','비고']
row=header(row,DET)
for i,b in enumerate(B):
    gbar(row,f"■ {b['maker']}  —  {b['equip']}  |  {b['vessel']}"); b['gbar']=row; row+=1
    main=[r for r in b['rows'] if not r['opt']]; opt=[r for r in b['rows'] if r['opt']]
    def item(rw,no):
        global row
        put(row,1,no,al='center'); put(row,2,rw['desc']); put(row,3,rw['pn'] or None); put(row,4,rw['qty'],'#,##0',al='center'); put(row,5,rw['unit'] or None,al='center')
        for k in KEYS:
            bc=BASE[k]; v=rw['s'].get(k)
            if not v:
                for c in range(bc,bc+4): put(row,c,None)
                continue
            if v.get('text') and not priced(v):
                put(row,bc,None); put(row,bc+1,v['text'],al='center',color='808080'); put(row,bc+2,None); put(row,bc+3,None); continue
            up=f'=ROUND({v["usd"]}*{FX},0)' if v.get('usd') is not None else (f'=ROUND({v["eur"]}*{EUR},0)' if v.get('eur') is not None else v['up'])
            put(row,bc,up,MONEY); put(row,bc+1,f'=IF(OR({L(bc)}{row}="",$D{row}=""),"",$D{row}*{L(bc)}{row})',MONEY)
            put(row,bc+2,v['lt'],'0"일"',al='center'); put(row,bc+3,v['org'],al='center')
        cmpf(row); put(row,NOTE,rw['note'] or None)
        incl=sum(1 for k in b['sup'] if '포함' in str((rw['s'].get(k) or {}).get('text','')))
        cnt='+'.join(f'ISNUMBER({L(AMT[k])}{row})' for k in b['sup']) or '0'
        ws.cell(row,HELP, 99 if rw['force'] else (0 if rw['opt'] else f'={cnt}+{incl}')); row+=1
    r0=row
    for n,rw in enumerate(main,1): item(rw,n)
    r1=row-1; sr=row
    put(row,1,None,fill=GRAY); put(row,2,'소계 (견적 전체)',b=True,fill=GRAY)
    for c in range(3,NCOL+1): put(row,c,None,fill=GRAY)
    for k in KEYS:
        col=L(AMT[k]); put(row,AMT[k],f'=IF(COUNT({col}{r0}:{col}{r1})=0,"",SUM({col}{r0}:{col}{r1}))',MONEY,b=True,fill=GRAY)
    row+=1; link=sr
    if b['cmp']:
        cr=row; put(row,1,None,fill=GRAY); put(row,2,'비교금액 (모든 업체 공통 품목)',b=True,fill=GRAY)
        for c in range(3,NCOL+1): put(row,c,None,fill=GRAY)
        for k in b['sup']:
            col=L(AMT[k]); put(row,AMT[k],f'=SUMIFS({col}{r0}:{col}{r1},${L(HELP)}${r0}:${L(HELP)}${r1},">={len(b["sup"])}")',MONEY,b=True,fill=GRAY)
        cmpf(row,fill=GRAY); row+=1; link=cr
    for n,rw in enumerate(opt,len(main)+1): item(rw,n)
    s=srow[i]; put(s,5,len(main),al='center')
    for k in KEYS:
        show = k in b['sup'] or (not b['cmp'])
        put(s,AMT[k],f'=IF({L(AMT[k])}{link}="","",{L(AMT[k])}{link})' if show else None,MONEY)
        rg=f'{L(LT[k])}{r0}:{L(LT[k])}{r1}'
        put(s,LT[k],f'=IF(COUNT({rg})=0,"",IF(MIN({rg})=MAX({rg}),MIN({rg})&"일",MIN({rg})&"~"&MAX({rg})&"일"))' if k in b['sup'] else None,al='center')
    cmpf(s, nocmp=not b['cmp'])
    b['range']=(b['gbar']+1,row-1)
last_row=row-1
lowfont=Font(name=F,size=9,bold=True); lowfill=PatternFill('solid',fgColor='E2EFDA')
def add_cf(sh,first,lastr):
    allc=','.join(f'${a}{first}' for a in AMTL)
    for a in AMTL:
        sh.conditional_formatting.add(f'{a}{first}:{a}{lastr}',FormulaRule(formula=[f'AND(ISNUMBER({a}{first}),COUNT({allc})>=2,{a}{first}=MIN({allc}))'],font=lowfont,fill=lowfill))
add_cf(ws,sum_start,last_row)
ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=85; ws.freeze_panes='C1'
ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
MAIN=ws.title; used_names=set()
for i,b in enumerate(B,1):
    nm=re.sub(r'[\[\]:*?/\\]','-',b['maker']).replace('  ',' ')
    nm=(f'{i:02d} {b["vessel"][:3]} {nm}' if VES=='ALL' else f'{i:02d} {nm}')[:31]
    while nm in used_names: nm=nm[:29]+f'{i%100:02d}'
    used_names.add(nm); sh=wb.create_sheet(nm)
    for c,w in enumerate(widths,1): sh.column_dimensions[L(c)].width=w
    sh.column_dimensions[L(HELP)].hidden=True
    sh.cell(1,1,f"{i}. {b['maker']}  —  {b['equip']}  |  {b['vessel']}").font=fnt(True,13)
    bk=sh.cell(1,NOTE,'← 요약으로'); bk.hyperlink=f"#'{MAIN}'!B{srow[i-1]}"; bk.font=Font(name=F,size=9,color='0563C1',underline='single')
    sh.cell(2,1,'구분: '+b['group']).font=fnt(True); sh.cell(2,3,b['note']).font=fnt()
    r=4; r=header(r,DET,sh); first=r; sh.freeze_panes=f'C{r}'
    a0,a1=b['range']
    for mr in range(a0,a1+1):
        for c in range(1,NCOL+1):
            src=ws.cell(mr,c); ref=f"'{MAIN}'!{L(c)}{mr}"
            dst=sh.cell(r,c,None if src.value is None else f'=IF({ref}="","",{ref})')
            dst.font=copy(src.font); dst.fill=copy(src.fill); dst.border=copy(src.border); dst.alignment=copy(src.alignment); dst.number_format=src.number_format
        r+=1
    add_cf(sh,first,r-1)
    sh.cell(r+1,2,f"※ '{MAIN}' 시트 상세표를 그대로 보여줌 — 수정은 '{MAIN}' 시트에서").font=fnt(sz=8,c='808080',i=True)
    sh.sheet_view.showGridLines=False; sh.sheet_view.zoomScale=85
    for cell in (ws.cell(srow[i-1],2),ws.cell(b['gbar'],1)):
        cell.hyperlink=f"#'{nm}'!A1"; cell.font=Font(name=F,size=9,bold=True,color='0563C1',underline='single')
def sheet_basic(ws2,title,sub):
    ws2['A1']=title; ws2['A1'].font=fnt(True,13); ws2['A2']=sub; ws2['A2'].font=fnt(sz=9,c='595959'); ws2.sheet_view.showGridLines=False; ws2.sheet_view.zoomScale=90
def hdr_row(ws2,r,heads):
    for c,t in enumerate(heads,1):
        x=ws2.cell(r,c,t); x.font=fnt(True); x.fill=HEAD; x.border=BOX; x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
def body(ws2,r,vals,bold_col=None,gray=False,center=()):
    for c,v in enumerate(vals,1):
        x=ws2.cell(r,c,v); x.border=BOX; x.font=fnt(c==bold_col,c='808080' if gray else '000000'); x.alignment=Alignment(vertical='center',wrap_text=True,horizontal='center' if c in center else None)
VNAMES=['AEOLUS','MELICERTES','NELEUS','ONEIROI']
def vmatch(txt): return VES=='ALL' or VES in txt
# 구성·시점 상이 시트
cw=wb.create_sheet('구성·시점 상이',1)
sheet_basic(cw,'같은 기기인데 견적이 달라지는 항목 정리','① 같은 업체·같은 부품이 견적 시점(10월/11월)에 따라 달라진 항목  ② 같은 기기에 대해 업체마다 제안 구성이 다른 항목 — 구성이 다른 건 비교표에서 [구성 상이] 별도 행으로 분리')
r=4; cw.cell(r,1,'① 견적 시점별 차이 (같은 업체)').font=fnt(True,11); r+=1
hdr_row(cw,r,['선박','기기 · 품목','업체','이전 견적','이후 견적','변동','비고'])
cw.merge_cells(start_row=r,start_column=7,end_row=r,end_column=8); cw.cell(r,8).fill=HEAD
for t in config_notes.TIME:
    if not vmatch(t[0]): continue
    r+=1; body(cw,r,list(t)+[None],bold_col=3,center=(3,6)); cw.merge_cells(start_row=r,start_column=7,end_row=r,end_column=8); cw.row_dimensions[r].height=44
r+=2; cw.cell(r,1,'② 제안 구성이 다른 항목 (같은 기기)').font=fnt(True,11); r+=1
hdr_row(cw,r,['선박','기기 · 품목','요청 구성','업체','제안 구성 (모델 · 세트 구성)','단가 (KRW)','납기','비교표 처리'])
for t in config_notes.CFG:
    if not vmatch(t[0]): continue
    r+=1; body(cw,r,list(t),bold_col=4,center=(4,7)); cw.row_dimensions[r].height=40
    if '별도 행' in t[7]: cw.cell(r,8).font=fnt(True,c='C00000')
for c,w in enumerate([16,40,30,26,44,40,16,34],1): cw.column_dimensions[L(c)].width=w
# 견적 수신 목록
if len(sys.argv)>3:
    import json
    inv=json.load(open(sys.argv[3])); iw=wb.create_sheet('견적 수신 목록',1)
    sheet_basic(iw,'견적 수신 목록 — 받은 파일 전체와 비교표 반영 여부 (10/30 ~ 12/09)','같은 파일을 여러 번 받은 경우 처음 받은 것만 "반영", 나머지는 "중복". 수정본이 온 경우 이전 파일은 "대체". 회색 글씨 = 비교표에 새로 쓰지 않은 파일')
    def cls(st):
        return '반영' if st.startswith('반영') and '대체' not in st[:8] else ('중복' if st.startswith('중복') else '기타')
    sups=[]; 
    for x in inv:
        if x['supplier'] not in sups: sups.append(x['supplier'])
    r=4; hdr_row(iw,r,['업체','반영','중복','대체·기타','합계'])
    for sname in sups:
        sel=[x for x in inv if x['supplier']==sname]; r+=1
        body(iw,r,[sname,sum(1 for x in sel if cls(x['status'])=='반영'),sum(1 for x in sel if cls(x['status'])=='중복'),sum(1 for x in sel if cls(x['status'])=='기타'),len(sel)],bold_col=1,center=(2,3,4,5))
    r+=2; hdr_row(iw,r,['No','받은 날','묶음','업체','파일명','선박','처리 내용']); first_inv=r+1
    for n,x in enumerate(inv,1):
        r+=1; used=cls(x['status'])=='반영'
        body(iw,r,[n,x['date'],x['bundle'],x['supplier'],x['file'],x['vessel'],x['status']],gray=not used,center=(1,2))
    for c,w in enumerate([12,10,34,12,62,14,70],1): iw.column_dimensions[L(c)].width=w
    iw.freeze_panes=iw.cell(first_inv,1); iw.auto_filter.ref=f'A{first_inv-1}:G{r}'
wb.save(sys.argv[1]); print(VES,'blocks',len(B),'rows',last_row,'suppliers',KEYS)
