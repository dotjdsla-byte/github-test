# ONEIROI 선용품: 노부마린 견적(SGD)을 중심으로 그룹별 시트 + 타사 단가만 병기
# 사용: python3 -I report_nobu.py <노부 견적 xlsx(변환본)> <출력 xlsx>
import sys, re, openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.properties import PageSetupProperties
src = openpyxl.load_workbook(sys.argv[1], data_only=True).active
RATE = 1050  # SGD→KRW 가정값 (요약 시트 노란 칸에서 수정)
F = '맑은 고딕'; thin = Side(style='thin', color='BFBFBF'); BD = Border(top=thin, bottom=thin, left=thin, right=thin)
HEAD = 'D9E1F2'; NOBU = 'FFF2CC'; GRAY = 'F2F2F2'
def num(v):
    try: return float(str(v).replace(',', ''))
    except: return None
def clean(s): return re.sub(r'[ \t\xa0]+', ' ', str(s or '').replace('\xa0', ' ')).strip()
def split(d):
    d = clean(d)
    m = re.search(r'[\[<]', d)
    if m and d[:m.start()].strip(): name, note = d[:m.start()], d[m.start():]
    else: name, note = d, ''
    return ' '.join(name.split()), ' '.join(note.split())

# ---- 원본 읽기 ----
depts = []; cur = None
for r in range(10, src.max_row + 1):
    a, b, c, d, e, f, g, h = [src.cell(r, i).value for i in range(1, 9)]
    if clean(a).startswith('DEPT'):
        cur = dict(name=clean(d), sub=num(h), rows=[]); depts.append(cur); continue
    if cur is None or not clean(d) or clean(d).startswith('For Viking'): 
        continue
    name, note = split(d)
    code = clean(c); code = '' if code == 'NONE' else code
    cur['rows'].append(dict(no=clean(b), code=code, name=name, note=note, qty=num(e), unit=clean(f), price=num(g), amt=num(h), oth={}))

# 원본 부서 → 시트 (순서 고정)
GROUPS = [('01 갑판', ['DECK', "DECK ADD'L"]), ('02 화물소모품', ['CARGO CONSUMABLES']), ('03 프린터', ['PRINTER']),
          ('04 전기', ['ELECTRICAL']), ('05 구명설비 LSA', ['LSA']), ('06 보호구 PPE', ['PPE', "DECK – PPE ADD'L"]),
          ('07 기관 부품·공구', ['ENGINE // IOB-ONR-26-1208-3']), ('08 기관 씰·배터리', ['ENGINE // IOB-ONR-26-1208-11', 'ENGINE – BATTERY']),
          ('09 조리 Galley', ['GALLEY //', "GALLEY ADD'L"]), ('10 구명정 부품', ['LIFEBOAT']), ('11 무선·보트', ['RADIO', 'BOATAGE'])]
def match(dname, key):
    if key in ('DECK', 'PPE'): return dname == key or dname.startswith(key + ' //')
    return dname.startswith(key)
used = set(); groups = []
for title, keys in GROUPS:
    ds = []
    for k in keys:
        for i, dp in enumerate(depts):
            if i not in used and match(dp['name'], k): ds.append(dp); used.add(i)
    groups.append((title, ds))
assert len(used) == len(depts), [d['name'] for i, d in enumerate(depts) if i not in used]

# ---- 타사 단가(원) : 비교표 데이터에 있는 것만. o=옥슨, h=한일후지, r=RMS ----
def put_other(dkey, no, vals, memo=''):
    hit = [x for dp in depts if match(dp['name'], dkey) for x in dp['rows'] if x['no'] == no]
    assert len(hit) == 1, (dkey, no, len(hit))
    hit[0]['oth'] = vals
    if memo: hit[0]['memo'] = memo
put_other('ENGINE // IOB-ONR-26-1208-11', '1', {'o': 300}, '노부는 200mm 요청에 380~400mm 제안 / 옥슨 200mm')
put_other('ENGINE // IOB-ONR-26-1208-11', '2', {'o': 300}, '옥슨 400mm')
put_other('ENGINE // IOB-ONR-26-1208-11', '3', {'o': 81600}, '옥슨 200g × 100개/box — 가격차 큼, 규격 확인')
put_other('ENGINE – BATTERY', '1', {'o': 125350, 'h': 129492})
put_other('LIFEBOAT', '1', {'r': 64600}, 'RMS 취급비 280,000원 별도')
put_other('LIFEBOAT', '2', {'r': 96900}, '제품 다름: 노부 RITCHIE B81 / RMS YUQIN YQ-50F')
put_other('LIFEBOAT', '3', {'r': 58000}, 'RMS SIYANG V13×1050 — 같은 규격인지 확인')
put_other('LIFEBOAT', '4', {'r': 58000}, 'RMS는 V벨트 V13×1050 — 규격 다를 수 있음, 확인')

wb = openpyxl.Workbook(); S = wb.active; S.title = '요약'
def cell(ws, r, c, v=None, b=False, sz=10, al='left', fill=None, fmt=None, border=True, color=None, wrap=True):
    x = ws.cell(r, c, v); x.font = Font(name=F, bold=b, size=sz, color=color)
    x.alignment = Alignment(horizontal=al, vertical='center', wrap_text=wrap)
    if fill: x.fill = PatternFill('solid', fgColor=fill)
    if fmt: x.number_format = fmt
    if border: x.border = BD
    return x
def page(ws):
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_view.showGridLines = False
RC = "요약!$C$4"
HD = ['No', 'IMPA', '품명', '수량', '단위', '노부마린\n단가 SGD', '노부마린\n금액 SGD', '노부마린\n단가(원)', '옥슨\n단가(원)', '한일후지\n단가(원)', 'RMS\n단가(원)', '비고 (노부 제안·확인사항)']
W = [5, 10, 58, 7, 6, 11, 12, 11, 10, 10, 10, 62]
info = []; compare = []
for title, ds in groups:
    ws = wb.create_sheet(title); page(ws)
    for i, w in enumerate(W): ws.column_dimensions['ABCDEFGHIJKL'[i]].width = w
    cell(ws, 1, 1, f'ONEIROI  {title[3:]} — 노부마린 견적 기준', True, 13, border=False, wrap=False)
    l = cell(ws, 1, 12, '← 요약으로', border=False, al='right', color='0563C1'); l.hyperlink = "#'요약'!A1"
    for i, h in enumerate(HD): cell(ws, 3, i+1, h, True, al='center', fill=HEAD)
    ws.row_dimensions[3].height = 30; ws.freeze_panes = 'D4'; ws.print_title_rows = '3:3'
    r = 4; subs = []; n = 0; ncmp = 0
    for dp in ds:
        cell(ws, r, 1, dp['name'].replace('LIFEBOAT SPARE APRTS', 'LIFEBOAT SPARE PARTS'), True, fill=GRAY)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12); r += 1
        start = r
        for x in dp['rows']:
            n += 1
            cell(ws, r, 1, x['no'], al='center'); cell(ws, r, 2, x['code'], al='center')
            cell(ws, r, 3, x['name']); cell(ws, r, 4, x['qty'], al='center', fmt='#,##0'); cell(ws, r, 5, x['unit'], al='center')
            cell(ws, r, 6, x['price'], al='right', fmt='#,##0.00', fill=NOBU)
            cell(ws, r, 7, f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(F{r})),D{r}*F{r},"")', al='right', fmt='#,##0.00', fill=NOBU)
            cell(ws, r, 8, f'=IF(ISNUMBER(F{r}),ROUND(F{r}*{RC},0),"")', al='right', fmt='#,##0', fill=NOBU)
            for j, k in enumerate('ohr'): cell(ws, r, 9+j, x['oth'].get(k), al='right', fmt='#,##0')
            memo = ' / '.join(t for t in (x.get('memo'), x['note']) if t)
            if x['price'] is None: memo = ' / '.join(t for t in ('노부 단가 없음', memo) if t)
            cell(ws, r, 12, memo or None, sz=9)
            lines = max(1, -(-len(x['name'])//58), -(-len(memo)//66))
            ws.row_dimensions[r].height = 14.5*lines + 2
            if x['oth']: ncmp += 1; compare.append((title, r, x))
            r += 1
        cell(ws, r, 3, '소계', True, al='right'); cell(ws, r, 7, f'=SUM(G{start}:G{r-1})', True, al='right', fmt='#,##0.00')
        subs.append(f'G{r}'); r += 2
    ws.conditional_formatting.add(f'H4:K{r}', FormulaRule(formula=['AND(COUNT($H4:$K4)>1,ISNUMBER(H4),H4=MIN($H4:$K4))'], fill=PatternFill('solid', bgColor='C6EFCE', fgColor='C6EFCE')))
    info.append((title, n, '+'.join(subs), ncmp, sum(d['sub'] or 0 for d in ds)))

# ---- 요약 ----
page(S)
for c, w in zip('ABCDEFGHIJ', [20, 46, 14, 15, 13, 13, 11, 11, 11, 44]): S.column_dimensions[c].width = w
cell(S, 1, 1, 'ONEIROI 선용품 — 노부마린 견적 정리 (그룹별)', True, 14, border=False, wrap=False)
cell(S, 2, 1, '견적일 2026-12-24 · ETA 2026-12-31 · 통화 SGD (NETT) · 타사는 단가만 표시(원)', border=False, wrap=False)
cell(S, 4, 2, 'SGD → 원 환율 (가정값, 수정 가능)', True, al='right'); cell(S, 4, 3, RATE, True, al='right', fill='FFFF00', fmt='#,##0')
for i, h in enumerate(['그룹 (시트 바로가기)', '', '품목 수', '노부 금액 SGD', '원화 환산', '타사 단가 있는 품목']):
    cell(S, 6, i+1, h, True, al='center', fill=HEAD)
S.merge_cells('A6:B6')
r = 7
for title, n, expr, ncmp, sub in info:
    x = cell(S, r, 1, title, color='0563C1'); x.hyperlink = f"#'{title}'!A1"; cell(S, r, 2); S.merge_cells(f'A{r}:B{r}')
    cell(S, r, 3, n, al='center'); ref = '+'.join(f"'{title}'!{p}" for p in expr.split('+'))
    cell(S, r, 4, f'={ref}', al='right', fmt='#,##0.00'); cell(S, r, 5, f'=ROUND(D{r}*$C$4,0)', al='right', fmt='#,##0'); cell(S, r, 6, ncmp or None, al='center'); r += 1
cell(S, r, 1, '합계', True, fill=GRAY); cell(S, r, 2, fill=GRAY); S.merge_cells(f'A{r}:B{r}')
for c, f_, fmt in ((3, f'=SUM(C7:C{r-1})', '#,##0'), (4, f'=SUM(D7:D{r-1})', '#,##0.00'), (5, f'=SUM(E7:E{r-1})', '#,##0'), (6, f'=SUM(F7:F{r-1})', '#,##0')):
    cell(S, r, c, f_, True, al='right' if c in (4, 5) else 'center', fill=GRAY, fmt=fmt)
r += 2
cell(S, r, 1, '타사 단가가 있는 품목 (단가, 원)', True, 11, border=False, wrap=False); r += 1
for i, h in enumerate(['그룹', '품명', '수량', '노부 단가(원)', '옥슨', '한일후지', 'RMS']): cell(S, r, i+1, h, True, al='center', fill=HEAD)
cell(S, r, 8, '비고', True, al='center', fill=HEAD); S.merge_cells(f'H{r}:J{r}'); r += 1; first = r
for title, row, x in compare:
    ref = f"'{title}'!"
    cell(S, r, 1, title[3:]); cell(S, r, 2, x['name'], sz=9); cell(S, r, 3, f'={ref}D{row}', al='center')
    cell(S, r, 4, f'={ref}H{row}', al='right', fmt='#,##0', fill=NOBU)
    for j, col in enumerate('IJK'): cell(S, r, 5+j, f'=IF(ISNUMBER({ref}{col}{row}),{ref}{col}{row},"")', al='right', fmt='#,##0')
    cell(S, r, 8, x.get('memo'), sz=9); [cell(S, r, c) for c in (9, 10)]; S.merge_cells(f'H{r}:J{r}')
    S.row_dimensions[r].height = 28; r += 1
S.conditional_formatting.add(f'D{first}:G{r-1}', FormulaRule(formula=[f'AND(ISNUMBER(D{first}),D{first}=MIN($D{first}:$G{first}))'], fill=PatternFill('solid', bgColor='C6EFCE', fgColor='C6EFCE')))
r += 1
cell(S, r, 1, '발주 전 확인할 것 (노부마린 견적서 표시)', True, 11, border=False, wrap=False); r += 1
for t in ['원본의 ENGINE(IOB-ONR-26-1208-3) 부서 소계 SGD 2,693.80은 1~30번이 수식에서 빠진 값 — 실제 3,019.95 (총액 NETT 72,339.10은 맞음)',
          '수량 재확인 요청: Mop(갑판 1번), Jet chisel needle(갑판 35번), Silica gel, Safety match, Bamboo skewer, Toilet paper',
          '단가 없음: Survitec 헤드캡·안전핀(직접 수배), Worm gear 40:1·50:1(상세 필요), 무선 VHF TR30(직접 수배), Boatage(1 LOT)',
          '대체품·다른 규격 제안이 많음 — 각 시트 비고의 [OFFER …] 내용 확인',
          '구명정 부품의 RMS 단가는 12/03 견적(선박명 "TBN") — 품목이 같아 ONEIROI 건으로 붙였음, RMS에 확인 필요']:
    cell(S, r, 1, '· ' + t, border=False, wrap=False); r += 1
wb.save(sys.argv[2])
tot = sum(i[4] for i in info); calc = sum((x['qty'] or 0)*(x['price'] or 0) for d in depts for x in d['rows'])
print('items', sum(i[1] for i in info), 'dept subtotal', round(tot, 2), 'qty*price', round(calc, 2))
for d in depts:
    c = sum((x['qty'] or 0)*(x['price'] or 0) for x in d['rows'])
    if abs(c-(d['sub'] or 0)) > 0.01: print('MISMATCH', d['name'], d['sub'], c)
    for x in d['rows']:
        if x['amt'] is not None and x['qty'] and x['price'] and abs(x['qty']*x['price']-x['amt'])>0.01: print('ROW', d['name'], x['no'], x['qty'], x['price'], x['amt'])
